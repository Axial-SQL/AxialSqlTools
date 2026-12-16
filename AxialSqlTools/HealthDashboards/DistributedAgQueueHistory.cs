using System;
using System.Collections.Generic;

namespace AxialSqlTools
{
    internal readonly struct DistributedAgQueuePoint
    {
        public DateTime TimestampUtc { get; }
        public long? ValueKb { get; }
        public bool BreakBefore { get; }

        public DistributedAgQueuePoint(DateTime timestampUtc, long? valueKb, bool breakBefore)
        {
            TimestampUtc = timestampUtc;
            ValueKb = valueKb;
            BreakBefore = breakBefore;
        }
    }

    /// <summary>Per-window observations from successful dashboard polls, kept only in memory.</summary>
    internal sealed class DistributedAgQueueHistory
    {
        internal static readonly TimeSpan Window = TimeSpan.FromMinutes(15);
        private const int MaxPolls = 120;
        private const int MaxQueuePairs = 65536;

        // Store only queue sizes and identities. Absent rows remain gaps when reading a series.
        private sealed class Poll
        {
            public DateTime TimestampUtc;
            public bool BreakBefore;
            public readonly Dictionary<(bool Distributed, string Group, string Member, bool? Local, string Database),
                (long? Send, long? Redo)> Queues = new Dictionary<(bool, string, string, bool?, string), (long?, long?)>();
        }

        private readonly LinkedList<Poll> polls = new LinkedList<Poll>();
        private (string Server, string Group, bool Distributed) target;
        private int pairs;
        private bool gap;

        public void Clear()
        {
            polls.Clear();
            pairs = 0;
            gap = false;
            target = default;
        }

        public void MarkGap() => gap = true;

        public void Record(DistributedAgHealthSnapshot snapshot, DateTime utcNow)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));

            var next = (snapshot.ServerName, snapshot.GroupId ?? snapshot.GroupName, snapshot.IsDistributed);
            if (!target.Equals(next) || (polls.Last != null && utcNow < polls.Last.Value.TimestampUtc))
                Clear();
            target = next;

            if (polls.Last != null && utcNow == polls.Last.Value.TimestampUtc)
            {
                gap |= polls.Last.Value.BreakBefore;
                pairs -= polls.Last.Value.Queues.Count;
                polls.RemoveLast();
            }

            // The longest automatic interval is one minute. Don't span an idle window.
            var poll = new Poll
            {
                TimestampUtc = utcNow,
                BreakBefore = gap || (polls.Last != null && utcNow - polls.Last.Value.TimestampUtc > TimeSpan.FromSeconds(90))
            };
            gap = false;
            foreach (var row in snapshot.Databases)
            {
                if (!row.HasState || (!row.SendQueueKb.HasValue && !row.RedoQueueKb.HasValue)) continue;
                poll.Queues[Key(row)] = (row.SendQueueKb, row.RedoQueueKb);
                if (poll.Queues.Count == MaxQueuePairs) break;
            }
            polls.AddLast(poll);
            pairs += poll.Queues.Count;

            // Bound memory even with rapid manual refresh or very large replica sets.
            while (polls.Count > MaxPolls || pairs > MaxQueuePairs || utcNow - polls.First.Value.TimestampUtc > Window)
            {
                pairs -= polls.First.Value.Queues.Count;
                polls.RemoveFirst();
            }
        }

        public IReadOnlyList<DistributedAgQueuePoint> Get(DistributedAgDatabaseHealth row, bool redo)
        {
            if (row == null) return Array.Empty<DistributedAgQueuePoint>();
            var key = Key(row);
            var result = new List<DistributedAgQueuePoint>(polls.Count);
            foreach (var poll in polls)
            {
                poll.Queues.TryGetValue(key, out var queues);
                long? value = redo ? queues.Redo : queues.Send;
                result.Add(new DistributedAgQueuePoint(poll.TimestampUtc, value >= 0 ? value : null, poll.BreakBefore));
            }
            return result;
        }

        private static (bool, string, string, bool?, string) Key(DistributedAgDatabaseHealth row) =>
            (row.IsDistributedGroup, row.GroupId ?? row.GroupName, row.MemberName, row.IsLocal,
                row.GroupDatabaseId ?? row.DatabaseName);
    }
}
