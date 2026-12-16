using AxialSqlTools;
using System;
using System.Linq;

internal static class QueueHistoryTests
{
    public static void Run()
    {
        var start = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc);
        var history = new DistributedAgQueueHistory();
        var snapshot = new DistributedAgHealthSnapshot { ServerName = "Node1", GroupName = "AG" };
        var local = Row("AG", "Node1", 0);
        var remote = Row("AG", "Node2", 20);
        var other = Row("AG2", "Node1", 30);
        var link = Row("AG", "Node1", 40);
        link.IsDistributedGroup = true;
        snapshot.Databases.AddRange(new[] { local, remote, other, link });
        history.Record(snapshot, start);
        local.RedoQueueKb = 12;
        Check(history.Get(local, true).Single().ValueKb == 0, "Reported zero must remain zero");
        Check(history.Get(local, false).Single().ValueKb == 100, "Send and redo queues got mixed");
        Check(history.Get(remote, true).Single().ValueKb == 20, "Replica identity lost");
        Check(history.Get(other, true).Single().ValueKb == 30, "Underlying group identity lost");
        Check(history.Get(link, true).Single().ValueKb == 40, "Distributed scope lost");

        snapshot.Databases.Remove(remote);
        local.SendQueueKb = null;
        history.Record(snapshot, start.AddSeconds(30));
        Check(!history.Get(remote, true).Last().ValueKb.HasValue, "Missing row filled");
        Check(!history.Get(local, false).Last().ValueKb.HasValue, "Missing queue reported as zero");
        Check(history.Get(local, true).Last().ValueKb == 12, "Missing send queue hid redo size");
        history.MarkGap();
        history.Record(snapshot, start.AddMinutes(1));
        Check(history.Get(local, true).Last().BreakBefore, "Failed refresh bridged");
        history.Record(snapshot, start.AddSeconds(90));
        Check(!history.Get(local, true).Last().BreakBefore, "Gap did not end");
        history.Record(snapshot, start.AddMinutes(15));
        Check(history.Get(local, true).Last().BreakBefore, "Idle interval bridged");
        Check(history.Get(local, true).First().TimestampUtc == start, "Window boundary lost");
        history.Record(snapshot, start.AddMinutes(15).AddSeconds(1));
        Check(history.Get(local, true).First().TimestampUtc == start.AddSeconds(30), "Expired sample returned");

        snapshot.GroupName = "New AG";
        history.Record(snapshot, start.AddMinutes(16));
        Check(history.Get(local, true).Count == 1, "Selected group history crossed targets");
        snapshot.ServerName = "Node2";
        history.Record(snapshot, start.AddMinutes(17));
        Check(history.Get(local, true).Count == 1, "History leaked across connections");
        history.Record(snapshot, start);
        Check(history.Get(local, true).Count == 1, "Clock rewind retained future samples");
        local.RedoQueueKb = 55;
        history.Record(snapshot, start);
        Check(history.Get(local, true).Single().ValueKb == 55, "Duplicate timestamp");
        for (int i = 1; i <= 180; i++) history.Record(snapshot, start.AddSeconds(i));
        var samples = history.Get(local, true);
        Check(samples.Count <= 120 && samples.Last().TimestampUtc == start.AddMinutes(3), "Refresh burst exceeded budget");
        history.Clear();
        Check(history.Get(local, true).Count == 0, "Clear left queue history");
        Console.WriteLine("Queue history scenarios passed.");
    }

    private static DistributedAgDatabaseHealth Row(string group, string member, long redo) =>
        new DistributedAgDatabaseHealth
        {
            GroupName = group, DatabaseName = "Orders", MemberName = member, HasState = true,
            IsLocal = member == "Node1", RedoQueueKb = redo, SendQueueKb = 100
        };

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }
}
