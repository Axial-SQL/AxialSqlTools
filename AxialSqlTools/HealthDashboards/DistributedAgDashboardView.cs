using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Level = AxialSqlTools.DistributedAgHealthLevel;
using Database = AxialSqlTools.DistributedAgDatabaseHealth;
using Replica = AxialSqlTools.DistributedAgMemberHealth;

namespace AxialSqlTools
{
    // The physical copy and the selected replication path have independent health and metrics.
    internal sealed class AgSignal
    {
        public string Text { get; }
        public Level Level { get; }
        public string Tone { get; }
        public string Glyph { get; }
        public int Rank => Priority(Level);
        public bool IsIssue => Level == Level.Critical || Level == Level.Warning;

        public AgSignal(string text, Level level, bool moving = false)
        {
            Text = text;
            Level = level;
            Tone = level == Level.Critical ? "Bad" : level == Level.Warning ? "Warning" :
                level == Level.Unknown ? "Muted" : moving ? "Accent" : "Good";
            Glyph = text == "Suspended" ? "\uE769" : level == Level.Unknown ? "\uE897" :
                IsIssue ? "\uE7BA" : moving ? "\uE895" : "\uE73E";
        }

        internal static int Priority(Level level) => level == Level.Critical ? 0 :
            level == Level.Warning ? 1 : level == Level.Unknown ? 2 : 3;

        internal static AgSignal Sync(Database row)
        {
            if (row == null || !row.HasState) return new AgSignal("Not visible", Level.Unknown);
            if (row.IsSuspended == true) return new AgSignal("Suspended", Level.Critical);
            if (row.DatabaseStateCode >= 3) return State(row);
            if (row.SynchronizationStateCode == 0) return new AgSignal("Not synchronizing", Level.Critical);
            if (row.StatusLevel == Level.Critical) return new AgSignal("Unhealthy", Level.Critical);
            if (row.DatabaseStateCode > 0) return State(row);
            if (row.StatusLevel == Level.Unknown) return new AgSignal("Not visible", Level.Unknown);
            if (row.SynchronizationStateCode == 3) return new AgSignal("Reverting", Level.Warning);
            if (row.SynchronizationStateCode == 4) return new AgSignal("Initializing", Level.Warning);
            if (row.StatusLevel == Level.Warning)
                return new AgSignal(row.SynchronizationStateCode == 1 ? "Catching up" : "Partially healthy", Level.Warning);
            return row.SynchronizationStateCode == 2
                ? new AgSignal("Synchronized", Level.Healthy) : new AgSignal("Synchronizing", Level.Healthy, true);
        }

        internal static AgSignal State(Database row)
        {
            if (row == null || !row.HasState || row.DatabaseStateCode == null)
                return new AgSignal("Not visible", Level.Unknown);
            if (row.DatabaseStateCode == 0) return new AgSignal("Online", Level.Healthy);
            return new AgSignal(Format(row.DatabaseState), row.DatabaseStateCode >= 3 ? Level.Critical : Level.Warning);
        }

        internal static string Format(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "Not visible";
            var normalized = text.Replace('_', ' ').ToLowerInvariant();
            return char.ToUpperInvariant(normalized[0]) + normalized.Substring(1);
        }

        internal static string Mode(string mode)
        {
            switch (mode)
            {
                case "SYNCHRONOUS_COMMIT": return "Synchronous";
                case "ASYNCHRONOUS_COMMIT": return "Asynchronous";
                default: return Format(mode);
            }
        }

        internal static string Size(long? kb)
        {
            if (!kb.HasValue) return "N/A";
            double size = kb.Value;
            string[] units = { "KB", "MB", "GB", "TB" };
            int unit = 0;
            while (size >= 1024 && unit < units.Length - 1) { size /= 1024; unit++; }
            return size.ToString("#,0.#", CultureInfo.CurrentCulture) + " " + units[unit];
        }
    }

    internal sealed class AgDashboardRow
    {
        public Database Copy { get; set; }
        public Database Metrics { get; set; }
        public Replica Member { get; set; }
        public string Name => Copy?.DatabaseName ?? Member.Name;
        public string Group => Copy != null ? Copy.GroupName : Member?.GroupName;
        public string Instance => Copy != null ? Copy.MemberName : Member?.Name;
        public string Role => Copy != null ? Copy.Role : Member?.Role;
        public string Mode => AgSignal.Mode(Member?.AvailabilityMode);
        public AgSignal First { get; set; }
        public AgSignal State { get; set; }
        public bool Redo { get; set; }
        public long? Lag => Metrics?.LagSeconds;
        public string LagText => Lag.HasValue ? Lag + " s" : "N/A";
        public long? Queue => Redo ? Metrics?.RedoQueueKb : Metrics?.SendQueueKb;
        public bool ShowQueueType { get; set; }
        public string QueueType => Redo ? "Redo" : "Send";
        public string QueueText => AgSignal.Size(Queue);
        public string QueueTip => Queue.HasValue ? QueueType + " queue  " + Queue.Value.ToString("N0") + " KB" : "Queue not reported";
        public double BarWidth { get; set; }
        public int Priority => Math.Min(First?.Rank ?? 3, State.Rank);
        public bool HasIssue => Priority < 2;
        public bool HasUnknown => First?.Level == Level.Unknown || State.Level == Level.Unknown;
        public bool Healthy => (Copy?.StatusLevel ?? State.Level) == Level.Healthy;
        public bool Matches(string search)
        {
            if (string.IsNullOrWhiteSpace(search)) return true;
            string term = search.Trim();
            return Contains(Name, term) || Contains(Group, term) || Contains(Instance, term) || Contains(Role, term);
        }

        private static bool Contains(string text, string term) =>
            text != null && text.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0;

        internal bool SameRow(AgDashboardRow other) => other != null && Name == other.Name &&
            Group == other.Group && Instance == other.Instance && Copy?.IsDistributedGroup == other.Copy?.IsDistributedGroup;
    }

    internal sealed class DistributedAgDashboardView
    {
        public Replica Target { get; }
        public IReadOnlyList<Replica> Targets { get; }
        public IReadOnlyList<AgDashboardRow> Local { get; }
        public IReadOnlyList<AgDashboardRow> Databases { get; }
        public IReadOnlyList<AgDashboardRow> Members { get; }
        public string FirstHeader { get; }
        public string StatusHeader { get; }
        public string QueueHeader { get; }
        public string Legend { get; }
        public bool HasPath { get; }

        public DistributedAgDashboardView(DistributedAgHealthSnapshot snapshot, string selectedTarget = null)
        {
            var local = snapshot.Members.FirstOrDefault(m => m.IsLocal == true && Selected(snapshot, m));
            bool dag = snapshot.IsDistributed;
            bool primary = local?.RoleCode == 1;
            bool secondary = local?.RoleCode == 2;
            var peers = snapshot.Members.Where(m => Selected(snapshot, m) && m.IsLocal != true &&
                m.RoleCode != 1 && !string.Equals(m.AvailabilityMode, "CONFIGURATION_ONLY", StringComparison.Ordinal)).ToList();
            // Prefer a reported issue over an arbitrary alphabetical replica. Once chosen, keep the path
            // stable across polls so a queue cannot silently change its source.
            var byMember = snapshot.Databases.ToLookup(d => (d.GroupName, d.MemberName));
            Targets = primary ? peers.OrderBy(m => Math.Min(AgSignal.Priority(m.StatusLevel),
                byMember[(m.GroupName, m.Name)].Select(d => AgSignal.Priority(d.StatusLevel)).DefaultIfEmpty(3).Min()))
                .ThenBy(m => m.Name).ToList() : new List<Replica>();
            Target = secondary ? local : Targets.FirstOrDefault(m => m.Name == selectedTarget) ?? Targets.FirstOrDefault();
            // A physical secondary in a participating AG may have no local distributed role.
            // Its own secondary lag is still useful, with an explicit local label.
            bool physicalSecondary = dag && !primary && !secondary &&
                snapshot.Members.Any(m => !m.IsDistributedGroup && m.IsLocal == true && m.RoleCode == 2);
            HasPath = dag ? !physicalSecondary : primary && Target != null;
            FirstHeader = HasPath ? "Local copy" : "Database state";
            StatusHeader = physicalSecondary ? "Local copy" : dag ? (secondary ? "Inbound link" : primary ? "Outbound link" : "Distributed link") :
                HasPath ? Target.Name : "Local copy";
            QueueHeader = primary && HasPath ? "Send queue" : "Redo queue";
            Legend = physicalSecondary ? "Distributed role not visible. Lag and redo queue come from this AG secondary." :
                dag ? "Local copy uses the underlying AG. Lag and queue refer to the distributed link." :
                HasPath ? "Lag and send queue use the latest report from " + Target.Name + "." :
                secondary ? "Lag and redo queue come from this secondary. Other replicas may have limited visibility." :
                "Only local state is shown. Select a replica to inspect its reported state.";

            // Match names exactly across DAGs, where the two catalogs can use different group database IDs.
            // Never match a remote database_id against the connected server's catalog.
            var paths = (Target == null ? Enumerable.Empty<Database>() : byMember[(Target.GroupName, Target.Name)])
                .Where(d => d.IsDistributedGroup == dag && d.IsLocal == secondary).ToLookup(d => d.DatabaseName, StringComparer.Ordinal);
            Local = Order(snapshot.LocalDatabases.Select(copy =>
            {
                var path = HasPath ? paths[copy.DatabaseName].FirstOrDefault(d => dag ||
                    string.IsNullOrEmpty(d.GroupDatabaseId) || string.IsNullOrEmpty(copy.GroupDatabaseId) ||
                    d.GroupDatabaseId == copy.GroupDatabaseId) : copy;
                return new AgDashboardRow
                {
                    Copy = copy, Metrics = path, Member = Target,
                    First = HasPath ? AgSignal.Sync(copy) : AgSignal.State(copy),
                    State = AgSignal.Sync(path), Redo = !primary || !HasPath
                };
            }));

            Databases = Order(snapshot.Databases.Select(d => new AgDashboardRow
            {
                Copy = d, Metrics = d, State = AgSignal.Sync(d), ShowQueueType = true,
                Redo = d.IsLocal == true || !d.SendQueueKb.HasValue && d.RedoQueueKb.HasValue
            }));
            Members = Order(snapshot.Members.Select(m => new AgDashboardRow
            {
                Member = m, State = new AgSignal(m.DisplayHealth, m.StatusLevel)
            }));
        }

        // A failed connection can leave the last database report looking healthy.
        // The member has the actionable error in this case, not the old database rows.
        public bool InspectConnection(Replica receiver)
        {
            if (receiver.ConnectedStateCode == 0 || receiver.OperationalStateCode >= 3) return true;
            if (receiver.StatusLevel != Level.Critical && receiver.StatusLevel != Level.Warning) return false;
            return !Databases.Any(r => r.Group == receiver.GroupName && r.Instance == receiver.Name &&
                r.HasIssue && r.Priority <= AgSignal.Priority(receiver.StatusLevel));
        }

        private static bool Selected(DistributedAgHealthSnapshot s, Replica member) =>
            member.IsDistributedGroup == s.IsDistributed && (member.GroupId != null && s.GroupId != null
                ? member.GroupId == s.GroupId : member.GroupName == s.GroupName);

        private static IReadOnlyList<AgDashboardRow> Order(IEnumerable<AgDashboardRow> rows)
        {
            var result = rows.OrderBy(r => r.Priority).ThenBy(r => r.Name).ThenBy(r => r.Group).ThenBy(r => r.Instance).ToList();
            double max = result.Select(r => r.Queue ?? 0).DefaultIfEmpty().Max();
            foreach (var row in result)
                row.BarWidth = row.Queue > 0 ? Math.Max(2, row.Queue.Value / max * 52) : 0;
            return result;
        }
    }
}
