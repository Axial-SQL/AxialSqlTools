using System.Linq;
using AxialSqlTools;
using Level = AxialSqlTools.DistributedAgHealthLevel;

public static partial class HealthSemanticsTests
{
    private static void DashboardViewTests()
    {
        var secondary = RegularSecondary();
        var local = secondary.Databases.Single();
        local.SynchronizationHealthCode = 1;
        local.LagSeconds = 18;
        local.RedoQueueKb = 31744;
        local.SendQueueKb = 42;
        CheckLocal("Secondary with missing primary state shows local redo", secondary, Level.Warning, Level.Warning, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            var row = view.Local.Single();
            Require(!view.HasPath && row.First.Text == "Online" && row.State.Text == "Catching up", "Wrong secondary status");
            Require(row.Redo && row.Queue == 31744 && row.Lag == 18, "Secondary used another replica's metrics");
            Require(view.Members.Single(r => r.Name == "Node1").HasUnknown, "Missing primary marked healthy");
        });

        var primary = Regular();
        primary.Databases.Single().LagSeconds = 0;
        primary.Members.Add(Member("Regular", "Node2", false, false, 2));
        primary.Members.Add(Member("Regular", "Node3", false, false, 2));
        var config = Member("Regular", "Config", false, false, 2);
        config.AvailabilityMode = "CONFIGURATION_ONLY";
        primary.Members.Add(config);
        var ready = Database("Regular", "Node2", false, false, 2);
        ready.LagSeconds = 0;
        ready.SendQueueKb = 0;
        var behind = Database("Regular", "Node3", false, false, 2);
        behind.SynchronizationHealthCode = 1;
        behind.SendQueueKb = 180;
        behind.RedoQueueKb = 750;
        behind.LagSeconds = 7;
        primary.Databases.AddRange(new[] { ready, behind });
        CheckLocal("Primary selects worst data path and honors an explicit selection", primary, Level.Warning, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            var row = view.Local.Single();
            Require(view.Targets.Count == 2 && view.Target.Name == "Node3", "Default path ignores health or includes config-only");
            Require(!row.Redo && row.Queue == 180 && row.Lag == 7 && row.HasIssue && row.Healthy, "Send queue scope lost");
            Require(row.Copy.LagSeconds == null, "Primary lag displayed as zero");
            var other = new DistributedAgDashboardView(snapshot, "Node2").Local.Single();
            Require(other.Metrics == ready && !other.HasIssue && other.Queue == 0 && other.Lag == 0, "Measured zeros or path selection lost");
            Require(new DistributedAgDashboardView(snapshot, "Removed").Target.Name == "Node3", "Missing selection did not recover");
            Require(!view.Databases[0].SameRow(view.Databases[1]), "Two replicas of a database share selection identity");
        });

        var recreated = Regular();
        recreated.Members.Add(Member("Regular", "Node2", false, false, 2));
        recreated.Databases.Single().GroupDatabaseId = "current-id";
        var previous = Database("Regular", "Node2", false, false, 2);
        previous.GroupDatabaseId = "previous-id";
        previous.SendQueueKb = 9;
        recreated.Databases.Add(previous);
        DistributedAgHealthEvaluator.Evaluate(recreated);
        var replaced = new DistributedAgDashboardView(recreated).Local.Single();
        Require(replaced.HasUnknown && replaced.Queue == null, "An old group database ID matched by name");
        passed++;

        var failover = Regular();
        failover.Members.Add(Member("Regular", "Node2", false, false, 2));
        failover.Databases.Add(Database("Regular", "Node2", false, false, 2));
        DistributedAgHealthEvaluator.Evaluate(failover);
        var selected = new DistributedAgDashboardView(failover).Target.Name;
        failover.Members[0] = Member("Regular", "Node1", false, true, 2);
        failover.Members[1] = Member("Regular", "Node2", false, false, 1);
        failover.Databases[0].RoleCode = 2;
        failover.Databases[0].RedoQueueKb = 512;
        failover.Databases[1].RoleCode = 1;
        CheckLocal("Failover discards an obsolete outbound path", failover, Level.Healthy, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot, selected);
            var row = view.Local.Single();
            Require(!view.HasPath && view.Target.Name == "Node1" && row.Redo && row.Queue == 512, "Stale outbound queue after role reversal");
        });

        var missingPeer = Regular();
        missingPeer.Members.Add(new DistributedAgMemberHealth { GroupName = "Regular", Name = "Node2" });
        missingPeer.Databases.Single().RedoQueueKb = 23;
        CheckLocal("Configured peer without a replica DMV row stays visible", missingPeer, Level.Unknown, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            var row = view.Local.Single();
            Require(view.HasPath && view.Target?.Name == "Node2", "Missing replica state removed the configured secondary");
            Require(row.Healthy && row.HasUnknown && row.Metrics == null && row.Queue == null, "Local metrics filled a missing path");
        });

        var forwarder = Forwarder();
        forwarder.Databases[0].SynchronizationStateCode = 2;
        forwarder.Databases[0].GroupDatabaseId = "west-db";
        forwarder.Databases[0].RedoQueueKb = 42;
        var inbound = Database("DAG", "AGEYMP0_AWS", true, true, 2);
        inbound.GroupDatabaseId = "dag-db";
        inbound.SendQueueKb = 45;
        inbound.RedoQueueKb = 210;
        inbound.LagSeconds = 3;
        forwarder.Databases.Add(inbound);
        var differentCase = Database("AGEYMP0_AWS", "Node1", false, true, 1);
        differentCase.DatabaseName = "application";
        forwarder.Databases.Add(differentCase);
        CheckLocal("Forwarder pairs exact database names across catalogs", forwarder, Level.Unknown, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            Require(view.StatusHeader == "Inbound link" && view.Local.Count == 2, "Forwarder scope lost");
            var row = view.Local.Single(r => r.Name == "Application");
            Require(row.First.Text == "Synchronized" && row.State.Text == "Synchronizing" && !row.HasIssue, "Healthy async path misclassified");
            Require(row.Metrics == inbound && row.Redo && row.Queue == 210 && row.Lag == 3, "Forwarder used the physical copy's metrics");
            Require(view.Local.First().HasUnknown && view.Local.First().Queue == null, "Case-distinct database borrowed metrics");
            Require(view.Local.All(r => r.Matches("  APPLI  ")) && !row.Matches("missing"), "Search did not match database names");
            Require(view.Databases.Count(r => r.Matches("node2")) == 1, "Replica search lost its scope");
        });

        var global = new DistributedAgHealthSnapshot { GroupName = "DAG", IsDistributed = true };
        global.Members.Add(Member("DAG", "East", true, true, 1));
        global.Members.Add(Member("DAG", "West", true, false, 2));
        global.Members.Add(Member("East", "Node1", false, true, 1));
        global.Members.Add(Member("East", "Node2", false, false, 2));
        global.Databases.Add(Database("East", "Node1", false, true, 1));
        global.Databases.Add(Database("East", "Node2", false, false, 2));
        var outbound = Database("DAG", "West", true, false, 2);
        outbound.SendQueueKb = 1024;
        outbound.RedoQueueKb = 38;
        outbound.LagSeconds = 8;
        global.Databases.Add(outbound);
        CheckLocal("Global primary reports the forwarder's send path", global, Level.Healthy, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            var row = view.Local.Single();
            Require(view.StatusHeader == "Outbound link" && view.Targets.Single().Name == "West", "Physical peer used as DAG target");
            Require(row.Metrics == outbound && !row.Redo && row.Queue == 1024 && row.Lag == 8, "Outbound metrics lost");
        });

        var physicalSecondary = Forwarder();
        physicalSecondary.Members.RemoveAt(1);
        physicalSecondary.Members.Single(m => m.Name == "Node1").RoleCode = 2;
        physicalSecondary.Members.Single(m => m.Name == "Node1").ConnectedStateCode = 1;
        physicalSecondary.Databases[0].RoleCode = 2;
        physicalSecondary.Databases[0].LagSeconds = 9;
        physicalSecondary.Databases[0].RedoQueueKb = 720;
        CheckLocal("Local secondary has useful metrics without a DAG role", physicalSecondary, Level.Unknown, Level.Healthy, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            var row = view.Local.Single();
            Require(!view.HasPath && view.StatusHeader == "Local copy" && row.Lag == 9 && row.Queue == 720,
                "Local secondary data lost or presented as DAG lag");
        });

        var unavailable = RegularSecondary();
        unavailable.Members[1].ConnectedStateCode = 0;
        CheckLocal("A disconnected path opens the connection error", unavailable, Level.Critical, Level.Critical, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            Require(view.InspectConnection(view.Target), "Healthy database report hid disconnected replica");
        });

        var recovery = RegularSecondary();
        recovery.Databases[0].DatabaseStateCode = 2;
        recovery.Databases[0].SynchronizationStateCode = 0;
        CheckLocal("Critical data movement has priority over recovery", recovery, Level.Critical, Level.Critical, snapshot =>
        {
            var view = new DistributedAgDashboardView(snapshot);
            Require(view.Local.Single().State.Level == Level.Critical, "Recovery hid data movement failure");
            Require(!view.InspectConnection(view.Target), "A database failure should open database details");
            Require(view.Databases.Single().Matches("secondary"), "Replica role was absent from search");
        });

        var sorted = RegularSecondary();
        var critical = Database("Regular", "Node2", false, true, 2);
        critical.DatabaseName = "Zebra";
        critical.IsSuspended = true;
        var warning = Database("Regular", "Node2", false, true, 2);
        warning.DatabaseName = "Sales";
        warning.SynchronizationHealthCode = 1;
        var unknown = new DistributedAgDatabaseHealth { GroupName = "Regular", MemberName = "Node2", DatabaseName = "Audit", IsLocal = true };
        sorted.Databases.AddRange(new[] { warning, unknown, critical });
        CheckLocal("Local grid prioritizes issues then missing rows", sorted, Level.Critical, Level.Critical, snapshot =>
        {
            var rows = new DistributedAgDashboardView(snapshot).Local;
            Require(rows.Select(r => r.Name).SequenceEqual(new[] { "Zebra", "Sales", "Audit", "Application" }), "Priority order changed");
            Require(rows.Count(r => r.HasIssue) == 2 && rows.Count(r => r.HasUnknown) == 1 && rows.Count(r => r.Healthy) == 1,
                "Status filters lost or duplicated database rows");
        });
    }
}
