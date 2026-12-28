using AxialSqlTools;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

// The storage tests use a temporary file and never access SSMS or credentials.
internal sealed class GitHubSyncProfile
{
    public string ProfileName { get; set; }
}

internal static class Program
{
    private static int passed;

    private static void Check(bool condition, string description)
    {
        if (!condition) throw new Exception(description);
        passed++;
    }

    private static void Reject<T>(Action action, string description) where T : Exception
    {
        try { action(); }
        catch (T) { passed++; return; }
        throw new Exception(description);
    }

    private static void VerifySelection()
    {
        var items = XElement.Parse(DatabaseSelection.Tokens(
            "Sales Ops, Logs_2025, - [dev%,A]],B], [ALL_DATABASES], -QA%, A&B")).Elements().ToArray();
        Check(items.Length == 6 && items[0].Value == "Sales Ops", "Keep embedded spaces");
        Check((string)items[1].Attribute("kind") == "name", "Underscores do not expand");
        Check(items[2].Value == "dev%,A],B" && (int)items[2].Attribute("exclude") == 1, "Quoted exclusion");
        Check((string)items[3].Attribute("kind") == "literal", "Quoted keyword is a name");
        Check((string)items[4].Attribute("kind") == "pattern" && items[4].Value == "QA%", "Wildcard");
        Check(items[5].Value == "A&B", "XML-safe identifier");
        Check(!XElement.Parse(DatabaseSelection.Tokens(null)).HasElements, "Server-only scope");
        Reject<InvalidOperationException>(() => DatabaseSelection.Tokens("[Open"), "Unclosed bracket");
        Reject<InvalidOperationException>(() => DatabaseSelection.Tokens("[A]B"), "Missing comma");
        Reject<InvalidOperationException>(() => DatabaseSelection.Tokens("A, -"), "Empty exclusion");
    }

    private static void VerifySync()
    {
        const string db = "sql/Databases/A/";
        var scope = new SyncScope("sql", new[] { "A" }, false, true, false);
        foreach (var path in new[] { "sql/Databases/AA/T.sql", "sql/Databases/a/X.sql", "sql2/Databases/A/X.sql",
            db + "../X.sql", db + "README.md", "sql/ServerConfiguration.md", "sql/Security/Logins/me.sql",
            "sql/ServerObjects/LinkedServers/X.sql", "sql/SQLServerAgent/unrelated/X.sql" })
            Check(!scope.Includes(path), "Outside scope " + path);
        Check(scope.Includes("sql/SQLServerAgent/Jobs/X.sql"), "Included job");
        Reject<InvalidOperationException>(() => new SyncScope("sql", new[] { "../db" }, true, true, true), "Bad path");
        Check(SyncPlan.BlobId("hello\n") == "ce013625030ba8dba906f756967f9e9ca394464a", "Git blob ID");
        var files = new Dictionary<string, string> { [db+"same.sql"]="hello\n", [db+"new.sql"]="SELECT N'ä'", [db+"m.sql"]="modified" };
        var remote = new Dictionary<string, string> { [db+"same.sql"]=SyncPlan.BlobId("hello\n"),
            [db+"m.sql"]="old", [db+"old.sql"]="old", ["sql/Databases/B/old.sql"]="untouched" };
        var plan = new SyncPlan("head", "tree", scope, files, remote, CancellationToken.None);
        Check(plan.Changes.Count == 3 && plan.Deletions == 1 && plan.Changes.First().IsDeletion, "Delete first");
        Check(plan.Changes.Single(c => c.Action == "Modify").Path == db+"m.sql", "Modified file");
        Check(plan.Changes.Single(c => c.Action == "Add").Path == db+"new.sql", "New file");
        Reject<InvalidOperationException>(() => plan.ValidateCommit("head", false), "Require approval");
        Reject<InvalidOperationException>(() => plan.ValidateCommit("changed", true), "Branch advanced");
        plan.ValidateCommit("head", true);
        var body = JObject.Parse(plan.TreeJson());
        Check((string)body["base_tree"] == "tree" && body["tree"].Count() == 3, "Single tree");
        Check(body["tree"][0]["sha"].Type == JTokenType.Null && body["tree"][0]["content"] == null, "Explicit null SHA");
        Check(body["tree"].Skip(1).All(entry => entry["sha"] == null && entry["content"] != null), "Only writes have content");
        Check((string)body["tree"][2]["content"] == files[db+"new.sql"], "Unicode content");
        var same = new SyncPlan("head", "tree", scope, files, files.ToDictionary(f => f.Key, f => SyncPlan.BlobId(f.Value)), CancellationToken.None);
        Reject<InvalidOperationException>(() => same.ValidateCommit("head", true), "Empty commit");
        Reject<OperationCanceledException>(() => new SyncPlan("head","tree",scope,files,remote,new CancellationToken(true)), "Cancellation");
        files.Add("other/danger.sql", "ignored");
        Reject<InvalidOperationException>(() => new SyncPlan("head","tree",scope,files,remote,CancellationToken.None), "Unknown export path");
    }

    private static void VerifyProfiles()
    {
        var folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N")));
        try
        {
            string path = Path.Combine(folder.FullName, "profiles.json");
            var store = new ProfileStore(path);
            var profiles = store.Load();
            profiles.Add(new GitHubSyncProfile { ProfileName = "First" });
            store.Save(profiles);
            profiles[0].ProfileName = "Second";
            store.Save(profiles);
            Check(store.Load().Single().ProfileName == "Second", "Save and replace");
            File.WriteAllText(path, "{");
            Reject<InvalidOperationException>(() => store.Save(profiles), "Preserve external edits");
            Reject<JsonException>(() => store.Load(), "Report malformed profiles");
            Reject<InvalidOperationException>(() => store.Save(profiles), "Never overwrite unreadable file");
            Check(File.ReadAllText(path) == "{" && folder.GetFiles().Length == 1, "Temp file removed");
        }
        finally { folder.Delete(true); }
    }

    private static void VerifyStatistics()
    {
        StatisticsSummaryStore.Clear();
        StatisticsSummaryStore.SetWindowOpen(true);
        var vm = new StatisticsSummaryViewModel();
        Check(!vm.CanPin && !vm.HasBaseline && vm.Results.Count == 1, "Empty state");
        StatisticsSummaryStore.BeginCapture(1);
        vm.RefreshFromStore();
        Check(vm.IsLoading && !vm.CanPin, "Loading state");
        StatisticsSummaryStore.Set(new StatisticsSummary { DataSource="A", TotalReads=100, TotalCpuMilliseconds=0,
            Tables={ new StatisticsTableSummary { TableName="Orders", TotalReads=80 },
                new StatisticsTableSummary { TableName="Users", TotalReads=20 } } }, 1);
        vm.RefreshFromStore();
        Check(vm.CanPin && !vm.HasBaseline && vm.Rows.Count == 2, "Single capture");
        vm.ToggleBaseline();
        Check(vm.Results.Count == 1 && vm.ComparisonLabel == "Pinned", "No duplicate view");
        StatisticsSummaryStore.BeginCapture(2);
        StatisticsSummaryStore.Set(new StatisticsSummary { DataSource="B", TotalReads=50, TotalCpuMilliseconds=2,
            Tables={ new StatisticsTableSummary { TableName="orders", TotalReads=40 },
                new StatisticsTableSummary { TableName="New", TotalReads=10 } } }, 2);
        vm.RefreshFromStore();
        Check(vm.HasBaseline && vm.CompareReads && vm.ReadDelta == "-50 (-50%)", "Reads delta");
        Check(vm.CpuDelta == "+2 ms" && vm.ElapsedDelta == "-", "Zero and missing baseline");
        Check(vm.SourceHint.Length > 0 && vm.Rows.Count == 3, "Different server warning and union of tables");
        Check(vm.Rows.Single(r => r.TableName == "orders").Change == -40, "Same table");
        Check(vm.Rows.Single(r => r.TableName == "Users").Change == -20, "Removed table");
        Check(vm.Rows.Single(r => r.TableName == "New").Change == 10, "New table");
        StatisticsSummaryStore.BeginCapture(3);
        StatisticsSummaryStore.Set(new StatisticsSummary { TotalCpuMilliseconds=4 }, 3);
        vm.RefreshFromStore();
        Check(!vm.CompareReads && vm.Rows.All(r => r.Change == null) && vm.CpuDelta == "+4 ms", "Pinned across captures without IO");
        vm.ToggleBaseline();
        Check(vm.CpuDelta == "+2 ms (+100%)", "Revert to previous");
        StatisticsSummaryStore.Clear();
    }

    private static void VerifyBuilds()
    {
        string index = BuildLookup.Index("SQL Server 2022", new AxialSqlToolsPackage.SQLVersionInfo
            { BuildNumber = new Version("16.0.4000.1"), KbNumber="1234567", UpdateName="Cumulative Update #13" });
        foreach (string value in new[] { "KB 1234567", "2022 CU13", "16.0.4000.1", "cu 13 kb1234567", "", "Cumulative Update 13" })
            Check(BuildLookup.Matches(index, BuildLookup.Terms(value)), "Build search " + value);
        Check(!BuildLookup.Matches(index, BuildLookup.Terms("2022 CU14")), "Require all terms");
    }

    private static void Main()
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        VerifySelection();
        VerifySync();
        VerifyProfiles();
        VerifyStatistics();
        VerifyBuilds();
        Console.WriteLine("Passed " + passed + " sync, statistics and build lookup checks.");
    }
}
