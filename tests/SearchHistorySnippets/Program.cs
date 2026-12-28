using Newtonsoft.Json;
using System;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace AxialSqlTools
{
    // Redirect the linked service to a private fixture, even on Windows.
    internal static class Environment
    {
        public enum SpecialFolder { ApplicationData }
        public static string Root = Directory.CreateTempSubdirectory("axial-forms-").FullName;
        public static string GetFolderPath(SpecialFolder _) => Root;
    }

    internal static class SettingsManager
    {
        public static string Mode = "TextFiles";
        public static string GetQueryHistoryStorageMode() => Mode;
        public static string GetQueryHistoryTextFileFolder() => Environment.Root;
        public static string GetQueryHistoryConnectionString() => throw new InvalidOperationException();
        public static string GetQueryHistoryTableNameOrDefault() => throw new InvalidOperationException();
    }

    internal static class Program
    {
        private static int checks;
        private static void Check(bool ok, string description)
        {
            if (!ok) throw new Exception(description);
            checks++;
        }

        private static async Task Main()
        {
            try
            {
                Search();
                await History();
                Snippets();
                Console.WriteLine($"{checks} search, history and snippet assertions passed.");
            }
            finally { Directory.Delete(Environment.Root, true); }
        }

        private static void Search()
        {
            var word = new SearchExpression("id", true, false);
            Check(word.TryPreview("select [Id] from dbo.T", null, null, out _), "bracketed identifier");
            Check(!word.TryPreview("order_id id2 @id", null, null, out _), "partial identifier");
            Check(word.TryPreview("select 1", "Job id", null, out _), "job name");
            Check(word.TryPreview("select 1", null, "step id", out _), "step name");
            var literal = new SearchExpression("!%_[]", false, false);
            Check(literal.Pattern == "%!!!%!_![]%", "literal escaping");
            Check(literal.Match("ab!%_[]").Success, "literal highlighting");
            var like = new SearchExpression("%Customer_7%", false, true);
            Check(like.Pattern == "%Customer_7%", "LIKE pattern");
            Check(like.Match("abcCustomerA7abc").Value == "CustomerA7", "wildcard highlighting");
            Check(new SearchExpression("%a[0-9]%", false, true).Match("a2").Success, "SQL range");
            Check(new SearchExpression("%[]]%", false, true).Match("a]b").Value == "]", "literal closing bracket");
            Check(new SearchExpression("%[^]]%", false, true).Match("]b").Value == "b", "negated closing bracket");
            Check(new SearchExpression("%[z-a]%", false, true).TryPreview("source", null, null, out var preview) &&
                preview == "source", "unsupported regex range does not abort a SQL LIKE search");
            var table = new DataTable();
            foreach (var column in new[] { "NavigationTypeDesc", "ScriptDatabaseName", "ScriptSchemaName", "ScriptObjectName", "ObjectName" })
                table.Columns.Add(column);
            string activeEditor = "Server=Search-A;Database=master;Integrated Security=true;TrustServerCertificate=True";
            var captured = new QuickSearchNavigationTarget(activeEditor);
            activeEditor = "Server=Editor-B;Database=Target;Integrated Security=true";
            var row = table.Rows.Add("USER_TABLE", "Target", "sales", "Order]", "misleading display value");
            var result = QuickSearchNavigationTarget.FromResult(row);
            var target = captured.ForObject(result);
            Check(target.DataSource == "Search-A" && target.InitialCatalog == "Target" && target.IntegratedSecurity && target.TrustServerCertificate,
                "tab change must not affect server, catalog or options");
            string changedHost = new Microsoft.Data.SqlClient.SqlConnectionStringBuilder(activeEditor).DataSource;
            Check(!QuickSearchNavigationTarget.IsExpectedEditor(target, changedHost, "Target"), "reject different server");
            Check(!QuickSearchNavigationTarget.IsExpectedEditor(target, "Search-A", "master"), "reject different database");
            Check(QuickSearchNavigationTarget.IsExpectedEditor(target, "search-a", "Target"), "accept captured server and catalog");
            var job = table.Rows.Add("SQL_AGENT_JOB", "msdb", "dbo", "Backup", "Backup / Step 1");
            var jobTarget = QuickSearchNavigationTarget.FromResult(job);
            Check(captured.ForObject(jobTarget).InitialCatalog == "msdb" && jobTarget.ObjectName == "Backup", "job target from same search");
            var host = new Microsoft.SqlServer.Management.Common.SqlConnectionInfo
                { ServerName = "Search-A", DatabaseName = "master", UserName = "tester" };
            var jobSelection = JobQuickView.JobQuickViewSelection.FromSearch(host, "Search-A", jobTarget.ObjectName);
            host.ServerName = "Editor-B";
            Check(jobSelection.JobName == "Backup" && jobSelection.ServerName == "Search-A", "captured job identity");
            using (var connection = jobSelection.CreateConnection())
                Check(connection.DataSource == "Search-A" && connection.Database == "msdb", "job connection snapshot");
            bool rejected = false;
            try { JobQuickView.JobQuickViewSelection.FromSearch(host, "Search-A", jobTarget.ObjectName); }
            catch (InvalidOperationException) { rejected = true; }
            Check(rejected, "reject a mismatched job server");
            Check(result.DatabaseName == "Target" && result.ObjectName == "Order]" && result.SchemaName == "sales", "captured target");
        }

        private static async Task History()
        {
            var start = new DateTime(2026, 12, 24);
            string Record(int i) => JsonConvert.SerializeObject(new { StartTime = start.AddMilliseconds(i / 2),
                QueryText = $"select {i}", DatabaseName = "db_1", DataSource = "SQL" });
            File.WriteAllLines(Path.Combine(Environment.Root, "b.jsonl"), Enumerable.Range(0, 153).Select(Record));
            File.WriteAllLines(Path.Combine(Environment.Root, "a.jsonl"), Enumerable.Range(153, 60).Select(Record).Reverse());
            File.WriteAllLines(Path.Combine(Environment.Root, "other.jsonl"), new[] { "bad json", "null", "{}",
                JsonConvert.SerializeObject(new { StartTime = start.AddDays(1).AddMilliseconds(-1), QueryText = "end" }),
                JsonConvert.SerializeObject(new { StartTime = start.AddDays(1), QueryText = "next" }) });
            var request = new QueryHistoryViewModel { From = start, Until = start.AddDays(1), Server = "sql", Database = "_1", Query = "SELECT" };
            request.MinimumMilliseconds = 250;
            request.FailuresOnly = true;
            using (var sql = new Microsoft.Data.SqlClient.SqlCommand())
            {
                request.ConfigureCommand(sql, "[Archive].[dbo].[History]", new QueryHistoryRecord { Id = 202 });
                Check(sql.CommandText.Contains("[Archive].[dbo].[History]") && sql.CommandText.Contains("TOP (101)") &&
                    sql.CommandText.Contains("[QueryID] < @After") && (int)sql.Parameters["@After"].Value == 202,
                    "database keyset and sentinel");
                Check(sql.CommandText.Contains("[StartTime] < @Until") && (DateTime)sql.Parameters["@Until"].Value == start.AddDays(1),
                    "database exclusive end");
                Check((string)sql.Parameters["@Database"].Value == "%!_1%", "literal underscore");
                Check(sql.CommandText.Contains("CAST([FinishTime] AS datetime2(3)) >= DATEADD(millisecond, @MinMs, CAST([StartTime] AS datetime2(3)))") &&
                    (int)sql.Parameters["@MinMs"].Value == 250, "minimum duration in SQL");
                Check(sql.CommandText.Contains("LOWER([ExecResult]) LIKE '%fail%'") && sql.CommandText.Contains("'%error%'"),
                    "failures predicate in SQL");
                var parser = new Microsoft.SqlServer.TransactSql.ScriptDom.TSql170Parser(true);
                parser.Parse(new StringReader(sql.CommandText), out var errors);
                Check(errors.Count == 0, "valid SQL command");
            }
            request.MinimumMilliseconds = 0;
            request.FailuresOnly = false;
            var first = await request.LoadAsync(null, CancellationToken.None);
            Check(first.Rows.Count == 100 && first.More, "first page");
            Check(first.Skipped == 3, "malformed rows counted");
            var second = await request.LoadAsync(first.Rows.Last(), CancellationToken.None);
            var third = await request.LoadAsync(second.Rows.Last(), CancellationToken.None);
            Check(second.Rows.Count == 100 && third.Rows.Count == 13 && !third.More, "remaining pages");
            Check(first.Rows.Concat(second.Rows).Concat(third.Rows).Select(r => r.QueryText).Distinct().Count() == 213, "tie-safe paging");
            var last = new QueryHistoryViewModel { From = start.AddHours(23), Until = start.AddDays(1) };
            Check((await last.LoadAsync(null, CancellationToken.None)).Rows.Single().QueryText == "end", "exclusive next midnight");
            bool canceled = false;
            try { await request.LoadAsync(null, new CancellationToken(true)); }
            catch (OperationCanceledException) { canceled = true; }
            Check(canceled, "cancellation");
            string Timed(int milliseconds, string result) => JsonConvert.SerializeObject(new { StartTime = start,
                FinishTime = start.AddMilliseconds(milliseconds), ExecResult = result, DatabaseName = "timed" });
            File.WriteAllLines(Path.Combine(Environment.Root, "timed.jsonl"), new[] {
                Timed(1000, "Success"), Timed(999, "Failure"), Timed(1000, "Failed"), Timed(2000, "Error"),
                Timed(2000, "Cancelled"), Timed(1000, "Halted"), Timed(2000, "TimedOut") });
            var timed = new QueryHistoryViewModel { Database = "timed", MinimumMilliseconds = 1000, FailuresOnly = true };
            Check((await timed.LoadAsync(null, CancellationToken.None)).Rows.Count == 4, "failed, duration at or above threshold");
            timed.MinimumMilliseconds = 0;
            Check((await timed.LoadAsync(null, CancellationToken.None)).Rows.Count == 5, "failures only");
            timed.FailuresOnly = false;
            timed.MinimumMilliseconds = 1000;
            Check((await timed.LoadAsync(null, CancellationToken.None)).Rows.Count == 6, "minimum duration only");
            SettingsManager.Mode = "Disabled";
            Check((await new QueryHistoryViewModel().LoadAsync(null, CancellationToken.None)).Status.Contains("disabled"), "disabled state");
        }

        private static void Snippets()
        {
            Check(SnippetService.SnippetFilePath.StartsWith(Environment.Root, StringComparison.Ordinal), "isolated path");
            var vm = new SnippetManagerViewModel();
            var initial = vm.Filter("sel").First(s => s.Prefix == "sel");
            var draft = vm.Begin(initial, true);
            Check(!File.Exists(SnippetService.SnippetFilePath), "duplicate is a draft");
            Check(vm.Validate("SeL", "select 1") != null && vm.Validate("a b", "x") != null, "duplicate and invalid prefixes");
            var saved = vm.Save(draft.Prefix, "first", "select 1984");
            Check(vm.Filter("1984").Single().Id == saved.Id, "body filter");
            var next = vm.Begin(initial, true);
            Check(next.Prefix != saved.Prefix, "unique duplicate suffix");
            vm.Finish();
            vm.Begin(saved, false);
            Check(vm.Changed(saved.Prefix, "second", saved.Body), "dirty detection");
            vm.Save(saved.Prefix, "second", saved.Body);
            Check(vm.Filter("1984").Single().Description == "second", "atomic update");
            File.WriteAllText(Path.Combine(Environment.Root, "empty.sql"), "   ");
            File.WriteAllText(Path.Combine(Environment.Root, "nonempty.sql"), "SELECT 1");
            Check(SnippetService.ImportFromLegacyFolder(Environment.Root, out int skipped) == 1 && skipped == 1 &&
                !SnippetService.SnippetDictionary.ContainsKey("empty"), "skip imports that would erase the prefix on expansion");
            string path = SnippetService.SnippetFilePath;
            File.WriteAllText(path, "corrupt");
            vm.Begin(saved, false);
            bool rejected = false;
            try { vm.Save(saved.Prefix, "third", saved.Body); } catch (IOException) { rejected = true; }
            Check(rejected && vm.Editing && File.ReadAllText(path) == "corrupt", "failed write preserves draft and external content");
            Check(SnippetService.SnippetDictionary[saved.Prefix].Description == "second", "failed write preserves expansion");
            vm.Reload();
            Check(SnippetService.LoadError != null, "invalid config surfaced");
            bool blocked = false;
            try { SnippetService.DeleteSnippet(saved.Id); } catch (InvalidOperationException) { blocked = true; }
            Check(blocked && File.ReadAllText(path) == "corrupt", "invalid config protected");
        }
    }
}
