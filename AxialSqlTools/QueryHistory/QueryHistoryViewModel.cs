using Microsoft.Data.SqlClient;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace AxialSqlTools
{
    // One instance per applied filter. Paging uses the last visible row as a
    // boundary, so new executions don't push earlier records onto the next page.
    internal sealed class QueryHistoryViewModel
    {
        internal const int PageSize = 100;
        internal DateTime? From, Until;
        internal string Server, Database, Query;
        internal int MinimumMilliseconds;
        internal bool FailuresOnly;
        private static readonly string[] FailureTerms = { "fail", "error", "halted", "timeout", "timedout", "timed out" };
        private string mode, location, connectionString;

        internal sealed class Page
        {
            public List<QueryHistoryRecord> Rows = new List<QueryHistoryRecord>();
            public bool More;
            public string Status;
            public int Skipped;
        }

        public async Task<Page> LoadAsync(QueryHistoryRecord after, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (mode == null)
            {
                mode = SettingsManager.GetQueryHistoryStorageMode() ?? "Database";
                if (mode.Equals("TextFiles", StringComparison.OrdinalIgnoreCase))
                    location = SettingsManager.GetQueryHistoryTextFileFolder();
                else if (!mode.Equals("Disabled", StringComparison.OrdinalIgnoreCase))
                {
                    connectionString = SettingsManager.GetQueryHistoryConnectionString();
                    location = SettingsManager.GetQueryHistoryTableNameOrDefault();
                }
            }

            var page = new Page();
            if (mode.Equals("Disabled", StringComparison.OrdinalIgnoreCase))
            {
                page.Status = "Query history is disabled. Choose a storage location in Settings.";
                return page;
            }
            if (mode.Equals("TextFiles", StringComparison.OrdinalIgnoreCase))
            {
                if (!Directory.Exists(location)) throw new DirectoryNotFoundException("History folder unavailable. Check Query History in Settings.");
                LoadFiles(location, after, page, token);
            }
            else
            {
                if (string.IsNullOrEmpty(connectionString))
                    throw new InvalidOperationException("Set up the query history connection in Settings.");
                await LoadDatabaseAsync(after, page, token).ConfigureAwait(false);
            }
            page.More = page.Rows.Count > PageSize;
            if (page.More) page.Rows.RemoveRange(PageSize, page.Rows.Count - PageSize);
            foreach (var row in page.Rows)
            {
                string text = row.QueryText ?? string.Empty;
                row.QueryTextShort = text.Substring(0, Math.Min(text.Length, 240)).Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ').Trim();
            }
            page.Status = page.Rows.Count == 0 ? "No matching queries" : $"{page.Rows.Count:N0} queries on this page";
            page.Status += mode.Equals("TextFiles", StringComparison.OrdinalIgnoreCase) ? "  ·  Files" : "  ·  SQL Server";
            if (page.Skipped > 0) page.Status += $"  ·  {page.Skipped:N0} invalid records skipped";
            return page;
        }

        private async Task LoadDatabaseAsync(QueryHistoryRecord after, Page page, CancellationToken token)
        {
            using (var connection = new SqlConnection(connectionString))
            using (var command = connection.CreateCommand())
            {
                ConfigureCommand(command, location, after);
                await connection.OpenAsync(token).ConfigureAwait(false);
                using (var reader = await command.ExecuteReaderAsync(token).ConfigureAwait(false))
                {
                    while (await reader.ReadAsync(token).ConfigureAwait(false))
                    {
                        page.Rows.Add(new QueryHistoryRecord
                        {
                            Id = reader.GetInt32(0), Date = reader.GetDateTime(1), FinishTime = reader.GetDateTime(2),
                            ElapsedTime = reader[3].ToString(), TotalRowsReturned = reader.GetInt64(4),
                            ExecResult = reader[5].ToString(), QueryText = reader[6].ToString(),
                            DataSource = reader[7].ToString(), DatabaseName = reader[8].ToString(),
                            LoginName = reader[9].ToString(), WorkstationId = reader[10].ToString()
                        });
                    }
                }
            }
        }

        internal void ConfigureCommand(SqlCommand command, string location, QueryHistoryRecord after)
        {
            var name = SqlObjectName.Parse(location);
            string Quote(string part) => "[" + part.Replace("]", "]]") + "]";
            string table = (name.DatabaseName != null ? Quote(name.DatabaseName) + "." : "")
                + (name.SchemaName != null ? Quote(name.SchemaName) + "." : name.DatabaseName != null ? "." : "")
                + Quote(name.ObjectName);
            var conditions = new List<string>();
            void Filter(string parameter, string field, string text)
            {
                if (string.IsNullOrEmpty(text)) return;
                conditions.Add($"[{field}] LIKE {parameter} ESCAPE '!'");
                command.Parameters.Add(parameter, SqlDbType.NVarChar, -1).Value =
                    "%" + text.Replace("!", "!!").Replace("%", "!%").Replace("_", "!_").Replace("[", "![") + "%";
            }
            if (after != null)
            {
                conditions.Add("[QueryID] < @After");
                command.Parameters.Add("@After", SqlDbType.Int).Value = after.Id;
            }
            if (From.HasValue)
            {
                conditions.Add("[StartTime] >= @From");
                command.Parameters.Add("@From", SqlDbType.DateTime2).Value = From.Value;
            }
            if (Until.HasValue)
            {
                conditions.Add("[StartTime] < @Until");
                command.Parameters.Add("@Until", SqlDbType.DateTime2).Value = Until.Value;
            }
            if (MinimumMilliseconds > 0)
            {
                // DATETIME rounds a 1 ms DATEADD down to zero. Compare at millisecond precision.
                conditions.Add("CAST([FinishTime] AS datetime2(3)) >= DATEADD(millisecond, @MinMs, CAST([StartTime] AS datetime2(3)))");
                command.Parameters.Add("@MinMs", SqlDbType.Int).Value = MinimumMilliseconds;
            }
            if (FailuresOnly)
            {
                conditions.Add("(" + string.Join(" OR ", FailureTerms.Select(term =>
                    "LOWER([ExecResult]) LIKE '%" + term + "%'")) + ")");
            }
            Filter("@Server", "DataSource", Server);
            Filter("@Database", "DatabaseName", Database);
            Filter("@Query", "QueryText", Query);
            string where = conditions.Count > 0 ? "WHERE " + string.Join(" AND ", conditions) : "";
            command.CommandText = $@"SELECT TOP ({PageSize + 1}) [QueryID], [StartTime], [FinishTime], [ElapsedTime],
                [TotalRowsReturned], [ExecResult], [QueryText], [DataSource], [DatabaseName], [LoginName], [WorkstationId]
                FROM {table} {where} ORDER BY [QueryID] DESC";
        }

        private static int Compare(QueryHistoryRecord left, QueryHistoryRecord right)
        {
            int byDate = right.Date.CompareTo(left.Date);
            if (byDate != 0) return byDate;
            int byFile = StringComparer.Ordinal.Compare(right.File, left.File);
            return byFile != 0 ? byFile : right.Id.CompareTo(left.Id);
        }

        private static bool Contains(string value, string filter) =>
            string.IsNullOrEmpty(filter) || (value ?? "").IndexOf(filter, StringComparison.OrdinalIgnoreCase) >= 0;

        // Files may include backfilled and out-of-order executions. Retain only
        // the best page plus one sentinel, regardless of total history size.
        internal void LoadFiles(string folder, QueryHistoryRecord after, Page page, CancellationToken token)
        {
            var matches = new SortedSet<QueryHistoryRecord>(Comparer<QueryHistoryRecord>.Create(Compare));
            foreach (string path in Directory.EnumerateFiles(folder, "*.jsonl"))
            {
                int lineNumber = 0;
                token.ThrowIfCancellationRequested();
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var reader = new StreamReader(stream))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        lineNumber++;
                        token.ThrowIfCancellationRequested();
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        QueryHistoryRecord row;
                        try { row = JsonConvert.DeserializeObject<QueryHistoryRecord>(line); }
                        catch (JsonException) { page.Skipped++; continue; }
                        if (row == null || row.Date == default(DateTime)) { page.Skipped++; continue; }
                        row.File = path;
                        row.Id = lineNumber;
                        if ((after != null && Compare(row, after) <= 0) || row.Date < From || row.Date >= Until
                            || (MinimumMilliseconds > 0 && (row.FinishTime - row.Date).TotalMilliseconds < MinimumMilliseconds)
                            || (FailuresOnly && !FailureTerms.Any(term => Contains(row.ExecResult, term)))
                            || !Contains(row.DataSource, Server) || !Contains(row.DatabaseName, Database)
                            || !Contains(row.QueryText, Query)) continue;
                        matches.Add(row);
                        if (matches.Count > PageSize + 1) matches.Remove(matches.Max);
                    }
                }
            }
            page.Rows = matches.ToList();
        }
    }
}
