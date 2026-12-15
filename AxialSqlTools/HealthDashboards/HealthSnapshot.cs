using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Text;

namespace AxialSqlTools
{
    // Published readings are immutable. Consecutive snapshots can share slow readings.
    internal sealed class HealthReading
    {
        internal readonly DataTable Rows;
        internal readonly DateTime At;
        internal readonly string Error;
        internal DataRow First => Rows != null && Rows.Rows.Count > 0 ? Rows.Rows[0] : null;

        internal HealthReading(DateTime at, DataTable rows, string error = null)
        {
            At = at;
            Rows = rows;
            Error = error;
        }

        internal bool Due(DateTime now, int seconds) =>
            now < At || (now - At).TotalSeconds >= (Error == null ? seconds : Math.Max(30, seconds));
    }

    internal static class HealthData
    {
        internal static string Str(this DataRow row, string column, string fallback = "N/A") =>
            row == null || row.IsNull(column) ? fallback : Convert.ToString(row[column], CultureInfo.CurrentCulture);

        internal static long? Number(this DataRow row, string column) =>
            row == null || row.IsNull(column) ? (long?)null : Convert.ToInt64(row[column], CultureInfo.InvariantCulture);

        internal static bool Flag(this DataRow row, string column) =>
            row != null && !row.IsNull(column) && Convert.ToBoolean(row[column], CultureInfo.InvariantCulture);

        internal static string Value(double? number, string format = "N0", string suffix = "") =>
            !number.HasValue || double.IsNaN(number.Value) ? "N/A" : number.Value.ToString(format, CultureInfo.CurrentCulture) + suffix;

        internal static string Duration(long? seconds)
        {
            if (!seconds.HasValue) return "N/A";
            long s = Math.Max(0, seconds.Value);
            if (s >= 86400) return $"{s / 86400}d {s / 3600 % 24}h";
            if (s >= 3600) return $"{s / 3600}h {s / 60 % 60}m";
            return s >= 60 ? $"{s / 60}m {s % 60}s" : s + "s";
        }

        internal static IEnumerable<DataRow> All(this HealthReading reading) =>
            reading?.Rows?.Rows.Cast<DataRow>() ?? Enumerable.Empty<DataRow>();
    }

    internal sealed class HealthSnapshot
    {
        internal HealthReading Core, Cpu, Counters, Requests, Storage, Files, TempDb, Availability, Databases, Jobs, Backups;
        internal DateTime At => Core.At;
        internal DataRow Server => Core.First;
        internal long CollectionMs;
        internal string WaitError;
        internal Dictionary<string, double> WaitSeconds;
        internal double IntervalSeconds;
        internal double[] Rates;
        internal static readonly string[] CounterNames = { "BatchRequests", "Compilations", "PageReads", "PageWrites", "LogFlushes", "Transactions", "LockWaits" };
        internal int Active => (int)(Server.Number("ActiveRequests") ?? 0);
        internal int Blocked => (int)(Server.Number("BlockedRequests") ?? 0);
        internal bool SameInstance(HealthSnapshot other) => other != null &&
            Server.Str("ServerName") == other.Server.Str("ServerName") &&
            Server.Number("StartTicks") == other.Server.Number("StartTicks") &&
            Server.Str("ServiceName") == other.Server.Str("ServiceName");

        internal double CpuPercent
        {
            get
            {
                var age = Cpu?.First.Number("SampleAgeSeconds");
                if (!age.HasValue || age < 0 || age + (At - Cpu.At).TotalSeconds > 180) return double.NaN;
                return Cpu.First.Number("CpuPercent") ?? double.NaN;
            }
        }

        internal double WaitRate => WaitSeconds == null || IntervalSeconds <= 0
            ? double.NaN : WaitSeconds.Values.Sum() / IntervalSeconds;

        internal DataRow Head
        {
            get
            {
                var chains = Requests.All().ToLookup(r => r.Number("HeadBlockerId"));
                return Requests.All().Where(r => r.Flag("IsHeadBlocker"))
                    .OrderByDescending(r => chains[r.Number("SessionId")].Count()).FirstOrDefault();
            }
        }

        internal DataRow LowestSpace => Storage.All().Where(r => !r.IsNull("FreePct"))
            .OrderBy(r => Convert.ToDouble(r["FreePct"])).FirstOrDefault();

        internal bool LowSpace => LowestSpace != null && Convert.ToDouble(LowestSpace["FreePct"]) < 10;
        internal bool AgIssue => Availability.All().Any(r =>
            r.Flag("Suspended") || r.Str("Connection") == "DISCONNECTED" ||
            r.Str("Health") == "NOT_HEALTHY" || r.Str("Health") == "PARTIALLY_HEALTHY" ||
            r.Str("DatabaseHealth") == "NOT_HEALTHY" || r.Str("DatabaseHealth") == "PARTIALLY_HEALTHY");

        internal bool AgPartial => Availability.All().Any(r => r.IsNull("Health") || r.IsNull("Connection") ||
            (!r.IsNull("DatabaseName") && r.IsNull("DatabaseHealth")));

        internal string Errors()
        {
            var errors = new List<string>();
            void Check(string label, HealthReading value)
            {
                if (value?.Error != null) errors.Add(label + " - " + value.Error);
            }
            Check("CPU", Cpu);
            Check("Counters", Counters);
            Check("Requests", Requests);
            Check("Volumes", Storage);
            Check("tempdb", TempDb);
            Check("Availability", Availability);
            Check("Databases", Databases);
            Check("SQL Agent", Jobs);
            Check("Backups", Backups);
            if (WaitError != null) errors.Add("Waits - " + WaitError);
            return string.Join(Environment.NewLine, errors);
        }

        internal string Report(int fullHours, int logMinutes, string state)
        {
            var output = new StringBuilder();
            output.AppendLine($"{Server.Str("ServerName")} | {At.ToLocalTime():yyyy-MM-dd HH:mm:ss} local | SQL Server {Server.Str("ProductVersion")}");
            if (!string.IsNullOrEmpty(state)) output.AppendLine(state);
            if (Errors().Length > 0) output.AppendLine("Incomplete sample. Some checks were unavailable.");
            output.AppendLine($"{Active} active requests, {Blocked} blocked. SQL CPU {HealthData.Value(CpuPercent, "N0", "%")}, batches/sec {HealthData.Value(Rates[0])}.");
            if (Blocked > 0)
            {
                output.AppendLine("Longest blocking wait " + HealthData.Duration(Server.Number("LongestWaitSeconds")) + ".");
                var root = Head;
                if (root != null)
                    output.AppendLine($"Head blocker {root.Str("SessionId")} ({root.Str("Status")}), {root.Str("OpenTransactions")} open transaction(s).");
            }
            output.AppendLine($"User databases online {Server.Str("OnlineDatabases")}/{Server.Str("TotalDatabases")}. Memory grants pending {Counters.First.Str("GrantsPending")}.");
            var disk = LowestSpace;
            if (disk != null) output.AppendLine($"Lowest free space on {disk.Str("Volume")} {disk["FreeGB"]:N1} GB ({disk["FreePct"]:N1}%).");
            if (Availability?.Rows?.Rows.Count > 0) output.AppendLine(AgIssue ? "Always On needs attention." : AgPartial ? "Always On data is incomplete." : "No reported Always On alerts.");
            if (Jobs?.Rows != null) output.AppendLine("SQL Agent - " + HealthOperations.JobsSummary(Jobs.Rows, out _) + ".");
            if (Backups?.Rows != null) output.AppendLine("Local backups - " + HealthOperations.BackupSummary(Backups.Rows, fullHours, logMinutes, out _) + ".");
            return output.ToString();
        }
    }
}
