using System;
using System.Data;

namespace AxialSqlTools
{
    internal static class OperationsTests
    {
        public static void Run()
        {
            var jobs = new DataTable();
            jobs.Columns.Add("JobId", typeof(Guid));
            jobs.Columns.Add("Result");
            Check(HealthOperations.JobsSummary(null, out var warning) == "Unknown" && !warning, "Job query failed");
            Check(HealthOperations.JobsSummary(jobs, out warning) == "No runs in 24h" && !warning, "Empty job history");
            var id = Guid.NewGuid();
            jobs.Rows.Add(id, "Succeeded");
            Check(HealthOperations.JobsSummary(jobs, out warning) == "0 failed in 24h" && !warning, "Successful run");
            jobs.Rows.Add(id, "Failed");
            jobs.Rows.Add(id, "Failed");
            Check(HealthOperations.JobsSummary(jobs, out warning) == "1 failed in 24h" && warning,
                "Count distinct failed jobs, including a failure followed by a success");
            jobs.Rows.Add(Guid.NewGuid(), "Canceled");
            Check(HealthOperations.JobsSummary(jobs, out warning) == "1 failed, 1 canceled in 24h" && warning,
                "Report cancellations separately");

            var db = new DataTable();
            db.Columns.Add("Database");
            db.Columns.Add("Recovery");
            db.Columns.Add("LastFull", typeof(DateTime));
            db.Columns.Add("LastLog", typeof(DateTime));
            db.Columns.Add("AsOf", typeof(DateTime));
            db.Columns.Add("InAG", typeof(bool));
            db.Columns.Add("State");
            Check(HealthOperations.BackupSummary(null, 24, 15, out warning) == "Unknown" && !warning, "Missing sample");
            Check(HealthOperations.BackupSummary(db, 24, 15, out warning) == "No user databases" && !warning,
                "An empty scope is not proof of coverage");

            var now = new DateTime(2026, 7, 4, 2, 15, 0);
            db.Rows.Add("Inventory", "SIMPLE", now.AddHours(-24), DBNull.Value, now, false, "ONLINE");
            Check(HealthOperations.Coverage(db, 24, 15).Rows[1]["InTarget"].Equals("N/A"), "SIMPLE excludes log");
            db.Rows.Add("Orders", "FULL", now.AddHours(-10), now.AddMinutes(-15), now, false, "ONLINE");
            db.Rows.Add("Bulk", "BULK_LOGGED", now.AddHours(-4), now.AddMinutes(-7), now, true, "ONLINE");
            var groups = HealthOperations.Coverage(db, 24, 15);
            Check(HealthOperations.BackupSummary(db, 24, 15, out warning) == "Within target" && !warning,
                "Compare against SQL server time, including exact target boundaries");
            Check(groups.Rows[0]["InTarget"].Equals("3 / 3") && groups.Rows[0]["Database"].Equals("Inventory") &&
                  groups.Rows[1]["InTarget"].Equals("2 / 2") && groups.Rows[1]["Database"].Equals("Orders"),
                "Compute oldest database independently for each target");

            db.Rows[1]["LastLog"] = now.AddMinutes(-15).AddSeconds(-1);
            db.Rows[1]["LastFull"] = now.AddHours(-26);
            Check(HealthOperations.BackupSummary(db, 24, 15, out warning) == "1 overdue" && warning,
                "Two missed targets for one database count once");
            Check(HealthOperations.Coverage(db, 24, 15).Rows[1]["Age"].Equals(">15m"), "Sub-minute overdue");
            Check(HealthOperations.BackupSummary(db, 48, 30, out warning) == "Within target" && !warning,
                "Changing targets reevaluates the sample");

            db.Rows[1]["InAG"] = true;
            db.Rows.Add("No history", "FULL", DBNull.Value, DBNull.Value, now, false, "ONLINE");
            db.Rows.Add("Clock skew", "SIMPLE", now.AddMinutes(5), DBNull.Value, now, false, "ONLINE");
            db.Rows.Add("Unavailable", "FULL", now.AddDays(-9), now.AddDays(-9), now, false, "OFFLINE");
            Check(HealthOperations.BackupSummary(db, 24, 15, out warning) == "4 unknown" && !warning,
                "Missing evidence or stale local AG history is inconclusive");
            groups = HealthOperations.Coverage(db, 24, 15);
            Check(groups.Rows[0]["Unknown"].Equals(4) && groups.Rows[0]["InTarget"].Equals("2 / 6") &&
                  groups.Rows[1]["Unknown"].Equals(3) && groups.Rows[1]["InTarget"].Equals("1 / 4"),
                "Unknown databases are included in the relevant denominators");
            db.Rows[0]["LastFull"] = now.AddDays(-5);
            Check(HealthOperations.BackupSummary(db, 24, 15, out warning) == "1 overdue, 4 unknown" && warning,
                "Unknowns must not hide confirmed misses");
        }

        private static void Check(bool result, string scenario)
        {
            if (!result) throw new Exception(scenario);
        }
    }
}
