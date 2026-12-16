using System;
using System.Collections.Generic;
using System.Data;

namespace AxialSqlTools
{
    internal static class HealthOperations
    {
        // Job history stores local start dates, HHMMSS times and durations (hours can exceed 23).
        // Use completion time for the rolling window, including long jobs that started before it.
        internal const string Jobs = @"
DECLARE @now datetime = GETDATE();
WITH Summaries AS
(
    SELECT h.job_id, h.instance_id, h.[server], h.run_status, h.run_duration,
           LAG(h.instance_id, 1, 0) OVER
               (PARTITION BY h.job_id, ISNULL(h.[server], N'') ORDER BY h.instance_id) AS previous_id,
           DATEADD(second, h.run_time / 10000 * 3600 + h.run_time / 100 % 100 * 60 + h.run_time % 100,
                   TRY_CONVERT(datetime, CONVERT(char(8), h.run_date), 112)) AS started
    FROM msdb.dbo.sysjobhistory AS h
    WHERE h.step_id = 0 AND h.run_status IN (0, 1, 3)
),
Recent AS
(
    SELECT r.job_id, r.instance_id, r.previous_id, r.[server], r.run_status, r.run_duration, r.started,
           MAX(r.instance_id) OVER (PARTITION BY r.job_id) AS latest,
           MAX(CASE WHEN r.run_status = 0 THEN r.instance_id END) OVER (PARTITION BY r.job_id) AS last_failure,
           MAX(CASE WHEN r.run_status = 3 THEN r.instance_id END) OVER (PARTITION BY r.job_id) AS last_cancel
    FROM Summaries AS r
    WHERE DATEADD(second, r.run_duration / 10000 * 3600 + r.run_duration / 100 % 100 * 60
                          + r.run_duration % 100, r.started) BETWEEN DATEADD(hour, -24, @now) AND @now
)
SELECT j.name AS [Job], r.started AS [Start],
       CONCAT(r.run_duration / 10000, ':', RIGHT('0' + CONVERT(varchar(2), r.run_duration / 100 % 100), 2),
              ':', RIGHT('0' + CONVERT(varchar(2), r.run_duration % 100), 2)) AS [Duration],
       CASE r.run_status WHEN 0 THEN 'Failed' WHEN 1 THEN 'Succeeded' WHEN 3 THEN 'Canceled' END AS [Result],
       detail.step_name AS [Step], COALESCE(NULLIF(detail.message, N''), summary.message) AS [Message],
       r.job_id AS [JobId]
FROM Recent AS r
INNER JOIN msdb.dbo.sysjobs_view AS j ON j.job_id = r.job_id
INNER JOIN msdb.dbo.sysjobhistory AS summary ON summary.instance_id = r.instance_id
OUTER APPLY
(
    -- Never attribute a step from another run or another target server to this outcome.
    SELECT TOP (1) s.step_name, s.message
    FROM msdb.dbo.sysjobhistory AS s
    WHERE s.job_id = r.job_id AND s.step_id > 0
      AND s.instance_id > r.previous_id AND s.instance_id < r.instance_id
      AND ISNULL(s.[server], N'') = ISNULL(r.[server], N'')
      AND (r.run_status <> 0 OR s.run_status = 0)
    ORDER BY s.instance_id DESC
) AS detail
WHERE r.instance_id IN (r.latest, r.last_failure, r.last_cancel)
ORDER BY r.instance_id DESC;";

        // Match the current database incarnation. A dropped database can leave history
        // under a name that has since been reused. Missing visibility stays unknown.
        internal const string Backups = @"
DECLARE @now datetime = GETDATE();
SELECT d.name AS [Database], d.recovery_model_desc AS [Recovery],
       MAX(CASE WHEN b.[type] = 'D' THEN b.backup_finish_date END) AS [LastFull],
       MAX(CASE WHEN b.[type] = 'L' THEN b.backup_finish_date END) AS [LastLog],
       @now AS [AsOf], CONVERT(bit, CASE WHEN d.group_database_id IS NOT NULL
           OR d.replica_id IS NOT NULL THEN 1 ELSE 0 END) AS [InAG], d.state_desc AS [State]
FROM sys.databases AS d
LEFT JOIN sys.database_recovery_status AS rs ON rs.database_id = d.database_id
LEFT JOIN msdb.dbo.backupset AS b ON b.database_guid = rs.database_guid
    AND b.[type] IN ('D', 'L') AND b.is_damaged = 0 AND b.is_copy_only = 0
    AND b.backup_finish_date IS NOT NULL
WHERE d.database_id > 4 AND d.source_database_id IS NULL
GROUP BY d.database_id, d.name, d.recovery_model_desc, d.group_database_id, d.replica_id, d.state_desc
ORDER BY d.name;";

        internal static string JobsSummary(DataTable jobs, out bool warning)
        {
            warning = false;
            if (jobs == null) return "Unknown";
            if (jobs.Rows.Count == 0) return "No runs in 24h";

            var failed = new HashSet<Guid>();
            var canceled = new HashSet<Guid>();
            bool unknown = false;
            foreach (DataRow run in jobs.Rows)
            {
                if (!(run["JobId"] is Guid id)) { unknown = true; continue; }
                switch (run["Result"] as string)
                {
                    case "Failed": failed.Add(id); break;
                    case "Canceled": canceled.Add(id); break;
                    case "Succeeded": break;
                    default: unknown = true; break;
                }
            }
            warning = failed.Count > 0 || canceled.Count > 0;
            if (!warning && unknown) return "Unknown";
            string status = canceled.Count == 0 ? $"{failed.Count} failed" :
                failed.Count == 0 ? $"{canceled.Count} canceled" : $"{failed.Count} failed, {canceled.Count} canceled";
            return status + " in 24h";
        }

        internal static string BackupSummary(DataTable backups, int fullHours, int logMinutes, out bool warning)
        {
            warning = false;
            if (backups == null) return "Unknown";
            if (backups.Rows.Count == 0) return "No user databases";

            var full = new BackupGroup(log: false, target: fullHours);
            var log = new BackupGroup(log: true, target: logMinutes);
            int overdue = 0, unknown = 0;
            foreach (DataRow database in backups.Rows)
            {
                var fullStatus = full.Observe(database);
                var logStatus = log.Observe(database);
                if (fullStatus == Status.Overdue || logStatus == Status.Overdue) overdue++;
                else if (fullStatus == Status.Unknown || logStatus == Status.Unknown) unknown++;
            }

            warning = overdue > 0;
            if (!warning) return unknown == 0 ? "Within target" : $"{unknown} unknown";
            return unknown == 0 ? $"{overdue} overdue" : $"{overdue} overdue, {unknown} unknown";
        }

        internal static DataTable Coverage(DataTable backups, int fullHours, int logMinutes)
        {
            var result = new DataTable();
            foreach (var name in new[] { "Type", "Database", "Age", "Target", "InTarget" })
                result.Columns.Add(name, typeof(string));
            result.Columns.Add("Unknown", typeof(int));
            if (backups == null) return result;

            var full = new BackupGroup(log: false, target: fullHours);
            var log = new BackupGroup(log: true, target: logMinutes);
            foreach (DataRow database in backups.Rows)
            {
                full.Observe(database);
                log.Observe(database);
            }
            full.AppendTo(result);
            log.AppendTo(result);
            return result;
        }

        private enum Status { WithinTarget, Overdue, Unknown, Excluded }

        private sealed class BackupGroup
        {
            private readonly bool log;
            private readonly int target;
            private int total, current, unknown;
            private TimeSpan? oldest;
            private string oldestDatabase;

            internal BackupGroup(bool log, int target)
            {
                this.log = log;
                this.target = target;
            }

            internal Status Observe(DataRow database)
            {
                var recovery = database["Recovery"] as string;
                if (log && recovery == "SIMPLE") return Status.Excluded;
                total++;
                if (target <= 0 || (log && recovery != "FULL" && recovery != "BULK_LOGGED") ||
                    database["State"] as string != "ONLINE" ||
                    !(database["AsOf"] is DateTime asOf) ||
                    !(database[log ? "LastLog" : "LastFull"] is DateTime finish) || finish > asOf)
                {
                    unknown++;
                    return Status.Unknown;
                }

                TimeSpan age = asOf - finish;
                bool late = (log ? age.TotalMinutes : age.TotalHours) > target;
                // Local msdb cannot prove that a different replica missed its backup.
                if (late && (!(database["InAG"] is bool inAg) || inAg))
                {
                    unknown++;
                    return Status.Unknown;
                }
                if (!oldest.HasValue || age > oldest.Value)
                {
                    oldest = age;
                    oldestDatabase = database["Database"] as string;
                }
                if (late) return Status.Overdue;
                current++;
                return Status.WithinTarget;
            }

            internal void AppendTo(DataTable table)
            {
                string empty = total == 0 ? "N/A" : "Unknown";
                string limit = target > 0 ? target + (log ? "m" : "h") : "Unset";
                string age = empty;
                if (oldest.HasValue)
                {
                    var span = oldest.Value;
                    double targetMinutes = log ? target : target * 60.0;
                    // When just overdue, truncating seconds would display the target itself.
                    if (span.TotalMinutes > targetMinutes && span.TotalMinutes < targetMinutes + 1)
                        age = ">" + limit;
                    else if (span.TotalHours >= 1)
                        age = $"{(int)span.TotalHours}h {span.Minutes}m";
                    else
                        age = span.TotalMinutes < 1 ? "<1m" : $"{span.Minutes}m";
                }
                table.Rows.Add(log ? "Log" : "Full", oldestDatabase ?? empty, age, limit,
                    total == 0 ? "N/A" : $"{current} / {total}", unknown);
            }
        }
    }
}
