using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

namespace AxialSqlTools
{
    internal static class HealthStorage
    {
        // Query volume statistics once per containing directory, not once per data file.
        // On Linux the mount point is NULL, so keep separate directories distinguishable.
        internal const string Volumes = @"
;WITH Files AS
(
    SELECT f.database_id, f.file_id, f.file_guid, f.name, f.physical_name, f.type, f.size,
           d.name AS DatabaseName, d.log_reuse_wait_desc,
           LEFT(f.physical_name, LEN(f.physical_name) + 1 -
                CHARINDEX(N'/', REVERSE(REPLACE(f.physical_name, N'\', N'/'))))
                COLLATE Latin1_General_100_BIN2 AS Folder
    FROM sys.master_files AS f
    JOIN sys.databases AS d ON d.database_id = f.database_id
    WHERE d.state = 0 AND d.source_database_id IS NULL AND f.state = 0 AND f.type IN (0, 1)
), Folders AS
(
    SELECT Folder, database_id, file_id,
           ROW_NUMBER() OVER (PARTITION BY Folder ORDER BY database_id, file_id) AS rn
    FROM Files
), Mounts AS
(
    SELECT f.Folder, v.volume_mount_point, v.logical_volume_name, v.total_bytes, v.available_bytes
    FROM Folders AS f
    OUTER APPLY sys.dm_os_volume_stats(f.database_id, f.file_id) AS v
    WHERE f.rn = 1
)
SELECT COALESCE(NULLIF(m.volume_mount_point, N'') COLLATE Latin1_General_100_BIN2, f.Folder) AS Volume,
       m.logical_volume_name AS VolumeLabel,
       m.total_bytes / 1073741824E0 AS CapacityGB,
       m.available_bytes / 1073741824E0 AS FreeGB,
       f.DatabaseName, f.name AS LogicalName,
       CASE f.type WHEN 1 THEN N'Log' ELSE N'Data' END AS FileType,
       COALESCE(t.size, f.size) / 131072E0 AS SizeGB,
       CASE WHEN f.type = 1 THEN f.log_reuse_wait_desc END AS LogReuseWait,
       f.physical_name AS PhysicalName, f.database_id AS DatabaseId, f.file_id AS FileId,
       f.file_guid AS FileGuid,
       io.num_of_reads AS Reads, io.io_stall_read_ms AS ReadStallMs,
       io.num_of_writes AS Writes, io.io_stall_write_ms AS WriteStallMs,
       os.sqlserver_start_time AS ServerStart
FROM Files AS f
JOIN Mounts AS m ON m.Folder = f.Folder
-- master_files contains only the startup sizes for tempdb.
LEFT JOIN tempdb.sys.database_files AS t ON f.database_id = 2 AND t.file_id = f.file_id
LEFT JOIN sys.dm_io_virtual_file_stats(NULL, NULL) AS io
    ON io.database_id = f.database_id AND io.file_id = f.file_id
CROSS JOIN sys.dm_os_sys_info AS os
ORDER BY SizeGB DESC, f.DatabaseName, f.file_id;";

        internal const string TempDb = @"
SELECT SUM(CONVERT(bigint, f.size)) / 131072E0 AS TotalGB,
       SUM(u.unallocated_extent_page_count) / 131072E0 AS FreeGB,
       SUM(u.user_object_reserved_page_count) / 131072E0 AS UserGB,
       SUM(u.internal_object_reserved_page_count) / 131072E0 AS InternalGB,
       SUM(u.version_store_reserved_page_count) / 131072E0 AS VersionStoreGB,
       COUNT(*) AS FileCount
FROM tempdb.sys.dm_db_file_space_usage AS u
JOIN tempdb.sys.database_files AS f ON f.file_id = u.file_id
WHERE f.type = 0;";

        // Only the primary has state for remote replicas. Preserve local replicas with no
        // joined databases and report missing state as NULL rather than inferring health.
        internal const string Availability = @"
IF ISNULL(CONVERT(int, SERVERPROPERTY(N'IsHadrEnabled')), 0) = 0
BEGIN
    SELECT CAST(NULL AS nvarchar(128)) AS GroupName, CAST(NULL AS nvarchar(256)) AS Replica,
           CAST(NULL AS bit) AS IsLocal, CAST(NULL AS nvarchar(60)) AS [Role],
           CAST(NULL AS nvarchar(60)) AS [Connection], CAST(NULL AS nvarchar(60)) AS Health,
           CAST(NULL AS nvarchar(60)) AS CommitMode, CAST(NULL AS nvarchar(60)) AS FailoverMode,
           CAST(NULL AS nvarchar(128)) AS DatabaseName, CAST(NULL AS nvarchar(60)) AS SyncState,
           CAST(NULL AS nvarchar(60)) AS DatabaseHealth, CAST(NULL AS bit) AS Suspended,
           CAST(NULL AS nvarchar(60)) AS SuspendReason, CAST(NULL AS bigint) AS SendKB,
           CAST(NULL AS bigint) AS RedoKB, CAST(NULL AS bigint) AS LagSeconds
    WHERE 1 = 0;
    RETURN;
END;

-- Bind the optional column only on builds that expose it. Suspended movement reports
-- zero lag in the DMV, which would be misleading when presented as current telemetry.
DECLARE @lag nvarchar(80) = N'CAST(NULL AS bigint)';
IF EXISTS (SELECT 1 FROM sys.all_columns
           WHERE object_id = OBJECT_ID(N'sys.dm_hadr_database_replica_states')
             AND name = N'secondary_lag_seconds')
    SET @lag = N'ds.secondary_lag_seconds';

DECLARE @sql nvarchar(max) = N'
SELECT ag.name AS GroupName, ar.replica_server_name AS Replica, rs.is_local AS IsLocal,
       rs.role_desc AS [Role], rs.connected_state_desc AS [Connection],
       rs.synchronization_health_desc AS Health,
       ar.availability_mode_desc AS CommitMode, ar.failover_mode_desc AS FailoverMode,
       db.database_name AS DatabaseName, ds.synchronization_state_desc AS SyncState,
       ds.synchronization_health_desc AS DatabaseHealth,
       ds.is_suspended AS Suspended, ds.suspend_reason_desc AS SuspendReason,
       ds.log_send_queue_size AS SendKB, ds.redo_queue_size AS RedoKB,
       CASE WHEN rs.is_local = 0 AND rs.connected_state = 1 AND ds.is_suspended = 0
            THEN ' + @lag + N' END AS LagSeconds
FROM sys.dm_hadr_availability_replica_states AS rs
JOIN sys.availability_groups AS ag ON ag.group_id = rs.group_id
JOIN sys.availability_replicas AS ar ON ar.group_id = rs.group_id AND ar.replica_id = rs.replica_id
LEFT JOIN sys.availability_databases_cluster AS db ON db.group_id = rs.group_id
LEFT JOIN sys.dm_hadr_database_replica_states AS ds
    ON ds.group_id = rs.group_id AND ds.replica_id = rs.replica_id
       AND ds.group_database_id = db.group_database_id
ORDER BY ag.name, rs.is_local DESC, ar.replica_server_name, db.database_name;';
EXEC sys.sp_executesql @sql;";

        internal static DataTable Summarize(DataTable current, DataTable previous)
        {
            var summary = new DataTable();
            summary.Columns.Add("Volume", typeof(string));
            summary.Columns.Add("VolumeLabel", typeof(string));
            foreach (string column in new[] { "CapacityGB", "UsedGB", "FreeGB", "UsedPct", "FreePct", "ReadMs", "WriteMs" })
                summary.Columns.Add(column, typeof(double));
            summary.Columns.Add("FileCount", typeof(int));
            if (current == null || current.Rows.Count == 0)
                return summary;

            var baselines = previous?.Rows.Cast<DataRow>().ToLookup(row => (string)row["Volume"]);
            foreach (var files in current.Rows.Cast<DataRow>().GroupBy(row => (string)row["Volume"]))
            {
                var row = summary.NewRow();
                row["Volume"] = files.Key;
                row["FileCount"] = files.Count();
                // Capacity is a volume observation repeated for each file. Never sum these fields.
                DataRow sample = files.First();
                row["VolumeLabel"] = sample["VolumeLabel"];
                if (!sample.IsNull("CapacityGB") && Convert.ToDouble(sample["CapacityGB"]) > 0)
                {
                    double capacity = Convert.ToDouble(sample["CapacityGB"]);
                    row["CapacityGB"] = capacity;
                    double free = sample.IsNull("FreeGB") ? double.NaN : Convert.ToDouble(sample["FreeGB"]);
                    if (free >= 0 && free <= capacity)
                    {
                        row["FreeGB"] = free;
                        row["UsedGB"] = capacity - free;
                        row["FreePct"] = 100 * free / capacity;
                        row["UsedPct"] = 100 * (capacity - free) / capacity;
                    }
                }
                if (baselines != null)
                    AddLatency(row, files, baselines[files.Key]);
                summary.Rows.Add(row);
            }

            return summary;
        }

        // Per-volume latency is the ratio of summed deltas, not the average of the file averages.
        // Invalidate the affected mount for an interval if the file set or any counter reset.
        private static void AddLatency(DataRow row, IEnumerable<DataRow> files,
            IEnumerable<DataRow> previous)
        {
            var baseline = previous.ToDictionary(file => ((int)file["DatabaseId"], (int)file["FileId"]));
            if (baseline.Count != (int)row["FileCount"])
                return;

            decimal reads = 0, writes = 0, readMs = 0, writeMs = 0;
            foreach (DataRow file in files)
            {
                if (!baseline.TryGetValue(((int)file["DatabaseId"], (int)file["FileId"]), out DataRow old)
                    || file.IsNull("ServerStart") || !Equals(file["ServerStart"], old["ServerStart"])
                    || !Equals(file["FileGuid"], old["FileGuid"]) || !Equals(file["PhysicalName"], old["PhysicalName"])
                    || !Accumulate(file, old, "Reads", ref reads) || !Accumulate(file, old, "ReadStallMs", ref readMs)
                    || !Accumulate(file, old, "Writes", ref writes) || !Accumulate(file, old, "WriteStallMs", ref writeMs))
                    return;
            }
            if (reads > 0) row["ReadMs"] = (double)(readMs / reads);
            if (writes > 0) row["WriteMs"] = (double)(writeMs / writes);
        }

        private static bool Accumulate(DataRow file, DataRow old, string column, ref decimal total)
        {
            if (file.IsNull(column) || old.IsNull(column))
                return false;

            decimal delta = Convert.ToDecimal(file[column]) - Convert.ToDecimal(old[column]);
            if (delta < 0)
                return false;

            total += delta;
            return true;
        }
    }
}
