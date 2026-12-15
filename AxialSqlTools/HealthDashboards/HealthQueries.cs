namespace AxialSqlTools
{
    // Independent read-only queries let the dashboard keep core metrics when an optional source is unavailable.
    internal static class HealthQueries
    {
        internal const string WhoIsActive = @"
-- Requires sp_WhoIsActive installed in master.
EXEC master.dbo.sp_WhoIsActive @show_sleeping_spids = 1, @find_block_leaders = 1;";

        internal const string LogUsage = @"
WITH Counters AS (
    SELECT instance_name COLLATE DATABASE_DEFAULT AS DatabaseName,
           MAX(CASE WHEN counter_name = N'Log File(s) Size (KB)' THEN cntr_value END) AS LogKB,
           MAX(CASE WHEN counter_name = N'Log File(s) Used Size (KB)' THEN cntr_value END) AS UsedKB
    FROM sys.dm_os_performance_counters
    WHERE RTRIM(object_name) LIKE N'%:Databases'
      AND counter_name IN (N'Log File(s) Size (KB)', N'Log File(s) Used Size (KB)')
      AND instance_name <> N'_Total'
    GROUP BY instance_name COLLATE DATABASE_DEFAULT
)
SELECT d.name, d.state_desc, d.recovery_model_desc, d.log_reuse_wait_desc,
       c.LogKB, c.UsedKB, CONVERT(decimal(10,2), 100.0 * c.UsedKB / NULLIF(c.LogKB, 0)) AS UsedPercent
FROM sys.databases AS d
LEFT JOIN Counters AS c ON c.DatabaseName = d.name AND d.state = 0
WHERE d.source_database_id IS NULL
ORDER BY UsedPercent DESC;";

        internal const string Core = @"
SELECT COALESCE(CONVERT(nvarchar(256), SERVERPROPERTY(N'ServerName')), @@SERVERNAME) AS ServerName,
       @@SERVICENAME AS ServiceName,
       os.sqlserver_start_time_ms_ticks AS StartTicks,
       up.ElapsedMs / 1000 AS UptimeSeconds,
       CONVERT(nvarchar(128), SERVERPROPERTY(N'ProductVersion')) AS ProductVersion,
       CONVERT(nvarchar(128), SERVERPROPERTY(N'Edition')) AS Edition,
       os.cpu_count AS CpuCount,
       mem.total_physical_memory_kb AS HostMemoryKB,
       mem.available_physical_memory_kb AS AvailableMemoryKB,
       c.ConnectionCount, c.EncryptedConnections,
       r.ActiveRequests, r.BlockedRequests, r.LongestWaitSeconds,
       d.OnlineDatabases, d.TotalDatabases
FROM sys.dm_os_sys_info AS os
CROSS APPLY (VALUES (os.ms_ticks - os.sqlserver_start_time_ms_ticks)) AS up(ElapsedMs)
CROSS JOIN sys.dm_os_sys_memory AS mem
CROSS JOIN (
    SELECT COUNT(*) AS ConnectionCount,
           COUNT(CASE WHEN encrypt_option = N'TRUE' THEN 1 END) AS EncryptedConnections
    FROM sys.dm_exec_connections
    WHERE parent_connection_id IS NULL -- MARS sessions share a physical connection.
) AS c
CROSS JOIN (
    SELECT COUNT(*) AS ActiveRequests,
           COUNT(CASE WHEN req.blocking_session_id > 0 THEN 1 END) AS BlockedRequests,
           ISNULL(MAX(CASE WHEN req.blocking_session_id > 0 THEN req.wait_time END), 0) / 1000 AS LongestWaitSeconds
    FROM sys.dm_exec_requests AS req
    JOIN sys.dm_exec_sessions AS s ON s.session_id = req.session_id
    WHERE s.is_user_process = 1 AND req.session_id <> @@SPID
) AS r
CROSS JOIN (
    SELECT COUNT(CASE WHEN state = 0 THEN 1 END) AS OnlineDatabases,
           COUNT(*) AS TotalDatabases
    FROM sys.databases
    WHERE database_id > 4 AND source_database_id IS NULL
) AS d;";

        // Convert just the newest scheduler health record. A missing or unrecognized sample is not zero CPU.
        internal const string Cpu = @"
WITH Latest AS (
    SELECT TOP (1) [timestamp], [record]
    FROM sys.dm_os_ring_buffers
    WHERE ring_buffer_type = N'RING_BUFFER_SCHEDULER_MONITOR'
      AND [record] LIKE N'%<SystemHealth>%'
    ORDER BY [timestamp] DESC
)
SELECT cpu.CpuPercent, (os.ms_ticks - rb.[timestamp]) / 1000 AS SampleAgeSeconds
FROM Latest AS rb
CROSS JOIN sys.dm_os_sys_info AS os
CROSS APPLY (VALUES (TRY_CONVERT(xml, rb.[record]))) AS x(HealthRecord)
CROSS APPLY (VALUES (TRY_CONVERT(int, x.HealthRecord.value(
    '(/Record/SchedulerMonitorEvent/SystemHealth/ProcessUtilization/text())[1]', 'nvarchar(32)')))) AS cpu(CpuPercent)
WHERE cpu.CpuPercent BETWEEN 0 AND 100 AND rb.[timestamp] <= os.ms_ticks;";

        // Read each instance-wide counter once. Preserve NULL gauges and missing rate baselines.
        internal const string Counters = @"
WITH Perf AS (
    SELECT counter_name, cntr_value
    FROM sys.dm_os_performance_counters
    WHERE (instance_name = N'' AND (
           (RTRIM(object_name) LIKE N'%:SQL Statistics' AND counter_name IN (N'Batch Requests/sec', N'SQL Compilations/sec'))
        OR (RTRIM(object_name) LIKE N'%:Buffer Manager' AND counter_name IN (N'Page reads/sec', N'Page writes/sec', N'Page life expectancy'))
        OR (RTRIM(object_name) LIKE N'%:Memory Manager' AND counter_name IN (N'Total Server Memory (KB)', N'Target Server Memory (KB)', N'Memory Grants Pending'))))
       OR (instance_name = N'_Total' AND (
           (RTRIM(object_name) LIKE N'%:Databases' AND counter_name IN (N'Log Flushes/sec', N'Transactions/sec'))
        OR (RTRIM(object_name) LIKE N'%:Locks' AND counter_name = N'Lock Waits/sec')))
)
SELECT MAX(CASE WHEN counter_name = N'Batch Requests/sec' THEN cntr_value END) AS BatchRequests,
       MAX(CASE WHEN counter_name = N'SQL Compilations/sec' THEN cntr_value END) AS Compilations,
       MAX(CASE WHEN counter_name = N'Page reads/sec' THEN cntr_value END) AS PageReads,
       MAX(CASE WHEN counter_name = N'Page writes/sec' THEN cntr_value END) AS PageWrites,
       MAX(CASE WHEN counter_name = N'Log Flushes/sec' THEN cntr_value END) AS LogFlushes,
       MAX(CASE WHEN counter_name = N'Transactions/sec' THEN cntr_value END) AS Transactions,
       MAX(CASE WHEN counter_name = N'Lock Waits/sec' THEN cntr_value END) AS LockWaits,
       MAX(CASE WHEN counter_name = N'Total Server Memory (KB)' THEN cntr_value END) AS TotalServerMemoryKB,
       MAX(CASE WHEN counter_name = N'Target Server Memory (KB)' THEN cntr_value END) AS TargetServerMemoryKB,
       MAX(CASE WHEN counter_name = N'Memory Grants Pending' THEN cntr_value END) AS GrantsPending,
       MAX(CASE WHEN counter_name = N'Page life expectancy' THEN cntr_value END) AS PLE
FROM Perf;";

        // Filter idle waits, then return all cumulative totals so ranking happens after interval deltas.
        internal const string Waits = @"
SELECT wait_type AS WaitType, wait_time_ms AS WaitMs
FROM sys.dm_os_wait_stats
WHERE waiting_tasks_count > 0 AND wait_time_ms > 0
  AND wait_type NOT IN (
    N'BROKER_EVENTHANDLER', N'BROKER_RECEIVE_WAITFOR', N'BROKER_TASK_STOP', N'BROKER_TO_FLUSH',
    N'BROKER_TRANSMITTER', N'CHECKPOINT_QUEUE', N'CHKPT', N'CLR_AUTO_EVENT', N'CLR_MANUAL_EVENT',
    N'CLR_SEMAPHORE', N'CXCONSUMER', N'DBMIRROR_DBM_EVENT', N'DBMIRROR_EVENTS_QUEUE',
    N'DBMIRROR_WORKER_QUEUE', N'DBMIRRORING_CMD', N'DIRTY_PAGE_POLL', N'DISPATCHER_QUEUE_SEMAPHORE',
    N'EXECSYNC', N'FSAGENT', N'FT_IFTS_SCHEDULER_IDLE_WAIT', N'FT_IFTSHC_MUTEX', N'HADR_CLUSAPI_CALL',
    N'HADR_FILESTREAM_IOMGR_IOCOMPLETION', N'HADR_LOGCAPTURE_WAIT', N'HADR_NOTIFICATION_DEQUEUE',
    N'HADR_TIMER_TASK', N'HADR_WORK_QUEUE', N'KSOURCE_WAKEUP', N'LAZYWRITER_SLEEP', N'LOGMGR_QUEUE',
    N'MEMORY_ALLOCATION_EXT', N'ONDEMAND_TASK_QUEUE', N'PARALLEL_REDO_DRAIN_WORKER',
    N'PARALLEL_REDO_LOG_CACHE', N'PARALLEL_REDO_TRAN_LIST', N'PARALLEL_REDO_WORKER_SYNC',
    N'PARALLEL_REDO_WORKER_WAIT_WORK', N'PREEMPTIVE_COM_GETDATA', N'PREEMPTIVE_COM_QUERYINTERFACE',
    N'PREEMPTIVE_HADR_LEASE_MECHANISM', N'PREEMPTIVE_SP_SERVER_DIAGNOSTICS', N'PREEMPTIVE_OS_LIBRARYOPS',
    N'PREEMPTIVE_OS_COMOPS', N'PREEMPTIVE_OS_CRYPTOPS', N'PREEMPTIVE_OS_PIPEOPS',
    N'PREEMPTIVE_OS_AUTHENTICATIONOPS', N'PREEMPTIVE_OS_GENERICOPS', N'PREEMPTIVE_OS_VERIFYTRUST',
    N'PREEMPTIVE_OS_FILEOPS', N'PREEMPTIVE_OS_DEVICEOPS', N'PREEMPTIVE_OS_QUERYREGISTRY',
    N'PREEMPTIVE_OS_WRITEFILE', N'PREEMPTIVE_OS_WRITEFILEGATHER', N'PREEMPTIVE_XE_CALLBACKEXECUTE',
    N'PREEMPTIVE_XE_DISPATCHER', N'PREEMPTIVE_XE_GETTARGETSTATE', N'PREEMPTIVE_XE_SESSIONCOMMIT',
    N'PREEMPTIVE_XE_TARGETINIT', N'PREEMPTIVE_XE_TARGETFINALIZE', N'PWAIT_ALL_COMPONENTS_INITIALIZED',
    N'PWAIT_DIRECTLOGCONSUMER_GETNEXT', N'PWAIT_EXTENSIBILITY_CLEANUP_TASK',
    N'QDS_PERSIST_TASK_MAIN_LOOP_SLEEP', N'QDS_ASYNC_QUEUE',
    N'QDS_CLEANUP_STALE_QUERIES_TASK_MAIN_LOOP_SLEEP', N'REQUEST_FOR_DEADLOCK_SEARCH', N'RESOURCE_QUEUE',
    N'SERVER_IDLE_CHECK', N'SLEEP_BPOOL_FLUSH', N'SLEEP_DBSTARTUP', N'SLEEP_DCOMSTARTUP',
    N'SLEEP_MASTERDBREADY', N'SLEEP_MASTERMDREADY', N'SLEEP_MASTERUPGRADED', N'SLEEP_MSDBSTARTUP',
    N'SLEEP_SYSTEMTASK', N'SLEEP_TASK', N'SLEEP_TEMPDBSTARTUP', N'SNI_HTTP_ACCEPT', N'SOS_WORK_DISPATCHER',
    N'SP_SERVER_DIAGNOSTICS_SLEEP', N'SOS_WORKER_MIGRATION', N'VDI_CLIENT_OTHER', N'SQLTRACE_BUFFER_FLUSH',
    N'SQLTRACE_INCREMENTAL_FLUSH_SLEEP', N'SQLTRACE_WAIT_ENTRIES', N'STARTUP_DEPENDENCY_MANAGER',
    N'WAIT_FOR_RESULTS', N'WAITFOR', N'WAITFOR_TASKSHUTDOWN', N'WAIT_XTP_HOST_WAIT',
    N'WAIT_XTP_OFFLINE_CKPT_NEW_LOG', N'WAIT_XTP_CKPT_CLOSE', N'WAIT_XTP_RECOVERY',
    N'XE_BUFFERMGR_ALLPROCESSED_EVENT', N'XE_DISPATCHER_JOIN', N'XE_DISPATCHER_WAIT', N'XE_LIVE_TARGET_TVF',
    N'XE_TIMER_EVENT'
);";

        // master_files stores the initial size of tempdb. Use its live catalog for current allocation.
        internal const string Databases = @"
WITH Files AS (
    SELECT database_id, [type], size
    FROM sys.master_files
    WHERE database_id <> 2 AND [type] IN (0, 1)
    UNION ALL
    SELECT 2, [type], size
    FROM tempdb.sys.database_files
    WHERE [type] IN (0, 1)
), Allocation AS (
    SELECT database_id,
           SUM(CASE WHEN [type] = 0 THEN CONVERT(bigint, size) END) * 8 AS DataKB,
           SUM(CASE WHEN [type] = 1 THEN CONVERT(bigint, size) END) * 8 AS LogKB
    FROM Files
    GROUP BY database_id
), LogUsage AS (
    -- A single counter scan avoids probing each database separately.
    -- Match labels case-insensitively, while preserving server-specific database name comparisons.
    SELECT instance_name COLLATE DATABASE_DEFAULT AS DatabaseName,
           MAX(cntr_value) AS LogUsedKB
    FROM sys.dm_os_performance_counters
    WHERE counter_name COLLATE Latin1_General_100_CI_AS = N'Log File(s) Used Size (KB)'
      AND RTRIM(object_name) COLLATE Latin1_General_100_CI_AS LIKE N'%:Databases'
      AND instance_name COLLATE Latin1_General_100_CI_AS NOT IN (N'', N'_Total')
      AND cntr_value >= 0
    GROUP BY instance_name COLLATE DATABASE_DEFAULT
)
SELECT d.name AS DatabaseName, d.state_desc AS [State], a.DataKB, a.LogKB,
       d.recovery_model_desc AS RecoveryModel, u.LogUsedKB
FROM sys.databases AS d
LEFT JOIN Allocation AS a ON a.database_id = d.database_id
LEFT JOIN LogUsage AS u ON d.state = 0 AND u.DatabaseName = d.name
WHERE d.source_database_id IS NULL
ORDER BY ISNULL(a.DataKB, 0) + ISNULL(a.LogKB, 0) DESC, d.name;";
    }
}
