namespace AxialSqlTools
{
    internal static class HealthActivity
    {
        // Snapshot the edges once. A session can have multiple active requests under
        // MARS. Count each request, but choose one deterministic edge per session.
        // Neither the polling query nor its result contains SQL text or handles.
        internal const string Requests = @"
DECLARE @work TABLE
(
    SessionId int PRIMARY KEY, LoginTime datetime, IsUser bit,
    RequestId int, RequestStartTime datetime, BlockerId int,
    DatabaseId int, Status nvarchar(30), WaitType nvarchar(60),
    WaitMs bigint, CpuMs bigint, LogicalReads bigint, ElapsedMs bigint,
    ActiveCount int, BlockedCount int,
    UNIQUE (BlockerId, SessionId) -- seek a blocker's children when walking the tree
);

;WITH RankedRequests AS
(
    SELECT r.session_id, r.request_id, r.start_time, r.blocking_session_id,
           r.database_id, r.status, r.wait_type, r.wait_time, r.cpu_time,
           r.logical_reads, r.total_elapsed_time,
           COUNT(*) OVER (PARTITION BY r.session_id) AS ActiveCount,
           SUM(CASE WHEN r.blocking_session_id > 0 THEN 1 ELSE 0 END)
               OVER (PARTITION BY r.session_id) AS BlockedCount,
           ROW_NUMBER() OVER (PARTITION BY r.session_id ORDER BY
               CASE WHEN r.blocking_session_id > 0 THEN 0 ELSE 1 END,
               CASE WHEN r.blocking_session_id > 0 THEN r.wait_time END DESC,
               r.cpu_time DESC, r.request_id) AS Priority
    FROM sys.dm_exec_requests AS r
    WHERE r.session_id <> @@SPID
)
INSERT @work
SELECT r.session_id, s.login_time, s.is_user_process, r.request_id, r.start_time,
       CASE WHEN r.blocking_session_id > 0 THEN r.blocking_session_id ELSE 0 END,
       r.database_id, r.status, r.wait_type, r.wait_time, r.cpu_time,
       r.logical_reads, r.total_elapsed_time, r.ActiveCount, r.BlockedCount
FROM RankedRequests AS r
JOIN sys.dm_exec_sessions AS s ON s.session_id = r.session_id
WHERE r.Priority = 1;

-- A session holding an open transaction can block others without an active request.
INSERT @work
SELECT s.session_id, s.login_time, s.is_user_process, -1, s.last_request_start_time,
       0, s.database_id, s.status, NULL, 0, 0, 0, 0, 0, 0
FROM sys.dm_exec_sessions AS s
WHERE s.session_id <> @@SPID
  AND EXISTS (SELECT 1 FROM @work AS b WHERE b.BlockerId = s.session_id)
  AND NOT EXISTS (SELECT 1 FROM @work AS r WHERE r.SessionId = s.session_id);

-- Traverse down from verified roots. With one parent per session, a cycle cannot
-- be reached from a root. Keep cyclic or vanished-parent rows as unresolved.
;WITH Chains AS
(
    SELECT r.SessionId, r.SessionId AS HeadBlockerId, 0 AS ChainDepth
    FROM @work AS r
    WHERE r.BlockerId = 0 AND EXISTS (SELECT 1 FROM @work AS b WHERE b.BlockerId = r.SessionId)
    UNION ALL
    SELECT b.SessionId, c.HeadBlockerId, c.ChainDepth + 1
    FROM Chains AS c
    JOIN @work AS b ON b.BlockerId = c.SessionId
),
Candidates AS
(
    SELECT r.*, c.HeadBlockerId, c.ChainDepth,
           CASE WHEN r.BlockerId > 0 OR c.SessionId IS NOT NULL THEN 1 ELSE 0 END AS InChain
    FROM @work AS r
    LEFT JOIN Chains AS c ON c.SessionId = r.SessionId
    WHERE r.IsUser = 1 OR r.BlockerId > 0 OR c.SessionId IS NOT NULL
),
Ranked AS
(
    SELECT q.*,
           ROW_NUMBER() OVER (PARTITION BY q.InChain ORDER BY
               ISNULL(q.ChainDepth, 2147483647),
               CASE WHEN q.BlockerId > 0 THEN q.WaitMs END DESC,
               q.CpuMs DESC, q.SessionId) AS Position,
           SUM(CASE WHEN q.IsUser = 1 THEN q.ActiveCount ELSE 0 END) OVER () AS TotalActive,
           SUM(CASE WHEN q.IsUser = 1 THEN q.BlockedCount ELSE 0 END) OVER () AS TotalBlocked
    FROM Candidates AS q
),
Transactions AS
(
    SELECT st.session_id, MIN(t.transaction_begin_time) AS OldestStart
    FROM sys.dm_tran_session_transactions AS st
    JOIN sys.dm_tran_active_transactions AS t ON t.transaction_id = st.transaction_id
    WHERE st.is_user_transaction = 1
    GROUP BY st.session_id
)
SELECT q.SessionId, q.BlockerId, q.LoginTime, q.RequestId, q.RequestStartTime,
       CONVERT(bit, CASE WHEN q.RequestId >= 0 THEN 1 ELSE 0 END) AS HasRequest,
       ISNULL(DB_NAME(q.DatabaseId), N'') AS DatabaseName,
       ISNULL(s.host_name, N'') AS HostName, ISNULL(s.program_name, N'') AS ApplicationName,
       ISNULL(s.login_name, N'') AS LoginName, q.Status, ISNULL(q.WaitType, N'') AS WaitType,
       q.WaitMs, q.CpuMs, q.LogicalReads, q.ElapsedMs, s.open_transaction_count AS OpenTransactions,
       CONVERT(bigint, DATEDIFF(second, t.OldestStart, GETDATE())) AS TransactionSeconds,
       CONVERT(bit, CASE WHEN q.ChainDepth = 0 THEN 1 ELSE 0 END) AS IsHeadBlocker,
       ISNULL(q.HeadBlockerId, 0) AS HeadBlockerId, ISNULL(q.ChainDepth, -1) AS ChainDepth,
       q.TotalActive AS ActiveCount, q.TotalBlocked AS BlockedCount
FROM Ranked AS q
JOIN sys.dm_exec_sessions AS s ON s.session_id = q.SessionId AND s.login_time = q.LoginTime
LEFT JOIN Transactions AS t ON t.session_id = q.SessionId
WHERE q.Position <= CASE WHEN q.InChain = 1 THEN 500 ELSE 50 END
ORDER BY q.InChain DESC, q.Position
OPTION (MAXRECURSION 0);";

        // Require the same session AND request incarnation. A pooled connection can
        // reuse a request ID. A sleeping session must still be idle on the same batch.
        // Statement offsets are byte offsets, even for supplementary characters.
        internal const string SessionSql = @"
SELECT LEFT(COALESCE(
    CASE WHEN r.statement_start_offset >= 0 AND txt.text IS NOT NULL THEN
        CONVERT(nvarchar(max), SUBSTRING(CONVERT(varbinary(max), txt.text),
            r.statement_start_offset + 1,
            CASE WHEN r.statement_end_offset >= r.statement_start_offset
                 THEN r.statement_end_offset - r.statement_start_offset + 2
                 ELSE DATALENGTH(txt.text) END)) END,
    ib.event_info), 16384) AS SqlText
FROM sys.dm_exec_sessions AS s
LEFT JOIN sys.dm_exec_requests AS r ON r.session_id = s.session_id
OUTER APPLY sys.dm_exec_sql_text(r.sql_handle) AS txt
OUTER APPLY sys.dm_exec_input_buffer(s.session_id, r.request_id) AS ib
WHERE s.session_id = @sessionId AND s.login_time = @loginTime
  AND ((r.request_id = @requestId AND r.start_time = @requestStartTime)
       OR (@requestId = -1 AND r.request_id IS NULL AND s.last_request_start_time = @requestStartTime));";

        // Opened for manual review only. Every intermediate blocker is also a
        // waiter, so selecting both ends of every positive edge includes the chain.
        internal const string BlockingSql = @"
-- Live blocking requests and their blockers, including idle sessions.
-- LastInput is the last submitted batch. It may not have acquired the locks.
SELECT s.session_id, s.login_time, r.request_id,
       r.blocking_session_id, COALESCE(r.status, s.status) AS status,
       DB_NAME(COALESCE(r.database_id, s.database_id)) AS database_name,
       s.host_name, s.program_name, s.login_name, s.open_transaction_count,
       r.wait_type, r.wait_time AS wait_ms, r.wait_resource,
       ib.event_info AS LastInput
FROM sys.dm_exec_sessions AS s
LEFT JOIN sys.dm_exec_requests AS r ON r.session_id = s.session_id
OUTER APPLY sys.dm_exec_input_buffer(s.session_id, r.request_id) AS ib
WHERE s.session_id <> @@SPID
  AND (r.blocking_session_id > 0 OR EXISTS
       (SELECT 1 FROM sys.dm_exec_requests AS b WHERE b.blocking_session_id = s.session_id))
ORDER BY ISNULL(r.blocking_session_id, 0), r.wait_time DESC, s.session_id;";
    }
}
