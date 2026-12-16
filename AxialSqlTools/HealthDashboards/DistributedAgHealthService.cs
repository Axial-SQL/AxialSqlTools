namespace AxialSqlTools
{
    using Microsoft.Data.SqlClient;
    using System;
    using System.Collections.Generic;
    using System.Data;
    using System.Globalization;
    using System.Threading;
    using System.Threading.Tasks;

    /// <summary>Reads only the selected connection. Endpoint URLs are metadata, not SQL connection addresses.</summary>
    public static class DistributedAgHealthService
    {
        private const int QueryTimeoutSeconds = 20;
        private const string PreflightSql = @"
SELECT CONVERT(nvarchar(256), SERVERPROPERTY('ServerName')) AS ServerName,
       CONVERT(nvarchar(128), SERVERPROPERTY('ProductVersion')) AS ServerVersion,
       CONVERT(int, SERVERPROPERTY('ProductMajorVersion')) AS MajorVersion,
       CONVERT(int, SERVERPROPERTY('IsHadrEnabled')) AS IsHadrEnabled,
       HAS_PERMS_BY_NAME(NULL, NULL, 'VIEW ANY DEFINITION') AS CanViewDefinition,
       HAS_PERMS_BY_NAME(NULL, NULL, 'VIEW SERVER STATE') AS CanViewState,
       HAS_PERMS_BY_NAME(NULL, NULL, 'VIEW SERVER PERFORMANCE STATE') AS CanViewPerformanceState;";

        // A distributed replica names an underlying AG, not a SQL Server instance. Include only
        // those locally visible regular AGs that are explicitly members of the selected DAG.
        // Group identity remains on every row so local AG health cannot be mistaken for DAG link health.
        private const string HealthSql = @"
DECLARE @GroupId uniqueidentifier =
    (SELECT group_id FROM sys.availability_groups WHERE name = @GroupName);
DECLARE @IsDistributed bit = (SELECT is_distributed FROM sys.availability_groups WHERE group_id = @GroupId);
DECLARE @Groups TABLE (group_id uniqueidentifier PRIMARY KEY, name sysname, is_distributed bit);
INSERT INTO @Groups
SELECT group_id, name, is_distributed FROM sys.availability_groups WHERE group_id = @GroupId;
INSERT INTO @Groups
SELECT DISTINCT ag.group_id, ag.name, ag.is_distributed
FROM sys.availability_groups AS ag
JOIN sys.availability_replicas AS dag_member
  ON dag_member.group_id = @GroupId AND dag_member.replica_server_name = ag.name
WHERE @IsDistributed = 1 AND ag.is_distributed = 0;
SELECT name, CONVERT(nvarchar(36), group_id) AS GroupId, is_distributed
FROM @Groups WHERE group_id = @GroupId;

SELECT g.name AS GroupName, CONVERT(nvarchar(36), g.group_id) AS GroupId, g.is_distributed,
       ar.replica_server_name AS MemberName, ar.endpoint_url, ar.availability_mode_desc,
       ars.replica_id AS StateReplicaId, ars.is_local,
       -- A secondary can identify its primary even when the replica DMV only returns
       -- the local row. Keep the missing state, connection and health unknown.
       CASE WHEN ars.replica_id IS NULL AND ags.primary_replica = ar.replica_server_name
            THEN 1 ELSE ars.role END AS role, ars.connected_state,
       ars.connected_state_desc, ars.operational_state, ars.operational_state_desc, ars.synchronization_health,
       ars.last_connect_error_number, ars.last_connect_error_description, ars.last_connect_error_timestamp
FROM sys.availability_replicas AS ar
JOIN @Groups AS g ON g.group_id = ar.group_id
LEFT JOIN sys.dm_hadr_availability_replica_states AS ars
  ON ars.group_id = ar.group_id AND ars.replica_id = ar.replica_id
LEFT JOIN sys.dm_hadr_availability_group_states AS ags ON ags.group_id = ar.group_id
ORDER BY g.is_distributed DESC, g.name, ar.replica_server_name;

;WITH DatabaseRows AS
(
    SELECT drs.group_id, drs.replica_id, drs.group_database_id
    FROM sys.dm_hadr_database_replica_states AS drs
    JOIN @Groups AS g ON g.group_id = drs.group_id
    UNION
    -- Preserve configured regular-AG databases missing their local DMV row (for example, not joined yet).
    -- Distributed AGs do not have a corresponding WSFC database roster.
    SELECT adc.group_id, local_replica.replica_id, adc.group_database_id
    FROM sys.availability_databases_cluster AS adc
    JOIN @Groups AS g ON g.group_id = adc.group_id AND g.is_distributed = 0
    JOIN sys.dm_hadr_availability_replica_states AS local_replica
      ON local_replica.group_id = adc.group_id AND local_replica.is_local = 1
    JOIN sys.availability_replicas AS local_config
      ON local_config.group_id = local_replica.group_id AND local_config.replica_id = local_replica.replica_id
    WHERE local_config.availability_mode <> 4 -- Configuration-only replicas do not host database copies.
)
SELECT g.name AS GroupName, CONVERT(nvarchar(36), g.group_id) AS GroupId, g.is_distributed,
       COALESCE(adc.database_name, dbs.name, CONVERT(nvarchar(36), roster.group_database_id)) AS DatabaseName,
       CONVERT(nvarchar(36), roster.group_database_id) AS GroupDatabaseId, drs.database_id,
       drs.replica_id AS StateReplicaId, ar.replica_server_name AS MemberName,
       COALESCE(drs.is_local, ars.is_local) AS is_local, ars.role,
       drs.synchronization_state, drs.synchronization_state_desc, drs.synchronization_health,
       drs.database_state, drs.database_state_desc, drs.is_suspended, drs.suspend_reason_desc,
       drs.log_send_queue_size, drs.log_send_rate, drs.redo_queue_size, drs.redo_rate,
       -- SQL Server can report zero while movement is suspended. Never display
       -- primary, resolving or unknown-role values as measured secondary lag.
       CASE WHEN ars.role = 2 AND drs.is_suspended = 0
            THEN drs.secondary_lag_seconds END AS LagSeconds,
       drs.last_hardened_time, drs.last_redone_time, drs.last_commit_time
FROM DatabaseRows AS roster
JOIN @Groups AS g ON g.group_id = roster.group_id
JOIN sys.availability_replicas AS ar
  ON ar.group_id = roster.group_id AND ar.replica_id = roster.replica_id
LEFT JOIN sys.dm_hadr_database_replica_states AS drs
  ON drs.group_id = roster.group_id AND drs.replica_id = roster.replica_id
 AND drs.group_database_id = roster.group_database_id
LEFT JOIN sys.dm_hadr_availability_replica_states AS ars
  ON ars.group_id = roster.group_id AND ars.replica_id = roster.replica_id
LEFT JOIN sys.availability_databases_cluster AS adc
  ON adc.group_id = roster.group_id AND adc.group_database_id = roster.group_database_id
LEFT JOIN sys.databases AS dbs ON dbs.database_id = drs.database_id
ORDER BY DatabaseName, g.is_distributed, g.name, MemberName;";

        public static async Task<IReadOnlyList<string>> ListGroupsAsync(string connectionString, CancellationToken token)
        {
            using (var connection = new SqlConnection(connectionString))
            {
                await connection.OpenAsync(token).ConfigureAwait(false);
                await ReadServerAsync(connection, token).ConfigureAwait(false);
                using (var command = CreateCommand(connection,
                    "SELECT name FROM sys.availability_groups ORDER BY name;"))
                using (var reader = await command.ExecuteReaderAsync(token).ConfigureAwait(false))
                {
                    var groups = new List<string>();
                    while (await reader.ReadAsync(token).ConfigureAwait(false)) groups.Add(reader.GetString(0));
                    return groups;
                }
            }
        }

        public static async Task<DistributedAgHealthSnapshot> LoadAsync(
            string connectionString, string groupName, CancellationToken token)
        {
            if (string.IsNullOrWhiteSpace(groupName))
                throw new ArgumentException("Select an availability group.", nameof(groupName));

            using (var connection = new SqlConnection(connectionString))
            {
                await connection.OpenAsync(token).ConfigureAwait(false);
                var snapshot = await ReadServerAsync(connection, token).ConfigureAwait(false);
                snapshot.GroupName = groupName;
                using (var command = CreateCommand(connection, HealthSql))
                {
                    command.Parameters.Add("@GroupName", SqlDbType.NVarChar, 128).Value = groupName;
                    using (var reader = await command.ExecuteReaderAsync(token).ConfigureAwait(false))
                    {
                        if (!await reader.ReadAsync(token).ConfigureAwait(false))
                            throw new InvalidOperationException("The selected availability group is not visible on this instance. " +
                                "Connect to an instance that hosts the group and refresh. " +
                                "The group may also have been removed or renamed.");
                        snapshot.GroupName = reader.GetString(0);
                        snapshot.GroupId = Text(reader, "GroupId");
                        snapshot.IsDistributed = Number<bool>(reader, "is_distributed") == true;
                        await reader.NextResultAsync(token).ConfigureAwait(false);
                        while (await reader.ReadAsync(token).ConfigureAwait(false))
                            snapshot.Members.Add(ReadMember(reader));
                        await reader.NextResultAsync(token).ConfigureAwait(false);
                        while (await reader.ReadAsync(token).ConfigureAwait(false))
                            snapshot.Databases.Add(ReadDatabase(reader));
                    }
                }
                snapshot.CollectedAt = DateTime.Now;
                DistributedAgHealthEvaluator.Evaluate(snapshot);
                return snapshot;
            }
        }

        private static async Task<DistributedAgHealthSnapshot> ReadServerAsync(SqlConnection connection, CancellationToken token)
        {
            using (var command = CreateCommand(connection, PreflightSql))
            using (var reader = await command.ExecuteReaderAsync(token).ConfigureAwait(false))
            {
                await reader.ReadAsync(token).ConfigureAwait(false);
                int majorVersion = Number<int>(reader, "MajorVersion") ?? 0;
                if (majorVersion < 13)
                    throw new InvalidOperationException("This availability group dashboard requires SQL Server 2016 or later.");
                if (Number<int>(reader, "IsHadrEnabled") != 1)
                    throw new InvalidOperationException("Always On availability groups are not enabled on this instance.");

                string statePermission = majorVersion >= 16 ? "VIEW SERVER PERFORMANCE STATE" : "VIEW SERVER STATE";
                string stateColumn = majorVersion >= 16 ? "CanViewPerformanceState" : "CanViewState";
                if (Number<int>(reader, stateColumn) != 1 || Number<int>(reader, "CanViewDefinition") != 1)
                    throw new InvalidOperationException("This dashboard requires " + statePermission +
                        " and VIEW ANY DEFINITION on the connected SQL Server instance. Ask a server administrator to grant the missing permissions.");

                return new DistributedAgHealthSnapshot
                {
                    ServerName = Text(reader, "ServerName"),
                    ServerVersion = Text(reader, "ServerVersion")
                };
            }
        }

        private static DistributedAgMemberHealth ReadMember(SqlDataReader reader)
        {
            int? role = Number<int>(reader, "role");
            int? health = Number<int>(reader, "synchronization_health");
            int? errorNumber = Number<int>(reader, "last_connect_error_number");
            DateTime? errorTime = Number<DateTime>(reader, "last_connect_error_timestamp");
            string error = errorNumber.HasValue && errorNumber.Value != 0
                ? "Last reported error " + errorNumber.Value.ToString(CultureInfo.CurrentCulture) +
                  (errorTime.HasValue ? " at " + errorTime.Value.ToString("g", CultureInfo.CurrentCulture) + " (server time)" : "") +
                  ": " + Text(reader, "last_connect_error_description")
                : "None reported";

            return new DistributedAgMemberHealth
            {
                Name = Text(reader, "MemberName"),
                GroupName = Text(reader, "GroupName"),
                GroupId = Text(reader, "GroupId"),
                IsDistributedGroup = Number<bool>(reader, "is_distributed") == true,
                Role = DistributedAgHealthEvaluator.RoleText(Number<bool>(reader, "is_distributed") == true, role),
                AvailabilityMode = Text(reader, "availability_mode_desc"),
                ConnectionState = Text(reader, "connected_state_desc"),
                SynchronizationHealth = HealthText(health),
                EndpointUrl = Text(reader, "endpoint_url"),
                LastError = error,
                IsLocal = Number<bool>(reader, "is_local"),
                HasState = !reader.IsDBNull(reader.GetOrdinal("StateReplicaId")),
                RoleCode = role,
                ConnectedStateCode = Number<int>(reader, "connected_state"),
                OperationalStateCode = Number<int>(reader, "operational_state"),
                OperationalState = Text(reader, "operational_state_desc"),
                SynchronizationHealthCode = health
            };
        }

        private static DistributedAgDatabaseHealth ReadDatabase(SqlDataReader reader)
        {
            int? health = Number<int>(reader, "synchronization_health");
            return new DistributedAgDatabaseHealth
            {
                DatabaseName = Text(reader, "DatabaseName"),
                MemberName = Text(reader, "MemberName"),
                GroupName = Text(reader, "GroupName"),
                GroupId = Text(reader, "GroupId"),
                IsDistributedGroup = Number<bool>(reader, "is_distributed") == true,
                IsLocal = Number<bool>(reader, "is_local"),
                RoleCode = Number<int>(reader, "role"),
                Role = DistributedAgHealthEvaluator.RoleText(Number<bool>(reader, "is_distributed") == true, Number<int>(reader, "role")),
                HasState = !reader.IsDBNull(reader.GetOrdinal("StateReplicaId")),
                DatabaseId = Number<int>(reader, "database_id"),
                GroupDatabaseId = Text(reader, "GroupDatabaseId"),
                SynchronizationState = Text(reader, "synchronization_state_desc"),
                SynchronizationHealth = HealthText(health),
                DatabaseState = Text(reader, "database_state_desc"),
                IsSuspended = Number<bool>(reader, "is_suspended"),
                SuspendReason = Text(reader, "suspend_reason_desc", ""),
                SendQueueKb = Number<long>(reader, "log_send_queue_size"),
                SendRateKb = Number<long>(reader, "log_send_rate"),
                RedoQueueKb = Number<long>(reader, "redo_queue_size"),
                RedoRateKb = Number<long>(reader, "redo_rate"),
                LagSeconds = Number<long>(reader, "LagSeconds"),
                LastHardenedTime = Number<DateTime>(reader, "last_hardened_time"),
                LastRedoneTime = Number<DateTime>(reader, "last_redone_time"),
                LastCommitTime = Number<DateTime>(reader, "last_commit_time"),
                SynchronizationStateCode = Number<int>(reader, "synchronization_state"),
                SynchronizationHealthCode = health,
                DatabaseStateCode = Number<int>(reader, "database_state")
            };
        }

        private static SqlCommand CreateCommand(SqlConnection connection, string sql)
        {
            return new SqlCommand(sql, connection) { CommandTimeout = QueryTimeoutSeconds };
        }

        private static string HealthText(int? health)
        {
            return health == 2 ? "Healthy" : health == 1 ? "Partially healthy" : health == 0 ? "Not healthy" : "Not visible";
        }

        private static string Text(SqlDataReader reader, string column, string fallback = "Not visible")
        {
            int ordinal = reader.GetOrdinal(column);
            return reader.IsDBNull(ordinal) ? fallback : reader.GetString(ordinal);
        }

        private static T? Number<T>(SqlDataReader reader, string column) where T : struct
        {
            int ordinal = reader.GetOrdinal(column);
            return reader.IsDBNull(ordinal) ? (T?)null : (T)Convert.ChangeType(reader.GetValue(ordinal), typeof(T), CultureInfo.InvariantCulture);
        }
    }
}
