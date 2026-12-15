using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;

namespace AxialSqlTools
{
    // One sampler per document. No simultaneous polls, shared SQL sessions or persisted history.
    internal sealed class MetricsService
    {
        private readonly string connectionString;
        private HealthSnapshot previous;
        private Dictionary<string, long> waitTotals;
        private DateTime lastWaitRead;

        internal MetricsService(string connectionString)
        {
            var options = new SqlConnectionStringBuilder(connectionString)
            {
                InitialCatalog = "master",
                ApplicationName = "Axial SQL Tools - Server Health",
                ConnectTimeout = 8,
                ConnectRetryCount = 0
            };
            this.connectionString = options.ConnectionString;
        }

        internal async Task<HealthSnapshot> SampleAsync(bool activity, CancellationToken token)
        {
            var timer = Stopwatch.StartNew();
            using (var sql = new SqlConnection(connectionString))
            {
                await sql.OpenAsync(token).ConfigureAwait(false);
                var s = new HealthSnapshot { Core = await ReadAsync(sql, HealthQueries.Core, token).ConfigureAwait(false) };
                if (s.Server == null) throw new InvalidOperationException("The server returned no instance information.");
                HealthSnapshot old = s.SameInstance(previous) && s.At > previous.At ? previous : null;

                async Task<HealthReading> ReadOptionalAsync(string text, HealthReading cached = null, int period = 0)
                {
                    if (cached != null && !cached.Due(s.At, period)) return cached;
                    try
                    {
                        return await ReadAsync(sql, text, token).ConfigureAwait(false);
                    }
                    catch (SqlException error) when (sql.State == ConnectionState.Open && !token.IsCancellationRequested)
                    {
                        return new HealthReading(DateTime.UtcNow, null, ErrorMessage(error));
                    }
                }

                s.Counters = await ReadOptionalAsync(HealthQueries.Counters).ConfigureAwait(false);
                HealthHistory.ComputeRates(s, old);
                var waits = await ReadOptionalAsync(HealthQueries.Waits).ConfigureAwait(false);
                var totals = waits.Rows?.Rows.Cast<DataRow>()
                    .ToDictionary(r => r.Str("WaitType"), r => r.Number("WaitMs").Value, StringComparer.Ordinal);
                s.WaitError = waits.Error;
                double seconds = (waits.At - lastWaitRead).TotalSeconds;
                if (s.IntervalSeconds > 0 && seconds > 0 && seconds <= 15)
                {
                    s.IntervalSeconds = seconds;
                    s.WaitSeconds = HealthHistory.Delta(totals, waitTotals);
                }
                s.Cpu = await ReadOptionalAsync(HealthQueries.Cpu, old?.Cpu, 15).ConfigureAwait(false);
                if (activity || s.Blocked > 0)
                    s.Requests = await ReadOptionalAsync(HealthActivity.Requests, old?.Requests).ConfigureAwait(false);

                s.Availability = await ReadOptionalAsync(HealthStorage.Availability, old?.Availability, 15).ConfigureAwait(false);
                s.Files = await ReadOptionalAsync(HealthStorage.Volumes, old?.Files, 30).ConfigureAwait(false);
                if (s.Files == old?.Files) s.Storage = old.Storage;
                else if (s.Files.Rows == null) s.Storage = s.Files;
                else
                    s.Storage = new HealthReading(s.Files.At, HealthStorage.Summarize(s.Files.Rows, old?.Files?.Rows));

                s.TempDb = await ReadOptionalAsync(HealthStorage.TempDb, old?.TempDb, 30).ConfigureAwait(false);
                s.Databases = await ReadOptionalAsync(HealthQueries.Databases, old?.Databases, 60).ConfigureAwait(false);
                s.Jobs = await ReadOptionalAsync(HealthOperations.Jobs, old?.Jobs, 60).ConfigureAwait(false);
                s.Backups = await ReadOptionalAsync(HealthOperations.Backups, old?.Backups, 300).ConfigureAwait(false);
                token.ThrowIfCancellationRequested();
                s.CollectionMs = timer.ElapsedMilliseconds;
                lastWaitRead = waits.At;
                waitTotals = totals;
                return previous = s;
            }
        }

        internal async Task<string> ReadStatementAsync(HealthSnapshot sample, DataRow request, CancellationToken token)
        {
            using (var sql = new SqlConnection(connectionString))
            {
                await sql.OpenAsync(token).ConfigureAwait(false);
                // A listener may now point to a new primary. Check the actual SQL process, then
                // match the original session, login, request and request start on this connection.
                var current = new HealthSnapshot { Core = await ReadAsync(sql, HealthQueries.Core, token).ConfigureAwait(false) };
                if (!current.SameInstance(sample)) return "The SQL Server instance has changed.";
                var data = await ReadAsync(sql, HealthActivity.SessionSql, token, parameters =>
                {
                    parameters.Add("@sessionId", SqlDbType.Int).Value = request["SessionId"];
                    parameters.Add("@loginTime", SqlDbType.DateTime).Value = request["LoginTime"];
                    parameters.Add("@requestId", SqlDbType.Int).Value = request["RequestId"];
                    parameters.Add("@requestStartTime", SqlDbType.DateTime).Value = request["RequestStartTime"];
                }).ConfigureAwait(false);
                return data.First.Str("SqlText", "The session or request has changed, or SQL text is unavailable.");
            }
        }

        private static async Task<HealthReading> ReadAsync(SqlConnection sql, string query,
            CancellationToken token, Action<SqlParameterCollection> bind = null)
        {
            using (var command = sql.CreateCommand())
            {
                command.CommandTimeout = 5;
                command.CommandText = query;
                bind?.Invoke(command.Parameters);
                using (var reader = await command.ExecuteReaderAsync(CommandBehavior.SingleResult, token).ConfigureAwait(false))
                {
                    var table = new DataTable { Locale = CultureInfo.InvariantCulture };
                    for (int i = 0; i < reader.FieldCount; i++)
                        table.Columns.Add(reader.GetName(i), reader.GetFieldType(i));
                    var values = new object[reader.FieldCount];
                    while (await reader.ReadAsync(token).ConfigureAwait(false))
                    {
                        reader.GetValues(values);
                        table.Rows.Add(values);
                    }
                    return new HealthReading(DateTime.UtcNow, table);
                }
            }
        }

        internal static string ErrorMessage(Exception ex)
        {
            string message = ex.Message.Split('\r', '\n').FirstOrDefault() ?? ex.GetType().Name;
            if (message.Length > 250) message = message.Substring(0, 247) + "...";
            return ex is SqlException sql ? $"SQL {sql.Number}: {message}" : message;
        }
    }
}
