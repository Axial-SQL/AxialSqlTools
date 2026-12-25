using Microsoft.Data.SqlClient;
using MySqlConnector;
using Npgsql;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace AxialSqlTools
{
    internal enum TransferProvider { SqlServer, PostgreSql, MySql }
    internal enum TransferMode { Append, Replace, SchemaOnly }

    internal sealed class TransferColumn
    {
        public string Source { get; set; }
        public string SourceType { get; set; }
        private string mappedName;
        public string Target
        {
            get => mappedName ?? Source;
            set => mappedName = value;
        }
        internal bool HasExplicitMapping => mappedName != null;
        public string CreateType { get; set; }
    }

    internal sealed class TransferPreview
    {
        internal List<TransferColumn> Columns;
        internal DataTable Sample;
    }

    // The destination is always in the selected database. Quote each identifier,
    // including source aliases, before incorporating it into any generated command.
    internal sealed class TransferTarget
    {
        internal TransferProvider Provider;
        internal string ConnectionString { get; set; }
        internal string Label { get; set; }
        internal string Schema;
        internal string Table;
        internal TransferMode Mode;
        internal bool CreateMissing { get; set; }
        internal SqlBulkCopyOptions Options { get; set; }

        internal string Qualified => Schema == null ? Quote(Table) : Quote(Schema) + "." + Quote(Table);
        internal string Display => Label + " / " + Qualified;

        internal string Quote(string name)
        {
            int max = Provider == TransferProvider.SqlServer ? 128 : Provider == TransferProvider.MySql ? 64 : 63;
            if (string.IsNullOrWhiteSpace(name) || name.Any(char.IsControl) ||
                (Provider == TransferProvider.PostgreSql ? Encoding.UTF8.GetByteCount(name) : name.Length) > max)
                throw new InvalidOperationException("Invalid or overly long table or column name. Use a short column alias or change the mapping.");
            if (Provider == TransferProvider.MySql) return "`" + name.Replace("`", "``") + "`";
            if (Provider == TransferProvider.PostgreSql) return "\"" + name.Replace("\"", "\"\"") + "\"";
            return "[" + name.Replace("]", "]]") + "]";
        }

        internal void SetTable(string input)
        {
            // Accept simple names or quoted parts. Do not silently drop a database prefix.
            var parts = new List<string>();
            int i = 0;
            string text = (input ?? "").Trim();
            while (true)
            {
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                if (i == text.Length) throw new InvalidOperationException("Enter a destination table name.");
                char open = text[i];
                if (open == '[' || open == '"' || open == '`')
                {
                    char close = open == '[' ? ']' : open;
                    var value = new StringBuilder();
                    i++;
                    while (true)
                    {
                        if (i == text.Length) throw new InvalidOperationException("Close the quoted table name.");
                        char c = text[i++];
                        if (c != close) value.Append(c);
                        else if (i < text.Length && text[i] == close) { value.Append(close); i++; }
                        else break;
                    }
                    parts.Add(value.ToString());
                }
                else
                {
                    int start = i;
                    while (i < text.Length && text[i] != '.') i++;
                    string value = text.Substring(start, i - start).Trim();
                    if (!Regex.IsMatch(value, @"^[\p{L}\p{M}\p{N}_$ ]+$"))
                        throw new InvalidOperationException("Use a simple table name or quote each part of the name.");
                    parts.Add(Provider == TransferProvider.PostgreSql ? value.ToLowerInvariant() : value);
                }
                while (i < text.Length && char.IsWhiteSpace(text[i])) i++;
                if (i == text.Length) break;
                if (text[i++] != '.' || parts.Count > 1 || Provider == TransferProvider.MySql)
                    throw new InvalidOperationException("Use a table in the selected database. MySQL accepts a table name only.");
            }
            Schema = parts.Count == 2 ? parts[0] : Provider == TransferProvider.MySql ? null :
                Provider == TransferProvider.PostgreSql ? "public" : "dbo";
            Table = parts.Last();
            Quote(Table);
            if (Schema != null) Quote(Schema);
        }
    }

    internal static class TransferEngine
    {
        internal static DbConnection Connect(TransferProvider provider, string connection)
        {
            if (provider == TransferProvider.PostgreSql) return new NpgsqlConnection(connection);
            if (provider == TransferProvider.MySql) return new MySqlConnection(connection);
            return new SqlConnection(connection);
        }

        internal static string ExternalConnection(TransferProvider provider, string server, string port,
            string database, string username, string password, bool bulkLoad = false)
        {
            if (string.IsNullOrWhiteSpace(server) || string.IsNullOrWhiteSpace(database) || string.IsNullOrWhiteSpace(username))
                throw new InvalidOperationException("Enter a server, database and user name.");
            if (!int.TryParse(port, out int number) || number < 1 || number > 65535)
                throw new InvalidOperationException("Port must be between 1 and 65535.");
            if (provider == TransferProvider.PostgreSql)
                return new NpgsqlConnectionStringBuilder { Host = server.Trim(), Port = number, Username = username.Trim(),
                    Database = database.Trim(), Password = password }.ConnectionString;
            return new MySqlConnectionStringBuilder { Server = server.Trim(), Port = (uint)number, UserID = username.Trim(),
                Database = database.Trim(), Password = password, AllowLoadLocalInfile = bulkLoad }.ConnectionString;
        }

        internal static async Task<TransferPreview> PreviewAsync(DbDataReader reader, TransferProvider target, CancellationToken token)
        {
            var columns = Describe(reader, target);
            var sample = new DataTable();
            for (int i = 0; i < columns.Count; i++)
                sample.Columns.Add("C" + i, typeof(string)).Caption = columns[i].Source;
            while (sample.Rows.Count < 25 && await reader.ReadAsync(token))
            {
                var row = sample.NewRow();
                for (int i = 0; i < reader.FieldCount; i++)
                {
                    object value = reader.GetValue(i);
                    string s = value is byte[] bytes ? $"[{bytes.Length:N0} bytes]" :
                        value == DBNull.Value ? "(NULL)" : Convert.ToString(value);
                    row[i] = s.Length > 250 ? s.Substring(0, 250) + "..." : s;
                }
                sample.Rows.Add(row);
            }
            return new TransferPreview { Columns = columns, Sample = sample };
        }

        internal static List<TransferColumn> Describe(DbDataReader reader, TransferProvider target)
        {
            if (reader.FieldCount == 0) throw new InvalidOperationException("The query must return a result set.");
            DataTable schema = reader is SqlDataReader ? reader.GetSchemaTable() : null;
            var columns = new List<TransferColumn>();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                string name = reader.GetName(i);
                if (string.IsNullOrWhiteSpace(name)) name = "Column" + (i + 1);
                string type = MapType(reader.GetFieldType(i), target, schema?.Rows[i], reader.GetDataTypeName(i));
                columns.Add(new TransferColumn { Source = name, SourceType = reader.GetDataTypeName(i), CreateType = type });
            }
            return columns;
        }

        internal static string MapType(Type type, TransferProvider target, DataRow sqlSchema, string sourceType)
        {
            bool pg = target == TransferProvider.PostgreSql, my = target == TransferProvider.MySql;
            if (!my && !pg && sqlSchema != null)
            {
                // Do not interpolate a provider-defined type name directly into DDL.
                string builtIn = sourceType.ToUpperInvariant();
                switch (builtIn)
                {
                    case "CHAR": case "NCHAR": case "VARCHAR": case "NVARCHAR": case "VARBINARY": case "BINARY":
                        int size = Convert.ToInt32(sqlSchema["ColumnSize"]);
                        return builtIn + "(" + (size == int.MaxValue || size < 0 || size > 8000 ? "MAX" : size.ToString()) + ")";
                    case "DECIMAL": case "NUMERIC":
                        return builtIn + "(" + Convert.ToInt32(sqlSchema["NumericPrecision"]) + "," +
                            Convert.ToInt32(sqlSchema["NumericScale"]) + ")";
                    case "DATETIME2": case "DATETIMEOFFSET": case "TIME":
                        return sqlSchema.IsNull("NumericScale") ? builtIn : builtIn + "(" + Convert.ToInt32(sqlSchema["NumericScale"]) + ")";
                    case "SMALLDATETIME": case "DATETIME": case "DATE": case "BIT": case "TINYINT":
                    case "SMALLINT": case "INT": case "BIGINT": case "FLOAT": case "REAL": case "MONEY":
                    case "SMALLMONEY": case "UNIQUEIDENTIFIER": case "XML": case "SQL_VARIANT":
                        return builtIn;
                }
            }
            if (type == typeof(byte)) return pg ? "SMALLINT" : my ? "TINYINT UNSIGNED" : "TINYINT";
            if (type == typeof(short) || type == typeof(sbyte)) return "SMALLINT";
            if (type == typeof(int) || type == typeof(ushort)) return pg ? "INTEGER" : "INT";
            if (type == typeof(long) || type == typeof(uint)) return "BIGINT";
            if (type == typeof(ulong)) return "DECIMAL(20,0)";
            if (type == typeof(decimal))
            {
                if (pg) return "NUMERIC";
                if (my && sqlSchema != null && sqlSchema["NumericPrecision"] != DBNull.Value && sqlSchema["NumericScale"] != DBNull.Value)
                {
                    int precision = Convert.ToInt32(sqlSchema["NumericPrecision"]);
                    int scale = Convert.ToInt32(sqlSchema["NumericScale"]);
                    if (scale > 30) throw new InvalidOperationException("MySQL supports up to 30 decimal places. Cast the source column explicitly.");
                    if (precision >= 1 && scale >= 0 && scale <= precision) return $"DECIMAL({precision},{scale})";
                }
                return "DECIMAL(38,10)";
            }
            if (type == typeof(double)) return pg ? "DOUBLE PRECISION" : my ? "DOUBLE" : "FLOAT";
            if (type == typeof(float)) return my ? "FLOAT" : "REAL";
            if (type == typeof(bool)) return pg || my ? "BOOLEAN" : "BIT";
            if (type == typeof(DateTime)) return pg ? "TIMESTAMP" : my ? "DATETIME(6)" : "DATETIME2";
            if (type == typeof(DateTimeOffset) && !my) return pg ? "TIMESTAMPTZ" : "DATETIMEOFFSET";
            if (type == typeof(TimeSpan)) return my ? "TIME(6)" : "TIME";
            if (type == typeof(Guid)) return pg ? "UUID" : my ? "CHAR(36)" : "UNIQUEIDENTIFIER";
            if (type == typeof(byte[])) return pg ? "BYTEA" : my ? "LONGBLOB" : "VARBINARY(MAX)";
            if (type == typeof(string) || type == typeof(char)) return pg ? "TEXT" : my ? "LONGTEXT" : "NVARCHAR(MAX)";
            throw new InvalidOperationException("Cast the unsupported source type " + type.Name + " to a supported scalar type in the query.");
        }

        internal static void ValidateMapping(TransferTarget target, IList<TransferColumn> columns)
        {
            if (columns == null || columns.Count == 0) throw new InvalidOperationException("No columns to copy.");
            var names = new HashSet<string>(target.Provider == TransferProvider.PostgreSql ?
                StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
            foreach (var column in columns)
            {
                target.Quote(column.Target);
                if (target.Provider == TransferProvider.MySql && column.Target.StartsWith("@", StringComparison.Ordinal))
                    throw new InvalidOperationException("MySQL interprets names starting with @ as variables. Choose a different target name.");
                if (!names.Add(column.Target)) throw new InvalidOperationException($"Duplicate target column '{column.Target}'. Change its mapping.");
            }
        }

        internal static void CheckPreview(IList<TransferColumn> current, IList<TransferColumn> reviewed)
        {
            if (reviewed == null) return;
            if (current.Count != reviewed.Count || current.Where((c, i) => c.Source != reviewed[i].Source ||
                c.SourceType != reviewed[i].SourceType || c.CreateType != reviewed[i].CreateType).Any())
                throw new InvalidOperationException("The query schema changed. Preview the columns again.");
            for (int i = 0; i < current.Count; i++)
                if (reviewed[i].HasExplicitMapping) current[i].Target = reviewed[i].Target;
        }

        private static DbCommand Command(DbConnection conn, DbTransaction tx, string text)
        {
            DbCommand command = conn.CreateCommand();
            command.CommandText = text;
            command.Transaction = tx;
            return command;
        }

        private static void Parameter(DbCommand cmd, string name, string value)
        {
            var param = cmd.CreateParameter();
            param.ParameterName = name;
            param.Value = value;
            cmd.Parameters.Add(param);
        }

        private static async Task<bool> InspectAsync(DbConnection connection, DbTransaction tx, TransferTarget target,
            IList<TransferColumn> columns, CancellationToken token)
        {
            // Match by name, never by ordinal. Check binary COPY types before changing
            // any data because the PostgreSQL binary protocol does not cast between types.
            string query;
            if (target.Provider == TransferProvider.SqlServer)
                query = @"SELECT c.name, t.name,
                            CASE WHEN c.is_computed=1 OR c.system_type_id=189 THEN 1 ELSE 0 END,
                            CASE WHEN c.is_nullable=0 AND c.is_identity=0 AND c.is_computed=0
                                AND c.default_object_id=0 AND c.system_type_id<>189 THEN 1 ELSE 0 END
                           FROM sys.columns c JOIN sys.types t ON c.user_type_id=t.user_type_id
                           WHERE c.object_id=OBJECT_ID(@table,'U')";
            else if (target.Provider == TransferProvider.PostgreSql)
                query = @"SELECT column_name, data_type, is_generated='ALWAYS',
                            is_nullable='NO' AND column_default IS NULL AND is_identity='NO' AND is_generated='NEVER',
                            is_identity='YES' OR COALESCE(column_default, '') ~* 'nextval[[:space:]]*[(]'
                                OR pg_catalog.pg_get_serial_sequence(
                                    pg_catalog.format('%I.%I', table_schema, table_name), column_name) IS NOT NULL
                          FROM information_schema.columns WHERE table_schema=@schema AND table_name=@table";
            else
                query = @"SELECT column_name, data_type, extra LIKE '%STORED GENERATED%' OR extra LIKE '%VIRTUAL GENERATED%',
                            is_nullable='NO' AND column_default IS NULL AND extra NOT LIKE '%auto_increment%' AND extra NOT LIKE '%GENERATED%'
                          FROM information_schema.columns WHERE table_schema=DATABASE() AND table_name=@table";

            var available = new Dictionary<string, string>(target.Provider == TransferProvider.PostgreSql ?
                StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase);
            var required = new List<string>();
            var sequenceColumns = new HashSet<string>(StringComparer.Ordinal);
            using (var command = Command(connection, tx, query))
            {
                Parameter(command, "@table", target.Provider == TransferProvider.SqlServer ? target.Qualified : target.Table);
                if (target.Provider == TransferProvider.PostgreSql) Parameter(command, "@schema", target.Schema);
                using (var reader = await command.ExecuteReaderAsync(token))
                {
                    while (await reader.ReadAsync(token))
                    {
                        string name = reader.GetString(0);
                        // Keep generated columns in the name set. An exact match on one
                        // must fail rather than silently redirecting to a differently cased column.
                        available.Add(name, Convert.ToBoolean(reader[2]) ? null : reader.GetString(1));
                        if (Convert.ToBoolean(reader[3])) required.Add(name);
                        if (target.Provider == TransferProvider.PostgreSql && reader.GetBoolean(4))
                            sequenceColumns.Add(name);
                    }
                }
            }

            return ValidateTarget(target, columns, available, required, sequenceColumns);
        }

        internal static bool ValidateTarget(TransferTarget target, IList<TransferColumn> columns, Dictionary<string, string> available,
            List<string> required, ISet<string> sequenceColumns = null)
        {
            if (available.Count == 0) return false;
            if (target.Mode == TransferMode.SchemaOnly)
                throw new InvalidOperationException("The table already exists. Schema only creates a new table and leaves existing tables untouched.");

            if (target.Provider == TransferProvider.PostgreSql)
            {
                // Older transfers used unquoted identifiers. PostgreSQL folded ASCII
                // capitals to lowercase. Prefer the exact quoted name whenever present,
                // and never reinterpret a name the user entered in the mapping grid.
                foreach (var column in columns)
                {
                    if (column.HasExplicitMapping || available.ContainsKey(column.Target)) continue;
                    string legacy = new string(column.Source.Select(ch =>
                        ch >= 'A' && ch <= 'Z' ? char.ToLowerInvariant(ch) : ch).ToArray());
                    if (available.ContainsKey(legacy)) column.Target = legacy;
                }
                // Distinct source names can resolve to the same legacy destination.
                ValidateMapping(target, columns);
            }
            var unmapped = new HashSet<string>(required, available.Comparer);
            foreach (var column in columns)
            {
                // COPY writes explicit IDs without advancing their sequence. Do not
                // write them until safe, concurrent sequence reconciliation is available.
                if (target.Provider == TransferProvider.PostgreSql && sequenceColumns?.Contains(column.Target) == true)
                    throw new InvalidOperationException($"Column '{column.Target}' uses a PostgreSQL sequence. Omit it from the source query so PostgreSQL generates the ID.");
                if (!available.TryGetValue(column.Target, out string type) || type == null)
                    throw new InvalidOperationException($"No writable column named '{column.Target}' on {target.Qualified}. Review the column mappings.");
                if (target.Provider == TransferProvider.PostgreSql && !CompatiblePostgresType(column.CreateType, type))
                    throw new InvalidOperationException($"Column '{column.Target}' is {type}. Binary COPY requires {column.CreateType}. Cast the source column first.");
                unmapped.Remove(column.Target);
            }
            if (unmapped.Count > 0) throw new InvalidOperationException("Missing required target columns: " + string.Join(", ", unmapped));
            return true;
        }

        internal static bool CompatiblePostgresType(string source, string destination)
        {
            switch (destination)
            {
                case "character varying": case "character": return source == "TEXT";
                case "timestamp without time zone": return source == "TIMESTAMP";
                case "timestamp with time zone": return source == "TIMESTAMPTZ";
                case "time without time zone": return source == "TIME";
                default: return string.Equals(source, destination, StringComparison.OrdinalIgnoreCase);
            }
        }

        private static async Task ExecuteAsync(DbConnection connection, DbTransaction tx, string sql, CancellationToken token)
        {
            using (var cmd = Command(connection, tx, sql)) await cmd.ExecuteNonQueryAsync(token);
        }

        internal static async Task<long> WriteAsync(TransferTarget target, DbDataReader source,
            List<TransferColumn> columns, IProgress<string> progress, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            ValidateMapping(target, columns);
            if (target.Mode == TransferMode.Replace && !source.HasRows)
                throw new InvalidOperationException("Source returned no rows. Replacement cancelled.");
            progress.Report("Checking destination and column mappings...");
            using (var connection = Connect(target.Provider, target.ConnectionString))
            {
                await connection.OpenAsync(token);
                bool mysql = target.Provider == TransferProvider.MySql;
                if (mysql && target.Mode != TransferMode.SchemaOnly)
                {
                    using (var check = Command(connection, null, "SELECT @@GLOBAL.local_infile"))
                        if (!Convert.ToBoolean(await check.ExecuteScalarAsync(token)))
                            throw new InvalidOperationException("MySQL local_infile is disabled. No changes were made.");
                }
                bool exists = await InspectAsync(connection, null, target, columns, token);
                if (!exists && !target.CreateMissing && target.Mode != TransferMode.SchemaOnly)
                    throw new InvalidOperationException("The destination table was not found. Enable Create if missing or select another table.");
                string create = "CREATE TABLE " + target.Qualified + " (" +
                    string.Join(", ", columns.Select(c => target.Quote(c.Target) + " " + c.CreateType)) + ")" + (mysql ? " ENGINE=InnoDB" : "");
                // MySQL DDL commits implicitly. Create only a missing table, before the
                // transaction. Never TRUNCATE a MySQL target, even on a failed transfer.
                if (mysql && !exists) await ExecuteAsync(connection, null, create, token);
                if (mysql && target.Mode == TransferMode.SchemaOnly) return 0;
                if (mysql && exists)
                {
                    using (var check = Command(connection, null,
                        "SELECT engine FROM information_schema.tables WHERE table_schema=DATABASE() AND table_name=@table"))
                    {
                        Parameter(check, "@table", target.Table);
                        if (!string.Equals(Convert.ToString(await check.ExecuteScalarAsync(token)), "InnoDB", StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("The MySQL destination must use InnoDB for transactional writes.");
                    }
                }
                using (var tx = connection.BeginTransaction())
                {
                    if (!exists && !mysql) await ExecuteAsync(connection, tx, create, token);
                    long count = 0;
                    if (target.Mode != TransferMode.SchemaOnly)
                    {
                        if (target.Mode == TransferMode.Replace && exists)
                        {
                            progress.Report("Replacing destination rows in a transaction...");
                            if (mysql)
                            {
                                // Unlike TRUNCATE, a transactional DELETE can propagate to child
                                // tables. Do not silently include those tables in the operation.
                                using (var guard = Command(connection, tx, @"SELECT COUNT(*) FROM information_schema.referential_constraints
                                    WHERE unique_constraint_schema=DATABASE() AND referenced_table_name=@table
                                    AND delete_rule IN ('CASCADE','SET NULL','SET DEFAULT')"))
                                {
                                    Parameter(guard, "@table", target.Table);
                                    if (Convert.ToInt64(await guard.ExecuteScalarAsync(token)) != 0)
                                        throw new InvalidOperationException("Replace would affect referencing tables. Use an explicit migration instead.");
                                }
                            }
                            await ExecuteAsync(connection, tx, ReplacementSql(target), token);
                        }
                        progress.Report("Copying rows...");
                        if (connection is SqlConnection sql)
                            count = await CopySqlAsync(sql, (SqlTransaction)tx, target, source, columns, progress, token);
                        else if (connection is NpgsqlConnection pg)
                            count = await CopyPostgresAsync(pg, target, source, columns, progress, token);
                        else
                            count = await CopyMySqlAsync((MySqlConnection)connection, (MySqlTransaction)tx, target, source, columns, progress, token);
                        if (target.Mode == TransferMode.Replace && count == 0)
                            throw new InvalidOperationException("Source returned no rows. Replacement cancelled.");
                    }
                    token.ThrowIfCancellationRequested();
                    progress.Report("Committing changes...");
                    try { tx.Commit(); }
                    catch (Exception ex) { throw new InvalidOperationException("Commit could not be confirmed. Verify the destination before retrying. " + ex.Message, ex); }
                    return count;
                }
            }
        }

        internal static string ReplacementSql(TransferTarget target)
        {
            if (target.Mode != TransferMode.Replace)
                throw new InvalidOperationException("Only a replacement can remove rows.");
            if (target.Provider == TransferProvider.MySql) return "DELETE FROM " + target.Qualified;
            return "TRUNCATE TABLE " + target.Qualified +
                (target.Provider == TransferProvider.PostgreSql ? " CONTINUE IDENTITY" : "");
        }

        private static async Task<long> CopySqlAsync(SqlConnection connection, SqlTransaction tx, TransferTarget target,
            DbDataReader source, List<TransferColumn> columns, IProgress<string> progress, CancellationToken token)
        {
            using (var copy = new SqlBulkCopy(connection, target.Options, tx)
            {
                DestinationTableName = target.Qualified, BatchSize = 10000, BulkCopyTimeout = 0, NotifyAfter = 5000, EnableStreaming = true
            })
            {
                for (int i = 0; i < columns.Count; i++) copy.ColumnMappings.Add(i, columns[i].Target);
                copy.SqlRowsCopied += (sender, e) => progress.Report($"{e.RowsCopied:N0} rows copied...");
                await copy.WriteToServerAsync(source, token);
                return copy.RowsCopied64;
            }
        }

        private static async Task<long> CopyMySqlAsync(MySqlConnection connection, MySqlTransaction tx, TransferTarget target,
            DbDataReader source, List<TransferColumn> columns, IProgress<string> progress, CancellationToken token)
        {
            var copy = new MySqlBulkCopy(connection, tx)
            {
                DestinationTableName = target.Qualified, BulkCopyTimeout = 0, NotifyAfter = 5000,
                ConflictOption = MySqlBulkLoaderConflictOption.None
            };
            for (int i = 0; i < columns.Count; i++) copy.ColumnMappings.Add(new MySqlBulkCopyColumnMapping(i, columns[i].Target));
            copy.MySqlRowsCopied += (sender, e) => progress.Report($"{e.RowsCopied:N0} rows copied...");
            // With ConflictOption.None, MySqlConnector itself compares the streamed
            // source count to RowsInserted and raises BulkCopyFailed on a mismatch.
            // Treat conversion warnings as failures even when row counts agree.
            try
            {
                var result = await copy.WriteToServerAsync(source, token);
                if (result.Warnings.Count != 0)
                    throw new InvalidOperationException("MySQL rejected or converted data. " + result.Warnings[0].Message);
                return result.RowsInserted;
            }
            catch (MySqlException ex) when (ex.ErrorCode == MySqlErrorCode.BulkCopyFailed)
            {
                throw new InvalidOperationException("MySQL did not insert every source row. " + ex.Message, ex);
            }
        }

        private static async Task<long> CopyPostgresAsync(NpgsqlConnection connection, TransferTarget target,
            DbDataReader source, List<TransferColumn> columns, IProgress<string> progress, CancellationToken token)
        {
            string names = string.Join(", ", columns.Select(c => target.Quote(c.Target)));
            long rows = 0;
            using (var importer = await connection.BeginBinaryImportAsync("COPY " + target.Qualified + " (" + names + ") FROM STDIN (FORMAT BINARY)", token))
            {
                while (await source.ReadAsync(token))
                {
                    await importer.StartRowAsync(token);
                    for (int i = 0; i < columns.Count; i++)
                    {
                        if (await source.IsDBNullAsync(i, token)) { await importer.WriteNullAsync(token); continue; }
                        object value = source.GetValue(i);
                        if (value is byte b) value = (short)b;
                        if (value is DateTime date) value = DateTime.SpecifyKind(date, DateTimeKind.Unspecified);
                        if (value is DateTimeOffset offset) value = offset.ToUniversalTime();
                        if (value is TimeSpan time) await importer.WriteAsync(time, NpgsqlTypes.NpgsqlDbType.Time, token);
                        else await importer.WriteAsync(value, token);
                    }
                    if (++rows % 5000 == 0) progress.Report($"{rows:N0} rows copied...");
                }
                ulong inserted = await importer.CompleteAsync(token);
                ValidatePostgresCount(rows, inserted);
            }
            return rows;
        }

        internal static void ValidatePostgresCount(long sent, ulong inserted)
        {
            // A BEFORE INSERT trigger can silently skip rows. An incomplete COPY
            // must fail inside the transaction, before a replacement can commit.
            if (inserted != (ulong)sent)
                throw new InvalidOperationException($"PostgreSQL inserted {inserted:N0} of {sent:N0} source rows. Transfer aborted. Check the destination triggers.");
        }
    }
}
