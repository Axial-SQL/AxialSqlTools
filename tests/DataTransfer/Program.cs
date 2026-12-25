using AxialSqlTools;
using MySqlConnector;
using Npgsql;
using System;
using System.Collections.Generic;
using System.Data;
using System.Threading;
using System.Threading.Tasks;

internal static class Program
{
    private static int assertions;

    private static void Check(bool ok, string description)
    {
        if (!ok) throw new InvalidOperationException("Failed: " + description);
        assertions++;
    }

    private static void Reject(Action action, string description)
    {
        try { action(); }
        catch (InvalidOperationException) { assertions++; return; }
        throw new InvalidOperationException("Should reject: " + description);
    }

    private static TransferTarget Target(TransferProvider provider, string name)
    {
        var target = new TransferTarget { Provider = provider };
        target.SetTable(name);
        return target;
    }

    private static async Task Main()
    {
        var sql = Target(TransferProvider.SqlServer, "orders");
        Check(sql.Qualified == "[dbo].[orders]", "stable SQL default");
        sql.SetTable("[Quarter.1] . [abc]]def]");
        Check(sql.Qualified == "[Quarter.1].[abc]]def]", "escaped name with dot");
        Check(sql.Quote("x] y") == "[x]] y]", "SQL column escaping");
        var pg = Target(TransferProvider.PostgreSql, "MyTable");
        Check(pg.Qualified == "\"public\".\"mytable\"", "PostgreSQL unquoted names");
        pg.SetTable("\"Mixed Case\".\"a\"\"b\"");
        Check(pg.Qualified == "\"Mixed Case\".\"a\"\"b\"", "quoted PostgreSQL names");
        Reject(() => pg.Quote(new string('å', 32)), "PostgreSQL 63 byte limit");
        var my = Target(TransferProvider.MySql, "`a``b`");
        Check(my.Qualified == "`a``b`", "MySQL escaping");
        Reject(() => my.SetTable("otherdb.table"), "MySQL selected database only");
        foreach (var name in new[] { "", ".", "dbo.", "dbo..foo", "a.b.c", "t;SELECT 1", "[]", "[t] comment", "[x\n]", "[a].[b", new string('a',129) })
        {
            Reject(() => sql.SetTable(name), "malformed name " + name);
        }
        Reject(() => TransferEngine.ExternalConnection(TransferProvider.MySql, "db", "65536", "d", "u", ""), "large port");
        Reject(() => TransferEngine.ExternalConnection(TransferProvider.PostgreSql, "db", "0", "d", "u", ""), "zero port");
        Reject(() => TransferEngine.ExternalConnection(TransferProvider.MySql, "", "3306", "d", "u", ""), "empty server");
        string connection = TransferEngine.ExternalConnection(TransferProvider.MySql, "localhost", "3306", "db", "user", "a; b");
        Check(!new MySqlConnectionStringBuilder(connection).AllowLoadLocalInfile, "local infile off for tests and source");
        string pgConnection = TransferEngine.ExternalConnection(TransferProvider.PostgreSql, "db", "5432", "mydb", "user", "a; b");
        Check(new NpgsqlConnectionStringBuilder(pgConnection).Password == "a; b", "preserve password");
        var input = new DataTable();
        input.Columns.Add("Id", typeof(int));
        input.Columns.Add("Data", typeof(byte[]));
        input.Columns.Add("Name.with.dot", typeof(string));
        input.Columns.Add("Changed", typeof(DateTimeOffset));
        for (int i = 0; i < 38; i++) input.Rows.Add(i, new byte[5], i == 0 ? DBNull.Value : (object)new string('a', 500), DateTimeOffset.UtcNow);
        using (var reader = input.CreateDataReader())
        {
            var preview = await TransferEngine.PreviewAsync(reader, TransferProvider.PostgreSql, CancellationToken.None);
            Check(preview.Sample.Rows.Count == 25 && reader.Read() && reader.GetInt32(0) == 25, "sample stops at 25 without consuming more");
            Check((string)preview.Sample.Rows[0][1] == "[5 bytes]", "binary labels");
            Check((string)preview.Sample.Rows[0][2] == "(NULL)", "null marker");
            Check(preview.Sample.Columns[2].Caption == "Name.with.dot", "caption retains special names");
            Check(((string)preview.Sample.Rows[1][2]).Length == 253, "capped text");
            Check(preview.Columns[3].CreateType == "TIMESTAMPTZ", "timestamp mapping");
            Check(preview.Columns[1].CreateType == "BYTEA", "binary mapping");
            preview.Columns[0].Target = "custom";
            var columns = TransferEngine.Describe(reader, TransferProvider.PostgreSql);
            TransferEngine.CheckPreview(columns, preview.Columns);
            Check(columns[0].Target == "custom", "editable mapping");
            columns[0].Source = "renamed";
            Reject(() => TransferEngine.CheckPreview(columns, preview.Columns), "schema changed");
            columns[0].Target = "DATA";
            Reject(() => TransferEngine.ValidateMapping(sql, columns), "duplicate column");
            columns[0].Target = "@foo";
            Reject(() => TransferEngine.ValidateMapping(my, columns), "MySQL variable name");
        }
        Check(TransferEngine.CompatiblePostgresType("TIMESTAMP", "timestamp without time zone"), "timestamp binary compatibility");
        Check(!TransferEngine.CompatiblePostgresType("INTEGER", "bigint"), "unsafe binary conversion");
        sql.SetTable("Orders");
        var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { { "id", "int" }, { "Name", "nvarchar" } };
        var required = new List<string> { "Id" };
        var columnsToWrite = new List<TransferColumn> { new TransferColumn { Target = "name", CreateType = "TEXT" } };
        Reject(() => TransferEngine.ValidateTarget(sql, columnsToWrite, names, required), "required target column missing");
        columnsToWrite.Add(new TransferColumn { Target = "ID", CreateType = "INTEGER" });
        Check(TransferEngine.ValidateTarget(sql, columnsToWrite, names, required), "case-insensitive name mapping");
        columnsToWrite[0].Target = "unknown";
        Reject(() => TransferEngine.ValidateTarget(sql, columnsToWrite, names, required), "unknown destination column");
        sql.Mode = TransferMode.SchemaOnly;
        Reject(() => TransferEngine.ValidateTarget(sql, columnsToWrite, names, required), "schema only preserves existing tables");
        Reject(() => TransferEngine.ReplacementSql(sql), "schema only cannot clear destination");
        sql.Mode = TransferMode.Append;
        Reject(() => TransferEngine.ReplacementSql(sql), "append cannot clear destination");
        sql.Mode = pg.Mode = my.Mode = TransferMode.Replace;
        Check(TransferEngine.ReplacementSql(sql) == "TRUNCATE TABLE [dbo].[Orders]", "SQL replacement");
        Check(TransferEngine.ReplacementSql(pg).EndsWith("CONTINUE IDENTITY"), "PostgreSQL preserves sequence state");
        var pgNames = new Dictionary<string, string> { { "id", "integer" }, { "caption", "text" } };
        var sequences = new HashSet<string> { "id" };
        var pgColumns = new List<TransferColumn> { new TransferColumn { Target = "caption", CreateType = "TEXT" } };
        Check(TransferEngine.ValidateTarget(pg, pgColumns, pgNames, new List<string>(), sequences), "PostgreSQL may generate a sequence-backed ID");
        pgColumns.Add(new TransferColumn { Target = "id", CreateType = "INTEGER" });
        Reject(() => TransferEngine.ValidateTarget(pg, pgColumns, pgNames, new List<string>(), sequences), "PostgreSQL replace cannot supply explicit sequence-backed ID");
        pg.Mode = TransferMode.Append;
        Reject(() => TransferEngine.ValidateTarget(pg, pgColumns, pgNames, new List<string>(), sequences), "PostgreSQL append cannot supply explicit sequence-backed ID");
        var orders = new DataTable();
        orders.Columns.Add("OrderID", typeof(int));
        using (var reader = orders.CreateDataReader())
        {
            var lower = new Dictionary<string, string>(StringComparer.Ordinal) { { "orderid", "integer" } };
            var both = new Dictionary<string, string>(lower, StringComparer.Ordinal) { { "OrderID", "integer" } };
            var auto = TransferEngine.Describe(reader, pg.Provider);
            var preview = TransferEngine.Describe(reader, pg.Provider);
            TransferEngine.CheckPreview(auto, preview);
            Check(TransferEngine.ValidateTarget(pg, auto, lower, new List<string> { "orderid" }) && auto[0].Target == "orderid",
                "untouched preview resolves a legacy lowercased target");
            Check(preview[0].Target == "OrderID" && !preview[0].HasExplicitMapping, "execution preserves preview defaults");
            var exact = TransferEngine.Describe(reader, pg.Provider);
            Check(TransferEngine.ValidateTarget(pg, exact, both, new List<string>()) && exact[0].Target == "OrderID",
                "exact mixed-case target takes precedence");
            var overridden = TransferEngine.Describe(reader, pg.Provider);
            preview[0].Target = "ORDERID";
            TransferEngine.CheckPreview(overridden, preview);
            Reject(() => TransferEngine.ValidateTarget(pg, overridden, lower, new List<string>()), "respect explicit spelling");
            var collision = TransferEngine.Describe(reader, pg.Provider);
            collision.Add(new TransferColumn { Source = "orderid", CreateType = "INTEGER" });
            Check(TransferEngine.ValidateTarget(pg, collision, both, new List<string>()), "distinct quoted names allowed");
            Reject(() => TransferEngine.ValidateTarget(pg, collision, lower, new List<string>()), "duplicate after name folding");
            var generated = TransferEngine.Describe(reader, pg.Provider);
            both["OrderID"] = null;
            Reject(() => TransferEngine.ValidateTarget(pg, generated, both, new List<string>()), "generated exact target prevents fallback");
            var serial = TransferEngine.Describe(reader, pg.Provider);
            Reject(() => TransferEngine.ValidateTarget(pg, serial, lower, new List<string>(), new HashSet<string> { "orderid" }),
                "folded names still respect sequence guard");
        }
        TransferEngine.ValidatePostgresCount(43, 43);
        TransferEngine.ValidatePostgresCount(0, 0);
        Reject(() => TransferEngine.ValidatePostgresCount(43, 0), "trigger ignored every row");
        Reject(() => TransferEngine.ValidatePostgresCount(43, 42), "trigger ignored one row");
        Reject(() => TransferEngine.ValidatePostgresCount(43, 44), "unexpected extra rows");
        Check(TransferEngine.ReplacementSql(my) == "DELETE FROM `a``b`", "MySQL replacement avoids DDL");
        var schema = new DataTable();
        schema.Columns.Add("NumericPrecision", typeof(int));
        schema.Columns.Add("NumericScale", typeof(int));
        schema.Columns.Add("ColumnSize", typeof(int));
        var meta = schema.Rows.Add(27, 8, int.MaxValue);
        Check(TransferEngine.MapType(typeof(string), sql.Provider, meta, "nvarchar") == "NVARCHAR(MAX)", "SQL max length");
        Check(TransferEngine.MapType(typeof(decimal), sql.Provider, meta, "decimal") == "DECIMAL(27,8)", "SQL precision");
        Check(TransferEngine.MapType(typeof(decimal), my.Provider, meta, "decimal") == "DECIMAL(27,8)", "MySQL precision");
        Check(TransferEngine.MapType(typeof(long), sql.Provider, meta, "custom name") == "BIGINT", "SQL alias type");
        input.Clear();
        using (var reader = input.CreateDataReader())
        {
            sql.Mode = TransferMode.Replace;
            var columns = TransferEngine.Describe(reader, sql.Provider);
            try
            {
                await TransferEngine.WriteAsync(sql, reader, columns, null, CancellationToken.None);
                throw new Exception("Empty replacement should have failed");
            }
            catch (InvalidOperationException e) { Check(e.Message.Contains("no rows"), "empty replacement stopped before SQL access"); }
            try
            {
                await TransferEngine.WriteAsync(sql, reader, columns, null, new CancellationToken(true));
                throw new Exception("Cancellation should have been honored");
            }
            catch (OperationCanceledException) { assertions++; }
        }
        Console.WriteLine($"{assertions} Data Transfer checks passed.");
    }
}
