using AxialSqlTools.QuerySafety;
using System;
using System.Linq;

internal static class FatalActionAnalyzerTests
{
    private const string Delete = "DELETE FROM dbo.T;";
    private const string Update = "UPDATE dbo.T SET Flag = 1;";
    private const string Truncate = "TRUNCATE TABLE dbo.T;";
    private static int checks;
    private static int failures;

    private static int Main()
    {
        foreach (string sql in new[] { "SELECT FROM;", "DELETE FROM", "DELETE FROM dbo.T WHERE",
            "UPDATE dbo.T SET Flag =", "TRUNCATE TABLE", "SELECT 'oops", "/* unfinished" })
            Check(sql, true);

        foreach (string sql in new[] { "SELECT 1;", "DELETE FROM dbo.T WHERE Id = 1;",
            "UPDATE dbo.T SET Flag = 1 WHERE Id = 2;", "TRUNCATE TABLE #T;", "DELETE FROM @T;",
            "DELETE t FROM #T t;", ";WITH c AS (SELECT * FROM #T) DELETE FROM c;",
            "CREATE OR ALTER PROC dbo.P AS DELETE FROM dbo.T;" })
            Check(sql, false);

        CheckBatches(Delete, "DELETE without WHERE [dbo].[T]");
        CheckBatches(Update, "UPDATE without WHERE [dbo].[T]");
        CheckBatches(Truncate, "TRUNCATE TABLE [dbo].[T]");

        Check("GO\n" + Delete + "\nGO 2\nGO\n" + Update + "\nGO\n" + Truncate + "\nGO\nSELECT 'oops", true,
            "2 DELETE without WHERE [dbo].[T]", "5 UPDATE without WHERE [dbo].[T]", "7 TRUNCATE TABLE [dbo].[T]");
        Check("DELETE FROM dbo.T WHERE Id=1;\nGO\nSELECT 'oops", true);
        Check("SELECT 1\nGO\nSELECT 'oops\nGO\n" + Delete, true);
        Check("SELECT 'text\nGO\n" + Delete + "\n';\nGO\nSELECT FROM;", true);
        Check("/*\nGO 2\n" + Delete + "\n*/\nGO\nSELECT 'oops", true);
        Check("SELECT [text\nGO\n" + Delete + "\n];", false);
        Check("SELECT 1;\nGO\nCREATE PROC dbo.P AS " + Delete + "\nGO\nSELECT 'oops", true);
        Check("SELECT 1;\nGO\n" + Delete + "\nGO\nSELECT \\", true, "3 DELETE without WHERE [dbo].[T]");
        Check("SELECT \\\nGO\n" + Delete, true, "3 DELETE without WHERE [dbo].[T]");

        CheckSqlCmd();
        Console.WriteLine("Passed " + (checks - failures) + " of " + checks + " query safety checks.");
        return failures == 0 ? 0 : 1;
    }

    private static void CheckBatches(string statement, string action)
    {
        Check(statement, false, "1 " + action);
        foreach (string separator in new[] { "\r\nGO\r\n", "\n  go 3 -- repeat\n" })
        {
            Check("SELECT 1;" + separator + statement + separator, false, "3 " + action);
            Check("SELECT FROM;" + separator + statement, true, "3 " + action);
            foreach (string invalid in new[] { "SELECT FROM;", "SELECT 'oops", "SELECT [oops", "/* unfinished", "SELECT \"oops" })
                Check(statement + separator + invalid, true, "1 " + action);
        }
    }

    private static void CheckSqlCmd()
    {
        const string target = ":setvar Target dbo.T\r\n";
        Check(target + "DELETE FROM $(Target);", true, "2 DELETE without WHERE [$(Target)]");
        Check(target + "TRUNCATE TABLE $(Target);", true, "2 TRUNCATE TABLE [$(Target)]");
        Check(":setvar NewFlag 1\nUPDATE dbo.T SET Flag=$(NewFlag);", true, "2 UPDATE without WHERE [dbo].[T]");
        Check(":setvar X 1\n" + Delete, true, "2 DELETE without WHERE [dbo].[T]");
        Check("  :SeTvAr X 1\n:on error exit\n" + Update, true, "3 UPDATE without WHERE [dbo].[T]");
        Check("DELETE FROM $(Database).dbo.T;", true, "1 DELETE without WHERE [$(Database)].[dbo].[T]");
        Check("TRUNCATE TABLE [$(Target)];", true, "1 TRUNCATE TABLE [$(Target)]");
        Check(":connect Server\\Instance\r\n" + Delete, true, "2 DELETE without WHERE [dbo].[T]");
        Check(":r C:\\local\\setup.sql\nGO\n" + Update, true, "3 UPDATE without WHERE [dbo].[T]");
        Check(target + "DELETE FROM $(Target);\r\nGO 2\r\nSELECT 'oops", true, "2 DELETE without WHERE [$(Target)]");
        Check(target + "DELETE FROM $(Target) WHERE Id=$(Id);", true);
        Check(target + "UPDATE dbo.T SET Flag=$(Flag) WHERE Id=1;", true);
        Check(target + "SELECT * FROM $(Target);", true);
        Check(target + "TRUNCATE TABLE #T;", true);
        Check(target + "CREATE PROC dbo.Test AS DELETE FROM $(Target);", true);
        Check(":setvar Year 2026\nUPDATE dbo.T_$(Year) SET Flag=1;", true, "2 UPDATE without WHERE [dbo].[T_$(Year)]");
        Check("UPDATE dbo.$(Prefix)Log SET Flag=1;", true, "1 UPDATE without WHERE [dbo].[$(Prefix)Log]");
        Check("DELETE FROM dbo.T_$(Year) WHERE Id=1;", true);
        Check("UPDATE t SET Flag=1 FROM dbo.T t WHERE t.Id=$(Id);", true);
        Check("DELETE FROM dbo.T WHERE Id=1;\nGO $(Repeat)\n" + Truncate, true, "3 TRUNCATE TABLE [dbo].[T]");
        Check(":setvar Cmd \"DELETE FROM dbo.T\"\n$(Cmd);", true, "2 Unresolved SQLCMD command $(Cmd)");
        Check(":setvar Attrs \"Flag=1\"\nUPDATE dbo.T SET $(Attrs);", true, "2 Possible UPDATE Review SQLCMD substitution");
        Check(":setvar S O'Brien\n" + Delete, true, "2 DELETE without WHERE [dbo].[T]");
        Check(Delete + "\n:out C:\\logs\\test.txt", true, "1 DELETE without WHERE [dbo].[T]");
        Check(":r C:\\one.sql\n:connect Server\\Instance\n" + Delete + "\nGO\n" + Update, true,
            "3 DELETE without WHERE [dbo].[T]", "5 UPDATE without WHERE [dbo].[T]");
        Check("SELECT '$(x)' AS [DELETE];", true);
        Check(":setvar Name P\nCREATE OR ALTER PROC dbo.usp_$(Name) AS " + Delete, true);
        Check("SELECT \\ 'unfinished\nGO\n" + Delete, true);
        Check("SELECT 1; UPDATE dbo.T SET $(Attrs);", true, "1 Possible UPDATE Review SQLCMD substitution");
        Check("UPDATE dbo.T SET $(Attrs) WHERE Id=1;", true);
        Check("UPDATE dbo.T SET $(Attrs) FROM (SELECT Id FROM Other WHERE Valid=1) a;", true,
            "1 Possible UPDATE Review SQLCMD substitution");
        Check("SELECT " + new string('\\', 1000) + "\nGO\n" + Delete, true, "3 DELETE without WHERE [dbo].[T]");
        Check("SELECT FROM;\nGO\n" + Update + "\nGO\n" + Delete + "\nGO 4\nSELECT [oops", true,
            "3 UPDATE without WHERE [dbo].[T]", "5 DELETE without WHERE [dbo].[T]");
        Check("SELECT 1;\n$(Cmd);", true, "2 Unresolved SQLCMD command $(Cmd)");
        Check("DELETE FROM $(Target) WHERE $(Predicate);", true);
        Check("DELETE dbo.T WHERE Id=$(Id); SELECT FROM;", true);
        Check("UPDATE #T SET Id=$(Id); SELECT FROM;", true);
        Check("SELECT FROM; DELETE dbo.T WHERE Id=$(Id);", true);
        Check(":setvar X O'Brien\nGO\n" + Delete + "\nGO\nSELECT 'end';", true, "3 DELETE without WHERE [dbo].[T]");
        Check("SELECT 'line\n:setvar x 1\nGO\nDELETE FROM dbo.T;'; -- $(comment)", false);
        Check("/* :setvar x 1\nDELETE FROM $(T); */ SELECT 1;", false);
    }

    private static void Check(string sql, bool partial, params string[] expected)
    {
        checks++;
        var result = FatalActionAnalyzer.Analyze(sql);
        var actual = result.Actions.Select(a => a.Line + " " + a.Operation + " " + a.Target).ToArray();
        if (expected.SequenceEqual(actual) && result.RequiresConfirmation == (expected.Length > 0) &&
            (result.Limitation != null) == partial) return;

        failures++;
        Console.Error.WriteLine("FAIL " + sql.Replace("\r", "").Replace("\n", " | ") +
            "\nExpected " + string.Join(", ", expected) + " (partial=" + partial + ")" +
            "\nGot " + string.Join(", ", actual) + " (partial=" + (result.Limitation != null) + ")");
    }
}
