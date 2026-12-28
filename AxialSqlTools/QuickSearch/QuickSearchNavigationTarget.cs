using System;
using System.Data;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Data.SqlClient;

namespace AxialSqlTools
{
    internal sealed class QuickSearchNavigationTarget
    {
        private readonly string connectionString;

        public QuickSearchNavigationTarget(string searchConnection)
        {
            if (string.IsNullOrWhiteSpace(searchConnection))
                throw new ArgumentException("Search connection is missing. Run the search again.");
            connectionString = searchConnection;
        }

        public SqlConnectionStringBuilder ForObject(ScriptObjectSelectionItem item)
        {
            return new SqlConnectionStringBuilder(connectionString) { InitialCatalog = item.DatabaseName };
        }

        public static bool IsExpectedEditor(SqlConnectionStringBuilder expected, string actualServer, string actualDatabase)
        {
            return string.Equals(actualServer, expected.DataSource, StringComparison.OrdinalIgnoreCase)
                && string.Equals(actualDatabase, expected.InitialCatalog, StringComparison.Ordinal);
        }

        public static ScriptObjectSelectionItem FromResult(DataRow row)
        {
            if (row == null) throw new ArgumentNullException(nameof(row));
            // Use catalog identifiers, never the preview or the decorated job-step caption.
            // The exact type also distinguishes scalar and table-valued function folders.
            return new ScriptObjectSelectionItem(
                Required(row, "NavigationTypeDesc"),
                Required(row, "ScriptSchemaName"),
                Required(row, "ScriptObjectName"), 0,
                Required(row, "ScriptDatabaseName"), 0, null);
        }

        private static string Required(DataRow row, string column)
        {
            string value = row.Table.Columns.Contains(column) ? row[column] as string : null;
            if (string.IsNullOrEmpty(value))
                throw new InvalidOperationException("This result has no navigation target. Run the search again.");
            return value;
        }
    }

    // Capture a single interpretation of a search for the result set and its preview.
    internal sealed class SearchExpression
    {
        private readonly Regex matcher;
        public bool WholeWord { get; }
        public string Pattern { get; }

        public SearchExpression(string text, bool wholeWord, bool wildcards)
        {
            WholeWord = wholeWord;
            string escaped = text.Replace("!", "!!");
            Pattern = wildcards ? escaped :
                "%" + escaped.Replace("%", "!%").Replace("_", "!_").Replace("[", "![") + "%";
            string expression = wildcards ? HighlightPattern(text) : Regex.Escape(text);
            if (wholeWord) expression = @"(?<![\w@$#])" + expression + @"(?![\w@$#])";
            try
            {
                matcher = new Regex(expression, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline,
                    TimeSpan.FromMilliseconds(150));
            }
            catch (ArgumentException) when (wildcards)
            {
                // SQL collation ranges need not be valid .NET regex ranges. Let SQL decide.
                matcher = new Regex("(?!)");
            }
        }

        // SQL Server evaluates LIKE. Highlight just its meaningful text, omitting
        // surrounding '%' characters, so a substring search doesn't paint the file.
        private static string HighlightPattern(string text)
        {
            string body = text.Trim('%');
            if (body.Length == 0) return "(?!)";
            var pattern = new StringBuilder();
            for (int i = 0; i < body.Length; i++)
            {
                char c = body[i];
                if (c == '%')
                {
                    if (i == 0 || body[i - 1] != '%') pattern.Append(".*?");
                }
                else if (c == '_') pattern.Append('.');
                else if (c == '[' && i + 1 < body.Length)
                {
                    // A closing bracket is a literal as the first member of []] or [^]].
                    int first = i + (body[i + 1] == '^' ? 2 : 1);
                    int end = first < body.Length ? body.IndexOf(']', first + 1) : -1;
                    if (end < 0)
                    {
                        pattern.Append(Regex.Escape("["));
                        continue;
                    }
                    string contents = body.Substring(i + 1, end - i - 1);
                    pattern.Append('[').Append(contents.Replace("\\", "\\\\").Replace("[", "\\[")).Append(']');
                    i = end;
                }
                else pattern.Append(Regex.Escape(c.ToString()));
            }
            return pattern.ToString();
        }

        public Match Match(string value) => matcher.Match(value ?? string.Empty);

        public bool TryPreview(string source, string jobName, string stepName, out string preview)
        {
            preview = string.Empty;
            Match match;
            try
            {
                match = Match(source);
                if (WholeWord && !match.Success && !Match(jobName).Success && !Match(stepName).Success) return false;
            }
            catch (RegexMatchTimeoutException) when (!WholeWord)
            {
                // SQL already matched. An expensive highlight must not suppress a result.
                match = System.Text.RegularExpressions.Match.Empty;
            }
            int start = Math.Max(0, match.Index - 40);
            preview = (start > 0 ? "..." : "") + source.Substring(start, Math.Min(source.Length - start, 160))
                .Replace('\r', ' ').Replace('\n', ' ').Replace('\t', ' ');
            return true;
        }
    }
}
