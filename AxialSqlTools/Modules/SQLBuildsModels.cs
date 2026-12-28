using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace AxialSqlTools
{
    public sealed partial class AxialSqlToolsPackage
    {
        public class SQLVersionInfo
        {
            public string SqlVersion { get; set; }    // e.g. "SQL Server 2022"
            public Version BuildNumber { get; set; }   // e.g. "16.0.1000"
            public DateTime ReleaseDate { get; set; }
            public string UpdateName { get; set; }    // e.g. "CU5" or "Security Update XYZ"
            public string KbNumber { get; set; }    // e.g. "CU5" or "Security Update XYZ"
            public string Url { get; set; }
        }

        public class SQLBuildsData
        {
            public Dictionary<string, List<SQLVersionInfo>> Builds { get; set; } = new Dictionary<string, List<SQLVersionInfo>>();
        }

    }

    internal static class BuildLookup
    {
        private static string Normalize(string text)
        {
            // Some workbooks omit the KB prefix or spell out "Cumulative Update".
            string normalized = Regex.Replace(text ?? "", @"(?i)\bcumulative\s+update\s*#?\s*(?=\d)", "CU");
            return Regex.Replace(normalized, @"(?i)\b(KB|CU)\s*(?=\d)", "$1");
        }

        public static string Index(string version, AxialSqlToolsPackage.SQLVersionInfo item)
        {
            string kb = item.KbNumber?.Trim() ?? "";
            if (kb.Length > 0 && char.IsDigit(kb[0])) kb = "KB" + kb;
            return Normalize(version + " " + item.BuildNumber + " " + kb + " " + item.UpdateName) + " " + item.UpdateName;
        }

        public static string[] Terms(string text) => Normalize(text).Split((char[])null, StringSplitOptions.RemoveEmptyEntries);

        public static bool Matches(string index, string[] terms) =>
            terms.All(term => index.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0);
    }
}
