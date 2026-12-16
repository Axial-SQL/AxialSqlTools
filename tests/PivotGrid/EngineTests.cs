using System;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class EngineTests
    {
        public static void Run()
        {
            HierarchyAndDrillDown();
            ExactPrefixes();
            ColumnOrder();
            OutputLimits();
        }

        private static PivotField[] Fields() => new[]
        {
            new PivotField(0, "Region", typeof(string)), new PivotField(1, "Database", typeof(string)),
            new PivotField(2, "User", typeof(string)), new PivotField(3, "Quarter", typeof(string)),
            new PivotField(4, "Cost", typeof(decimal))
        };

        private static void HierarchyAndDrillDown()
        {
            var source = new PivotSnapshot(Fields(), new[]
            {
                new[] { "East", "Billing", "A", "Q1", "10" },
                new[] { "East", "Orders", "B", "Q1", "120" },
                new[] { "East", "Billing", "B", "Q1", "20" },
                new[] { "East", "Billing", "A", "Q2", null },
                new[] { "West", "Orders", "A", "Q2", "5" },
                new[] { "East", "Billing", "A", "Q1", "-1" }
            }, true);
            var request = new PivotRequest
            {
                IncludeSubtotals = true,
                Rows = new[] { 0, 1, 2 }, Columns = new[] { 3 },
                Filters = new[] { new PivotFilter { Field = 4, Operator = PivotFilterOperator.NotEquals, Text = "-1" } },
                Measures = new[]
                {
                    new PivotMeasure { Aggregation = PivotAggregation.Average, Value = 4 },
                    new PivotMeasure { Aggregation = PivotAggregation.DistinctCount, Value = 2 },
                    new PivotMeasure { Aggregation = PivotAggregation.Sum, Value = 4 },
                    new PivotMeasure { Aggregation = PivotAggregation.CountRows }
                }
            };
            var result = PivotEngine.Build(source, request, CancellationToken.None);
            var table = result.Table;
            Check(result.MatchedRows == 4, "Filter should exclude a null and a negative amount");
            Check(table.Rows.Count == 10, "Expected four leaves, five parent groups and a grand total");
            int[] parents = { -1, 0, 1, 1, 0, 4, -1, 6, 7, -1 };
            int[] depths = { 1, 2, 3, 3, 2, 3, 1, 2, 3, 0 };
            for (int i = 0; i < table.Rows.Count; i++)
            {
                Check(result.ParentRow(i) == parents[i], "Invalid parent row identity");
                Check(result.RowDepth(i) == depths[i] && result.IsSubtotal(i) == (depths[i] == 1 || depths[i] == 2),
                    "Incorrect grouping level");
                for (int col = result.RowColumnCount; col < table.Columns.Count; col += request.Measures.Length)
                {
                    var details = result.GetUnderlyingRows(i, col, CancellationToken.None);
                    var records = details.GetPage(0).Rows.Cast<DataRow>().ToArray();
                    var costs = records.Select(r => decimal.Parse((string)r[5], CultureInfo.InvariantCulture)).ToArray();
                    Check(costs.All(n => n >= 0), "Drill-down lost the filter");
                    Check(costs.Length == 0
                        ? table.Rows[i][col] == DBNull.Value && table.Rows[i][col + 2] == DBNull.Value
                        : Equals(table.Rows[i][col], costs.Average()) && Equals(table.Rows[i][col + 2], costs.Sum()),
                        "Sum or weighted average disagrees with source rows");
                    Check(Convert.ToInt32(table.Rows[i][col + 1]) == records.Select(r => r[3]).Distinct().Count() &&
                        Convert.ToInt32(table.Rows[i][col + 3]) == details.Count, "Distinct or row count disagrees with source rows");
                }
            }
            Check(Equals(table.Rows[0][3], 50m) && Convert.ToInt32(table.Rows[0][4]) == 2,
                "Parent must use all source values, including repeated users from different children");
            Check(result.GetRowKey(0).SequenceEqual(new object[] { "East" }) && result.GetRowKey(9) == null,
                "Parent keys should include only the constrained prefix");
            Check(result.GetColumnKey(0) == null && result.GetColumnKey(11) == null &&
                result.GetColumnKey(6).SequenceEqual(new object[] { "Q1" }), "Column identity should account for every measure");
            result.GetRowKey(0)[0] = "changed";
            result.GetColumnKey(3)[0] = "changed";
            Check(result.GetUnderlyingRows(0, 3, CancellationToken.None).Count == 3, "A caller changed a stored key");

            request.Filters = new PivotFilter[0];
            request.Columns = new int[0];
            result = PivotEngine.Build(source, request, CancellationToken.None);
            Check(Equals(result.Table.Rows[0][3], 149m / 4m), "Row-only average should ignore nulls");
            Check(result.GetUnderlyingRows(0, 3, CancellationToken.None).Count == 5, "Row-only parent drill-down should contain nulls");
            var empty = PivotEngine.Build(new PivotSnapshot(source.Fields, new string[0][]), request, CancellationToken.None);
            Check(empty.Table.Rows.Count == 1 && !empty.IsSubtotal(0) && empty.RowDepth(0) == 0, "Empty pivots show a grand total alone");

            request.IncludeSubtotals = false;
            var flat = PivotEngine.Build(source, request, CancellationToken.None);
            Check(flat.Table.Rows.Count == 5 && flat.ParentRow(1) == -1 && flat.RowDepth(1) == 3,
                "Disabling subtotals preserves the flat pivot");
        }

        private static void ExactPrefixes()
        {
            // Culture comparison can treat two different spellings as equal.
            // The second field must never split either parent into two groups.
            string[] labels = { "a\u0301", "\u00e1", null, "NULL", "", "Grand total" };
            var source = new PivotSnapshot(Fields(), labels.SelectMany(label =>
                new[] { new[] { label, "b", "u", "Q1", "2" }, new[] { label, "a", "v", "Q1", "1" } }).ToArray(), true);
            var result = PivotEngine.Build(source, new PivotRequest { Rows = new[] { 0, 1 }, IncludeSubtotals = true },
                CancellationToken.None);
            Check(result.Table.Rows.Count == labels.Length * 3 + 1, "Repeated or missing parent");
            for (int i = 0; i < labels.Length * 3; i += 3)
            {
                Check(result.IsSubtotal(i) && result.ParentRow(i + 1) == i && result.ParentRow(i + 2) == i,
                    "Children detached from an exact parent key");
                Check(result.GetUnderlyingRows(i, 2, CancellationToken.None).Count == 2,
                    "Grouping conflated real nulls, text or empty labels");
            }
        }

        private static void ColumnOrder()
        {
            var fields = new[]
            {
                new PivotField(0, "Month", typeof(int)), new PivotField(1, "Date", typeof(DateTime)),
                new PivotField(2, "Account", typeof(string))
            };
            var source = new PivotSnapshot(fields, new[]
            {
                new[] { "10", "01/01/2024", "A" }, new[] { "2", "12/31/2023", "B" },
                new[] { "2", "01/01/2024", "A" }, new[] { "1", "01/01/2024", "A" },
                new[] { "10", "01/01/2024", "C" }
            });
            var request = new PivotRequest
            {
                Columns = new[] { 0, 1 },
                Measures = new[]
                {
                    new PivotMeasure { Aggregation = PivotAggregation.DistinctCount, Value = 2 },
                    new PivotMeasure { Aggregation = PivotAggregation.Sum, Value = 0 },
                    new PivotMeasure { Aggregation = PivotAggregation.DistinctCount, Value = 2 }
                }
            };
            var result = PivotEngine.Build(source, request, CancellationToken.None);
            Check(result.GetColumnKey(1).SequenceEqual(new object[] { "1", "01/01/2024" }) &&
                result.GetColumnKey(4).SequenceEqual(new object[] { "2", "12/31/2023" }) &&
                result.GetColumnKey(7).SequenceEqual(new object[] { "2", "01/01/2024" }) &&
                result.GetColumnKey(10).SequenceEqual(new object[] { "10", "01/01/2024" }),
                "Numeric and date column levels should follow typed order");
            var total = result.Table.Rows[0];
            Check(Convert.ToInt32(total[10]) == 2 && Equals(total[11], 20m) && Equals(total[12], total[10]) &&
                Convert.ToInt32(total[13]) == 3 && Equals(total[14], 25m) && Equals(total[15], total[13]),
                "Repeated measures lost their positions");
        }

        private static void OutputLimits()
        {
            // 2,000 leaves x 130 columns fit the limit. Their 2,000 additional parents do not.
            var source = new PivotSnapshot(Fields(), Enumerable.Range(0, 2000).Select(i =>
                new[] { i.ToString(), "DB", "U", (i % 127).ToString(), "1" }).ToArray());
            var request = new PivotRequest { Rows = new[] { 0, 1 }, Columns = new[] { 3 }, IncludeSubtotals = true };
            try { PivotEngine.Build(source, request, CancellationToken.None); }
            catch (InvalidOperationException ex) when (ex.Message.Contains("too large")) { return; }
            throw new InvalidOperationException("Hierarchy expansion bypassed the result cell limit");
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }
    }
}
