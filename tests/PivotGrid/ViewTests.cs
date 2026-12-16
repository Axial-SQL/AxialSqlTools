using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class ViewTests
    {
        public static void Run()
        {
            var source = new PivotSnapshot(new[]
            {
                new PivotField(0, "Region", typeof(string)), new PivotField(1, "Database", typeof(string)),
                new PivotField(2, "Month", typeof(int)), new PivotField(3, "Cost", typeof(decimal))
            }, new[]
            {
                new[] { "East", "A", "10", "30" }, new[] { "East", "A", "1", "10" },
                new[] { "East", "A", "2", "20" }, new[] { "East", "B", "1", "-10" },
                new[] { "East", "B", "10", "10" }, new[] { "West", "C", "1", "0" },
                new[] { "West", "C", "2", "40" }, new[] { "West", "C", "10", null }
            }, true);
            var request = new PivotRequest
            {
                Rows = new[] { 0, 1 }, Columns = new[] { 2 }, IncludeSubtotals = true,
                Measures = new[] { new PivotMeasure { Aggregation = PivotAggregation.Sum, Value = 3 }, new PivotMeasure() }
            };
            var result = PivotEngine.Build(source, request, CancellationToken.None);
            PivotView Project(PivotCalculation mode) => new PivotView(result, source, request, mode, -1, null, CancellationToken.None);

            // Two labels, then sum and count for each of 1, 2, 10 and the total.
            var row = Project(PivotCalculation.PercentRow);
            int total = row.TotalIndex;
            Check(total == 5 && row.Tree && row.LabelCount == 1 && row.FirstMeasure == 2, "Unexpected shape");
            Check(Equals(row.Value(0, 6), 40m / 60m) && Equals(row.Value(0, 7), 2m / 5m), "Subtotal denominators");
            Check(Equals(row.Value(1, 6), .5m) && Equals(row.Value(total, 8), 1m), "Row share");
            Check(row.Value(2, 2) == DBNull.Value && row.Value(4, 6) == DBNull.Value, "Zero or missing amount");

            var column = Project(PivotCalculation.PercentColumn);
            Check(Equals(column.Value(0, 4), 20m / 60m) && Equals(column.Value(2, 7), 1m / 3m), "Column share");
            Check(column.Value(total, 2) == DBNull.Value && Equals(column.Value(total, 5), 1m), "Zero-sum column");
            var grand = Project(PivotCalculation.PercentGrand);
            Check(Equals(grand.Value(1, 4), .2m) && Equals(grand.Value(0, 9), 5m / 8m), "Grand share");
            Check(grand.Scale(2, 2) == -1 && grand.Scale(0, 6) == 0 && grand.Scale(total, 8) == 0, "Bar scale");

            var running = Project(PivotCalculation.Running);
            Check(Equals(running.Value(1, 6), 60m) && Convert.ToInt32(running.Value(1, 7)) == 3, "Running stride");
            Check(Equals(running.Value(2, 4), -10m) && Equals(running.Value(2, 6), 0m) &&
                Equals(running.Value(total, 8), 100m), "Running gaps or double counted total");
            var change = Project(PivotCalculation.Change);
            Check(change.Value(1, 2) == DBNull.Value && change.Value(1, 8) == DBNull.Value &&
                change.Value(2, 6) == DBNull.Value && Equals(change.Value(1, 4), 10m) &&
                Equals(change.Value(0, 5), -1m), "Change vs previous group");
            var growth = Project(PivotCalculation.PercentChange);
            Check(growth.Value(4, 4) == DBNull.Value && Equals(growth.Value(1, 6), .5m) &&
                Equals(growth.Value(total, 5), -1m / 3m), "Percent change");
            Check(Equals(result.Table.Rows[1][6], 30m), "Projection changed raw values");

            var order = row.Sort(4, ListSortDirection.Descending, CancellationToken.None);
            Check(order.SequenceEqual(new[] { 3, 4, 0, 1, 2 }), "Sort by projected values must preserve siblings");
            var visible = row.Visible(order, new HashSet<int> { 3 }).ToArray();
            Check(visible.SequenceEqual(new[] { 3, 0, 1, 2 }), "Collapse hid the wrong groups");
            var exported = row.ExportRows(visible, new[] { 0, 1, 6, 4 }, CancellationToken.None).ToArray();
            Check(exported.Length == 5 && exported[0].Subtotal && exported[2].OutlineLevel == 1 &&
                Equals(exported[2].Cells[2], .5m) && exported[4].GrandTotal, "Export order, totals or outline");
            Check(row.SelectionFilters(3, 4).Select(f => f.Values.Single()).SequenceEqual(new[] { "West", "2" }) &&
                row.SelectionFilters(total, 4).Single().Field == 2 && row.SelectionFilters(total, 8).Length == 0,
                "Keep only must honor group prefixes and totals");
            var average = request.Copy();
            average.Measures[0].Aggregation = PivotAggregation.Average;
            Check(!PivotView.Supports(result, average, PivotCalculation.Running), "Running average is not additive");
            var single = new PivotRequest();
            var ungrouped = new PivotView(PivotEngine.Build(source, single, CancellationToken.None), source, single,
                PivotCalculation.Values, -1, null, CancellationToken.None);
            Check(ungrouped.ExportRows(ungrouped.Order, new[] { 0, 1 }, CancellationToken.None).Single().GrandTotal &&
                !PivotView.Supports(ungrouped.Result, single, PivotCalculation.Change), "Ungrouped totals or comparison");
            try
            {
                new PivotView(result, source, request, PivotCalculation.Values, -1, null, new CancellationToken(true));
                throw new InvalidOperationException("Projection ignored cancellation");
            }
            catch (OperationCanceledException) { }

            CheckSavedSelections(source.Fields);
        }

        private static void CheckSavedSelections(PivotField[] fields)
        {
            SettingsFileStore.Reset();
            var source = new PivotSnapshot(fields, new[]
            {
                new[] { "Grand total", null, "1", "1" }, new[] { "Grand total", "NULL", "1", "2" }
            }, true);
            var request = new PivotRequest { Rows = new[] { 0, 1 }, IncludeSubtotals = true };
            var result = PivotEngine.Build(source, request, CancellationToken.None);
            var view = new PivotView(result, source, request, PivotCalculation.Values, -1, null, CancellationToken.None);
            foreach (int index in new[] { 1, 2 })
            {
                request.Filters = view.SelectionFilters(index, 2);
                Check(PivotEngine.Build(source, request, CancellationToken.None).MatchedRows == 1, "NULL identity");
            }
            Check(PivotLayoutStore.SaveLast(source, request) && PivotLayoutStore.GetLast(source).Filters.Length == 0 &&
                !SettingsFileStore.Values["PivotGridLayouts"].Contains("Grand total"), "Remembered layout stored cell data");
            Check(PivotLayoutStore.SaveNamed(source, "Example", request) && request.Filters.Length == 2 &&
                PivotPresentation.RequestsEqual(request, PivotLayoutStore.GetLayouts(source).Single().Request), "Named layout");
            var fallback = new PivotSnapshot(fields, source.Rows);
            Check(PivotLayoutStore.GetLast(fallback) == null && PivotLayoutStore.GetLayouts(fallback).Count == 0,
                "Typed filters leaked into a display-text snapshot");
            SettingsFileStore.Reset();
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }
    }
}
