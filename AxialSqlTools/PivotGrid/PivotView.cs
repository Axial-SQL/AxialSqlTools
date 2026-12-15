using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal enum PivotCalculation
    {
        Values, PercentRow, PercentColumn, PercentGrand, Running, Change, PercentChange
    }

    // A view projects a finished result without changing its values or rerunning the
    // aggregation. All indexes refer to the engine table, even after sort and collapse.
    internal sealed class PivotView
    {
        public PivotResult Result { get; }
        public PivotRequest Request { get; }
        public PivotSnapshot Source { get; }
        public PivotCalculation Calculation { get; }
        public bool Percent => Calculation == PivotCalculation.PercentRow || Calculation == PivotCalculation.PercentColumn ||
            Calculation == PivotCalculation.PercentGrand || Calculation == PivotCalculation.PercentChange;
        public bool Tree => Request.IncludeSubtotals && Request.Rows.Length > 1;
        public int TotalIndex => Result.Table.Rows.Count - 1;
        public int LabelCount => Tree ? 1 : Result.RowColumnCount;
        public int FirstMeasure => Result.RowColumnCount;
        public int Width => Result.Table.Columns.Count;
        public int[] Order { get; }
        public int InitialSort { get; }
        public string[] Captions { get; }
        private readonly object[][] projected;
        private readonly decimal[] magnitudes;

        public PivotView(PivotResult result, PivotSnapshot source, PivotRequest request,
            PivotCalculation calculation, int sortColumn, ListSortDirection? sortDirection, CancellationToken token)
        {
            Result = result;
            Request = request.Copy();
            Source = source;
            Calculation = calculation;
            InitialSort = sortColumn;
            token.ThrowIfCancellationRequested();
            if (!Supports(result, request, calculation))
                throw new InvalidOperationException(Requirements(calculation));

            string prefix = calculation == PivotCalculation.Values ? "" : Name(calculation) + " | ";
            Captions = Result.Table.Columns.Cast<DataColumn>()
                .Select(c => (c.Ordinal < FirstMeasure ? "" : prefix) + c.Caption).ToArray();
            magnitudes = new decimal[Width];
            // Keep one set of raw values. Only calculated views allocate a projection.
            if (calculation != PivotCalculation.Values) projected = new object[TotalIndex + 1][];
            for (int row = 0; row <= TotalIndex; row++)
            {
                token.ThrowIfCancellationRequested();
                bool leaf = row != TotalIndex && !result.IsSubtotal(row);
                if (projected != null) projected[row] = new object[Width - FirstMeasure];
                for (int col = FirstMeasure; col < Width; col++)
                {
                    object item = result.Table.Rows[row][col];
                    if (projected != null)
                    {
                        item = Calculate(row, col, item);
                        projected[row][col - FirstMeasure] = item;
                    }
                    if (leaf && item != DBNull.Value && item != null)
                        magnitudes[col] = Math.Max(magnitudes[col], Math.Abs(Number(item)));
                }
            }
            Order = Sort(sortColumn, sortDirection, token);
        }

        public static bool Supports(PivotResult result, PivotRequest request, PivotCalculation mode)
        {
            if (mode < PivotCalculation.Running) return true;
            if (result.Table.Columns.Count - result.RowColumnCount < 3 * request.Measures.Length) return false;
            return mode != PivotCalculation.Running || request.Measures.All(m =>
                m.Aggregation == PivotAggregation.CountRows || m.Aggregation == PivotAggregation.CountValues ||
                m.Aggregation == PivotAggregation.Sum);
        }

        internal static string Requirements(PivotCalculation mode) => mode == PivotCalculation.Running
            ? "Use at least two column groups and only sums, row counts or non-null counts."
            : "Add at least two column groups to compare successive values.";

        public static string Name(PivotCalculation calculation)
        {
            switch (calculation)
            {
                case PivotCalculation.PercentRow: return "% of row total";
                case PivotCalculation.PercentColumn: return "% of column total";
                case PivotCalculation.PercentGrand: return "% of grand total";
                case PivotCalculation.Running: return "Running total";
                case PivotCalculation.Change: return "Change vs previous";
                case PivotCalculation.PercentChange: return "% change vs previous";
                default: return "Values";
            }
        }

        public object Value(int row, int col) => projected == null || col < FirstMeasure
            ? Result.Table.Rows[row][col] : projected[row][col - FirstMeasure];

        public double Scale(int row, int col) => magnitudes[col] == 0 || row == TotalIndex ||
            Result.IsSubtotal(row) || Value(row, col) == DBNull.Value
                ? 0 : (double)(Number(Value(row, col)) / magnitudes[col]);

        private static decimal Number(object item) => Convert.ToDecimal(item, CultureInfo.InvariantCulture);
        private static object Ratio(decimal numerator, object denominator)
        {
            if (denominator == null || denominator == DBNull.Value || Number(denominator) == 0) return DBNull.Value;
            return numerator / Number(denominator);
        }

        private object Calculate(int row, int col, object raw)
        {
            int stride = Request.Measures.Length;
            int total = Width - stride + (col - FirstMeasure) % stride;
            int previous = col - stride;
            var data = Result.Table.Rows;
            if (Calculation == PivotCalculation.Running)
            {
                // Missing intersections do not reset an existing running total.
                if (previous < FirstMeasure || col == total) return raw;
                var prior = Value(row, previous);
                if (raw == DBNull.Value) return prior;
                return prior == DBNull.Value ? raw : Number(prior) + Number(raw);
            }
            if (raw == null || raw == DBNull.Value) return DBNull.Value;
            decimal value = Number(raw);
            switch (Calculation)
            {
                case PivotCalculation.PercentRow: return Ratio(value, data[row][total]);
                case PivotCalculation.PercentColumn: return Ratio(value, data[TotalIndex][col]);
                case PivotCalculation.PercentGrand: return Ratio(value, data[TotalIndex][total]);
                default:
                    // A total has no preceding peer. Never compare two different measures.
                    if (previous < FirstMeasure || col == total || data[row][previous] == DBNull.Value)
                        return DBNull.Value;
                    var before = Number(data[row][previous]);
                    decimal delta = value - before;
                    return Calculation == PivotCalculation.Change ? (object)delta : Ratio(delta, before);
            }
        }

        public int[] Sort(int col, ListSortDirection? direction, CancellationToken token) =>
            PivotPresentation.Order(Result, Source, Request, col, direction, Value, token);

        public IEnumerable<int> Visible(int[] order, ISet<int> collapsed)
        {
            int hiddenBelow = int.MaxValue;
            foreach (int row in order)
            {
                int depth = Result.RowDepth(row);
                if (depth > hiddenBelow) continue;
                hiddenBelow = collapsed.Contains(row) ? depth : int.MaxValue;
                yield return row;
            }
        }

        // Keep the entire selected intersection, or the prefix down to a row label.
        // In filters preserve case, true NULL and numeric-looking text keys exactly.
        public PivotFilter[] SelectionFilters(int row, int column)
        {
            var filters = new List<PivotFilter>();
            void Add(int[] fields, object[] keys, int length)
            {
                if (keys == null) return;
                for (int i = 0; i < Math.Min(keys.Length, length); i++)
                    filters.Add(new PivotFilter
                    {
                        Field = fields[i], Operator = PivotFilterOperator.In,
                        Values = new[] { keys[i] == DBNull.Value ? null : (string)keys[i] }
                    });
            }
            Add(Request.Rows, Result.GetRowKey(row), Tree || column >= FirstMeasure ? Result.RowDepth(row) : column + 1);
            if (column >= FirstMeasure) Add(Request.Columns, Result.GetColumnKey(column), Request.Columns.Length);
            return filters.ToArray();
        }

        public IEnumerable<PivotExportRow> ExportRows(int[] visible, int[] columns, CancellationToken token)
        {
            foreach (int row in visible.Concat(new[] { TotalIndex }))
            {
                token.ThrowIfCancellationRequested();
                var cells = columns.Select(col => Value(row, col)).ToArray();
                yield return new PivotExportRow(cells, Tree ? Math.Max(0, Result.RowDepth(row) - 1) : 0,
                    Result.IsSubtotal(row), row == TotalIndex);
            }
        }
    }
}
