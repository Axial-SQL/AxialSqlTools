using NReco.PivotData;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal sealed class PivotField
    {
        public int Index { get; }
        public string Key => "f" + Index.ToString(CultureInfo.InvariantCulture);
        public string Name { get; }
        public Type DataType { get; }
        public string Label { get; }
        public bool IsNumeric { get; }

        public PivotField(int index, string name, Type type)
        {
            Index = index;
            Name = name ?? "";
            DataType = type ?? typeof(string);
            // Ordinals keep duplicate and unnamed SQL columns unambiguous in the selectors.
            Label = (index < 0 ? "" : (index + 1) + ": ") + (string.IsNullOrEmpty(name) ? "(No column name)" : name);
            IsNumeric = type == typeof(byte) || type == typeof(short) || type == typeof(int) ||
                type == typeof(long) || type == typeof(decimal) || type == typeof(float) || type == typeof(double);
        }
    }

    internal sealed class PivotSnapshot
    {
        public PivotField[] Fields { get; }
        public string[][] Rows { get; }
        public bool HasTypedValues { get; }
        public PivotSnapshot(PivotField[] fields, string[][] rows, bool hasTypedValues = false)
        {
            Fields = fields;
            Rows = rows;
            HasTypedValues = hasTypedValues;
        }
    }

    internal enum PivotAggregation { CountRows, CountValues, DistinctCount, Sum, Average, Minimum, Maximum }

    internal sealed class PivotMeasure
    {
        public int Value { get; set; } = -1;
        public PivotAggregation Aggregation { get; set; }

        public PivotMeasure Copy() => new PivotMeasure { Value = Value, Aggregation = Aggregation };

        public string GetLabel(PivotSnapshot source)
        {
            if (Aggregation == PivotAggregation.CountRows) return "Count rows";
            var field = source.Fields[Value];
            string name = string.IsNullOrEmpty(field.Name) ? field.Label : field.Name;
            if (source.Fields.Count(f => string.Equals(f.Name, field.Name, StringComparison.OrdinalIgnoreCase)) > 1)
                name = field.Label;
            string operation;
            switch (Aggregation)
            {
                case PivotAggregation.CountValues: operation = "Count values"; break;
                case PivotAggregation.DistinctCount: operation = "Distinct count"; break;
                case PivotAggregation.Sum: operation = "Sum"; break;
                case PivotAggregation.Average: operation = "Average"; break;
                case PivotAggregation.Minimum: operation = "Minimum"; break;
                case PivotAggregation.Maximum: operation = "Maximum"; break;
                default: throw new InvalidOperationException("Choose a valid aggregation.");
            }
            return operation + "(" + name + ")";
        }
    }

    internal enum PivotFilterOperator
    {
        Contains, Equals, NotEquals, In, IsNull, IsNotNull,
        GreaterThan, GreaterThanOrEqual, LessThan, LessThanOrEqual
    }

    internal sealed class PivotFilter
    {
        public int Field { get; set; }
        public PivotFilterOperator Operator { get; set; }
        public string Text { get; set; } = "";
        public string[] Values { get; set; } = new string[0];

        public PivotFilter Copy() => new PivotFilter
        {
            Field = Field, Operator = Operator, Text = Text,
            Values = Values == null ? null : (string[])Values.Clone()
        };
    }

    internal sealed class PivotRequest
    {
        public int[] Rows { get; set; } = new int[0];
        public int[] Columns { get; set; } = new int[0];
        public PivotMeasure[] Measures { get; set; } = new[] { new PivotMeasure() };
        public bool IncludeSubtotals { get; set; }
        public bool NullTextIsNull { get; set; } = true;
        public PivotFilter[] Filters { get; set; } = new PivotFilter[0];

        internal PivotRequest Copy() => new PivotRequest
        {
            Rows = Rows == null ? null : (int[])Rows.Clone(),
            Columns = Columns == null ? null : (int[])Columns.Clone(),
            Measures = Measures?.Select(m => m?.Copy()).ToArray(),
            IncludeSubtotals = IncludeSubtotals,
            NullTextIsNull = NullTextIsNull,
            Filters = Filters?.Select(f => f?.Copy()).ToArray()
        };
    }

    internal sealed class PivotResult
    {
        public DataTable Table { get; }
        public int MatchedRows { get; }
        public int RowColumnCount => Math.Max(1, request.Rows.Length);
        private readonly PivotSnapshot source;
        private readonly PivotRequest request;
        private readonly IReadOnlyList<PivotAxisRow> rows;
        private readonly ValueKey[] columnKeys;
        private readonly int[] filteredIndexes;

        internal PivotResult(DataTable table, PivotSnapshot source, PivotRequest request,
            IReadOnlyList<PivotAxisRow> rows, ValueKey[] columnKeys, int[] filteredIndexes)
        {
            Table = table;
            this.source = source;
            this.request = request;
            this.rows = rows;
            this.columnKeys = columnKeys;
            this.filteredIndexes = filteredIndexes;
            MatchedRows = filteredIndexes?.Length ?? source.Rows.Length;
        }

        // Use the immutable engine order even after a UI sort or collapse.
        public int RowDepth(int row) => row >= 0 && row < rows.Count ? rows[row].Depth : 0;
        public int ParentRow(int row) => row >= 0 && row < rows.Count ? rows[row].Parent : -1;
        public bool IsSubtotal(int row) => row >= 0 && row < rows.Count && rows[row].Depth < request.Rows.Length;

        public object[] GetRowKey(int row)
        {
            int depth = RowDepth(row);
            if (depth == 0) return null;
            var result = new object[depth];
            Array.Copy(rows[row].Key.DimKeys, result, depth);
            return result;
        }

        public object[] GetColumnKey(int column)
        {
            if (column < RowColumnCount) return null;
            int group = (column - RowColumnCount) / request.Measures.Length;
            return group < columnKeys.Length ? (object[])columnKeys[group].DimKeys.Clone() : null;
        }

        public bool CanDrillDown(int row, int column) => row >= 0 && row < Table.Rows.Count &&
            column >= RowColumnCount && column < Table.Columns.Count;

        public bool IsTotalColumn(int column) => request.Columns.Length > 0 &&
            column >= RowColumnCount + columnKeys.Length * request.Measures.Length && column < Table.Columns.Count;

        public PivotDetails GetUnderlyingRows(int row, int column, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            if (!CanDrillDown(row, column)) throw new ArgumentOutOfRangeException(nameof(column), "Select a value or total cell.");
            var rowKey = GetRowKey(row);
            var columnKey = GetColumnKey(column);
            var indexes = new List<int>();
            bool Matches(string[] record, int[] fields, object[] key)
            {
                if (key == null) return true; // Totals remove the corresponding axis restriction.
                for (int i = 0; i < key.Length; i++)
                    if (!Equals(PivotEngine.ReadValue(source, request, record, fields[i]), key[i])) return false;
                return true;
            }
            // Keep original source row numbers without re-parsing every filter
            // when the user inspects cells in the same result.
            for (int i = 0; i < MatchedRows; i++)
            {
                cancellation.ThrowIfCancellationRequested();
                int sourceIndex = filteredIndexes == null ? i : filteredIndexes[i];
                var record = source.Rows[sourceIndex];
                if (Matches(record, request.Rows, rowKey) && Matches(record, request.Columns, columnKey))
                    indexes.Add(sourceIndex);
            }
            var labels = new List<string>();
            void Describe(int[] fields, object[] key)
            {
                if (key == null) return;
                for (int i = 0; i < key.Length; i++)
                    labels.Add(source.Fields[fields[i]].Label + " = " + PivotEngine.Label(key[i]));
            }
            Describe(request.Rows, rowKey);
            Describe(request.Columns, columnKey);
            if (labels.Count == 0) labels.Add("All groups");
            foreach (var filter in request.Filters)
                labels.Add("Filter: " + PivotEngine.DescribeFilter(source, filter));
            labels.Add(request.Measures[(column - RowColumnCount) % request.Measures.Length].GetLabel(source));
            return new PivotDetails(source, indexes.ToArray(), string.Join(" | ", labels));
        }
    }

    internal sealed partial class PivotDetails
    {
        private readonly PivotSnapshot source;
        private readonly int[] indexes;
        public string Description { get; }
        public int Count => indexes.Length;
        public int PageSize => Math.Max(1, Math.Min(200, 50000 / (source.Fields.Length + 1)));
        public int PageCount => Math.Max(1, (Count + PageSize - 1) / PageSize);
        public PivotDetails(PivotSnapshot source, int[] indexes, string description)
        { this.source = source; this.indexes = indexes; Description = description; }

        public DataTable GetPage(int page)
        {
            if (page < 0 || page >= PageCount) throw new ArgumentOutOfRangeException(nameof(page));
            var table = new DataTable { Locale = CultureInfo.InvariantCulture };
            table.Columns.Add(new DataColumn("sourceRow", typeof(int)) { Caption = "Source row" });
            foreach (var field in source.Fields)
                table.Columns.Add(new DataColumn(field.Key, typeof(string)) { Caption = field.Label });
            int end = Math.Min(Count, (page + 1) * PageSize);
            for (int i = page * PageSize; i < end; i++)
            {
                var record = table.NewRow();
                record[0] = indexes[i] + 1;
                for (int field = 0; field < source.Fields.Length; field++)
                    record[field + 1] = (object)source.Rows[indexes[i]][field] ?? DBNull.Value;
                table.Rows.Add(record);
            }
            return table;
        }
    }

    internal static class PivotEngine
    {
        internal const int MaxColumns = 200;
        internal const int MaxCells = 500000;
        internal const int MaxGroups = 100000;

        internal static bool RequiresNumber(PivotAggregation aggregation) => aggregation >= PivotAggregation.Sum;

        public static void Validate(PivotSnapshot source, PivotRequest request)
        {
            if (source == null || source.Fields == null || source.Rows == null || source.Fields.Length == 0)
                throw new InvalidOperationException("Capture a result grid before building a pivot.");
            if (request == null || request.Rows == null || request.Columns == null ||
                request.Measures == null || request.Filters == null)
                throw new InvalidOperationException("The pivot layout is incomplete. Reset the layout and try again.");
            var dimensions = request.Rows.Concat(request.Columns).ToArray();
            if (dimensions.Distinct().Count() != dimensions.Length)
                throw new InvalidOperationException("Choose different fields for Rows and Columns.");
            if (dimensions.Length > 6)
                throw new InvalidOperationException("Choose up to six grouping fields in total.");
            if (dimensions.Any(i => i < 0 || i >= source.Fields.Length))
                throw new InvalidOperationException("Select valid grid fields.");
            if (request.Measures.Length == 0)
                throw new InvalidOperationException("Add at least one value, such as Count rows.");
            if (request.Measures.Length + Math.Max(1, request.Rows.Length) > MaxColumns)
                throw new InvalidOperationException("Choose fewer values. A pivot can display at most 200 columns.");
            foreach (var measure in request.Measures)
            {
                if (measure == null || !Enum.IsDefined(typeof(PivotAggregation), measure.Aggregation))
                    throw new InvalidOperationException("Choose a valid aggregation for every value.");
                if (measure.Aggregation == PivotAggregation.CountRows) continue;
                if (measure.Value < 0 || measure.Value >= source.Fields.Length)
                    throw new InvalidOperationException("Choose a field for every value.");
                if (RequiresNumber(measure.Aggregation) && !source.Fields[measure.Value].IsNumeric)
                    throw new InvalidOperationException(measure.GetLabel(source) + " requires a numeric field.");
            }
            // Parse criteria before any source rows are read, including when the result is empty.
            CreateFilterMatcher(source, request, validateOnly: true);
        }

        public static PivotResult Build(PivotSnapshot source, PivotRequest request, CancellationToken cancellation)
        {
            cancellation.ThrowIfCancellationRequested();
            // Keep calculation and drill-down tied to a deep copy of the applied configuration.
            request = request?.Copy();
            Validate(source, request);
            var rowFields = request.Rows.Select(i => source.Fields[i].Key).ToArray();
            var columnFields = request.Columns.Select(i => source.Fields[i].Key).ToArray();
            var dimensions = rowFields.Concat(columnFields).ToArray();
            var fieldIndexes = request.Rows.Concat(request.Columns).ToDictionary(i => source.Fields[i].Key);
            var matchesFilter = CreateFilterMatcher(source, request);
            var filteredIndexes = request.Filters.Length == 0 ? null : new List<int>();

            // One cube keeps every measure on the same row and column identities.
            // Cache decimal conversions for this row only. Counts, distinct counts and
            // dimensions must still read the original strings, including leading zeros.
            var factories = new List<IAggregatorFactory>();
            var measures = new Dictionary<string, PivotMeasure>();
            var numericFields = new Dictionary<int, int>();
            var measureSlots = new int[request.Measures.Length];
            // Repeating a measure must not allocate another distinct-value set.
            var slots = new Dictionary<Tuple<PivotAggregation, int>, int>();
            for (int i = 0; i < request.Measures.Length; i++)
            {
                var measure = request.Measures[i];
                var identity = Tuple.Create(measure.Aggregation, measure.Value);
                if (!slots.TryGetValue(identity, out int slot))
                {
                    slot = slots.Count;
                    slots.Add(identity, slot);
                    string key = "m" + i.ToString(CultureInfo.InvariantCulture);
                    measures.Add(key, measure);
                    factories.Add(CreateFactory(measure.Aggregation, key));
                    if (RequiresNumber(measure.Aggregation) && !numericFields.ContainsKey(measure.Value))
                        numericFields.Add(measure.Value, numericFields.Count);
                }
                measureSlots[i] = slot;
            }
            var numbers = new object[numericFields.Count];
            var cube = new NReco.PivotData.PivotData(dimensions, new CompositeAggregatorFactory(factories.ToArray()), true)
                { LazyAdd = false };

            IEnumerable<string[]> ReadRows()
            {
                int groupCount = 0;
                var columns = new HashSet<ValueKey>();
                for (int i = 0; i < source.Rows.Length; i++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    var row = source.Rows[i];
                    if (filteredIndexes != null)
                    {
                        if (!matchesFilter(row)) continue;
                        filteredIndexes.Add(i);
                    }
                    if (numbers.Length != 0) Array.Clear(numbers, 0, numbers.Length);
                    yield return row;
                    if (cube.Count == groupCount) continue;
                    groupCount = cube.Count;
                    if ((long)groupCount * request.Measures.Length > MaxGroups)
                        throw new InvalidOperationException("The pivot has too many groups and values. Add filters, remove values, or choose fields with fewer distinct values.");
                    // Reject overly wide grids before sorting their typed column keys.
                    // Only new cube groups can introduce another column.
                    if (request.Columns.Length != 0)
                    {
                        var values = new object[request.Columns.Length];
                        for (int c = 0; c < values.Length; c++) values[c] = ReadValue(source, request, row, request.Columns[c]);
                        if (columns.Add(new ValueKey(values))) CheckOutputSize(request, 0, columns.Count);
                    }
                }
            }

            object ReadCell(object record, string key)
            {
                var row = (string[])record;
                if (key[0] == 'f') return ReadValue(source, request, row, fieldIndexes[key]);
                var measure = measures[key];
                if (!RequiresNumber(measure.Aggregation)) return ReadValue(source, request, row, measure.Value);
                int slot = numericFields[measure.Value];
                if (numbers[slot] == null) numbers[slot] = ReadMeasure(source, request, row, measure);
                return numbers[slot];
            }

            cube.ProcessData(ReadRows(), ReadCell);
            cancellation.ThrowIfCancellationRequested();
            // Running totals and changes follow the typed column sequence, e.g. 1, 2, 10.
            var columnOrder = PivotHierarchy.KeyOrder(request.Columns.Select(i => source.Fields[i]).ToArray());
            var pivot = new PivotTable(rowFields, columnFields, cube, PivotHierarchy.KeyOrder(), columnOrder);
            CheckOutputSize(request, pivot.RowKeys.Length, pivot.ColumnKeys.Length);
            var rows = new List<PivotAxisRow>(pivot.RowKeys.Length);
            foreach (var row in PivotHierarchy.Enumerate(pivot.RowKeys, request.IncludeSubtotals))
            {
                cancellation.ThrowIfCancellationRequested();
                rows.Add(row);
                CheckOutputSize(request, rows.Count, pivot.ColumnKeys.Length);
            }

            var table = new DataTable { Locale = CultureInfo.InvariantCulture };
            void AddColumn(string caption) => table.Columns.Add(new DataColumn("c" + table.Columns.Count, typeof(object)) { Caption = caption });
            if (request.Rows.Length == 0) AddColumn("Rows");
            else foreach (var i in request.Rows) AddColumn(source.Fields[i].Label);
            var measureLabels = request.Measures.Select(m => m.GetLabel(source)).ToArray();
            foreach (var key in pivot.ColumnKeys)
            {
                string groupLabel = string.Join(" | ", key.DimKeys.Select((value, i) =>
                    source.Fields[request.Columns[i]].Label + " = " + Label(value)));
                foreach (var label in measureLabels) AddColumn(groupLabel + " | " + label);
            }
            foreach (var label in measureLabels)
                AddColumn((request.Columns.Length == 0 ? "" : "Grand total | ") + label);

            void AddRow(PivotAxisRow row)
            {
                cancellation.ThrowIfCancellationRequested();
                var cells = new object[table.Columns.Count];
                int offset = Math.Max(1, request.Rows.Length);
                if (row == null) cells[0] = "Grand total";
                else Array.Copy(row.Key.DimKeys, cells, row.Depth);
                for (int i = row?.Depth ?? 1; i < offset; i++) cells[i] = "";

                // Partial keys use NReco's totals cache, so a subtotal never sums
                // displayed averages or counts a distinct item more than once.
                int outputColumn = offset;
                for (int column = 0; column <= pivot.ColumnKeys.Length; column++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    var columnKey = column < pivot.ColumnKeys.Length ? pivot.ColumnKeys[column] : null;
                    var values = (CompositeAggregator)pivot.GetValue(row?.Key, columnKey);
                    foreach (int slot in measureSlots) cells[outputColumn++] = values.Aggregators[slot].Value;
                }
                table.Rows.Add(cells);
            }
            foreach (var row in rows) AddRow(row);
            AddRow(null);
            cancellation.ThrowIfCancellationRequested();
            return new PivotResult(table, source, request, rows, pivot.ColumnKeys, filteredIndexes?.ToArray());
        }

        private static void CheckOutputSize(PivotRequest request, int rowGroups, int columnGroups)
        {
            long columns = Math.Max(1, request.Rows.Length) + (long)request.Measures.Length *
                (request.Columns.Length == 0 ? 1 : columnGroups + 1);
            long rows = request.Rows.Length == 0 ? 1 : (long)rowGroups + 1;
            if (columns > MaxColumns || rows * columns > MaxCells)
                throw new InvalidOperationException("The pivot is too large. Add filters, remove values, or choose fields with fewer distinct values.");
        }

        internal static object ReadValue(PivotSnapshot source, PivotRequest request, string[] row, int index)
        {
            var text = row[index];
            return NormalizeNull(source, source.Fields[index], request.NullTextIsNull, text) ?? (object)DBNull.Value;
        }

        // Typed snapshots already distinguish a null reference from the literal
        // string "NULL". Only displayed grid text needs this heuristic.
        internal static string NormalizeNull(PivotSnapshot source, PivotField field, bool nullTextIsNull, string text) =>
            !source.HasTypedValues && (nullTextIsNull || field.IsNumeric) && text == "NULL" ? null : text;

        private static object ReadMeasure(PivotSnapshot source, PivotRequest request, string[] row, PivotMeasure measure)
        {
            var value = ReadValue(source, request, row, measure.Value);
            if (value == DBNull.Value || !RequiresNumber(measure.Aggregation)) return value;
            decimal number;
            // Fail explicitly instead of letting NReco silently ignore unsupported numeric values.
            if (!TryParseDecimalExact((string)value, out number) || number == decimal.MinValue)
                throw new InvalidOperationException("A value in " + source.Fields[measure.Value].Label +
                    " cannot be aggregated as a decimal. Cast or round this column in SQL first.");
            return number;
        }

        internal static Func<string[], bool> CreateFilterMatcher(PivotSnapshot source, PivotRequest request, bool validateOnly = false)
        {
            var predicates = new List<Func<string[], bool>>();
            foreach (var filter in request.Filters)
            {
                if (filter == null || filter.Field < 0 || filter.Field >= source.Fields.Length)
                    throw new InvalidOperationException("Choose a valid field for every filter.");
                if (!Enum.IsDefined(typeof(PivotFilterOperator), filter.Operator))
                    throw new InvalidOperationException("Choose a valid filter operator.");
                int index = filter.Field;
                var field = source.Fields[index];
                Func<string[], string> read = row => NormalizeNull(source, field, request.NullTextIsNull, row[index]);
                if (filter.Operator == PivotFilterOperator.IsNull)
                {
                    predicates.Add(row => read(row) == null);
                    continue;
                }
                if (filter.Operator == PivotFilterOperator.IsNotNull)
                {
                    predicates.Add(row => read(row) != null);
                    continue;
                }
                if (filter.Operator == PivotFilterOperator.In)
                {
                    if (filter.Values == null || filter.Values.Length == 0)
                        throw new InvalidOperationException("Choose values for the " + field.Label + " filter.");
                    // The builder validates on every edit. Construct the potentially large
                    // set only during the background build.
                    if (validateOnly) continue;
                    // Selected values identify the exact displayed groups, including case and null.
                    var selected = new HashSet<string>(filter.Values.Select(v => NormalizeNull(source, field, request.NullTextIsNull, v)), StringComparer.Ordinal);
                    predicates.Add(row => selected.Contains(read(row)));
                    continue;
                }
                if (filter.Operator == PivotFilterOperator.Contains)
                {
                    string term = filter.Text ?? "";
                    predicates.Add(row => read(row)?.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0);
                    continue;
                }

                bool range = filter.Operator >= PivotFilterOperator.GreaterThan;
                if (range && !field.IsNumeric)
                    throw new InvalidOperationException("The comparison filter for " + field.Label + " requires a numeric field.");
                string criterion = NormalizeNull(source, field, request.NullTextIsNull, filter.Text);
                if (criterion == null)
                {
                    if (range) throw new InvalidOperationException("Enter a number for the " + field.Label + " filter.");
                    bool equalsNull = filter.Operator == PivotFilterOperator.Equals;
                    predicates.Add(row => (read(row) == null) == equalsNull);
                    continue;
                }

                var comparisonOperator = filter.Operator;
                if (field.IsNumeric)
                {
                    decimal criterionNumber;
                    if (!TryParseDecimalExact(criterion, out criterionNumber))
                        throw new InvalidOperationException("Enter a number within decimal precision for the " + field.Label + " filter, using a period for decimals.");
                    predicates.Add(row =>
                    {
                        string value = read(row);
                        if (value == null) return false;
                        decimal number;
                        if (!TryParseDecimalExact(value, out number))
                            throw new InvalidOperationException("A value in " + field.Label + " cannot be compared as a decimal. Cast or round this column in SQL first.");
                        return Compare(number.CompareTo(criterionNumber), comparisonOperator);
                    });
                }
                else
                {
                    predicates.Add(row =>
                    {
                        string value = read(row);
                        return value != null && Compare(StringComparer.OrdinalIgnoreCase.Compare(value, criterion), comparisonOperator);
                    });
                }
            }
            return row =>
            {
                foreach (var predicate in predicates)
                    if (!predicate(row)) return false;
                return true;
            };
        }

        private static bool Compare(int comparison, PivotFilterOperator operation)
        {
            switch (operation)
            {
                case PivotFilterOperator.Equals: return comparison == 0;
                case PivotFilterOperator.NotEquals: return comparison != 0;
                case PivotFilterOperator.GreaterThan: return comparison > 0;
                case PivotFilterOperator.GreaterThanOrEqual: return comparison >= 0;
                case PivotFilterOperator.LessThan: return comparison < 0;
                case PivotFilterOperator.LessThanOrEqual: return comparison <= 0;
                default: throw new InvalidOperationException("Choose a valid comparison operator.");
            }
        }

        internal static bool TryParseDecimalExact(string text, out decimal number)
        {
            if (!decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) return false;
            // TryParse can succeed after rounding SQL decimal(38,s) or underflowing to zero.
            // Compare canonical decimal text so neither filtering nor aggregation silently
            // changes the source value. Equivalent scale and exponent notation are accepted.
            string input = CanonicalNumber(text);
            return input != null && input == CanonicalNumber(number.ToString(CultureInfo.InvariantCulture));
        }

        private static string CanonicalNumber(string text)
        {
            text = text.Trim();
            bool negative = text[0] == '-';
            if (negative || text[0] == '+') text = text.Substring(1);
            int exponentOffset = text.IndexOfAny(new[] { 'e', 'E' });
            string mantissa = exponentOffset < 0 ? text : text.Substring(0, exponentOffset);
            int point = mantissa.IndexOf('.');
            int fractionDigits = point < 0 ? 0 : mantissa.Length - point - 1;
            string digits = mantissa.Replace(".", "").TrimStart('0');
            if (digits.Length == 0) return "0";
            long exponent = 0;
            if (exponentOffset >= 0 && !long.TryParse(text.Substring(exponentOffset + 1),
                NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out exponent)) return null;
            string significant = digits.TrimEnd('0');
            try { exponent = checked(exponent - fractionDigits + digits.Length - significant.Length); }
            catch (OverflowException) { return null; }
            return (negative ? "-" : "") + significant + ":" + exponent.ToString(CultureInfo.InvariantCulture);
        }

        internal static string DescribeFilter(PivotSnapshot source, PivotFilter filter)
        {
            string field = source.Fields[filter.Field].Label;
            if (filter.Operator == PivotFilterOperator.IsNull) return field + " is null";
            if (filter.Operator == PivotFilterOperator.IsNotNull) return field + " is not null";
            if (filter.Operator == PivotFilterOperator.In)
                return field + " is one of " + string.Join(", ", filter.Values.Take(10).Select(v => Label(v))) +
                    (filter.Values.Length > 10 ? " (and " + (filter.Values.Length - 10) + " more)" : "");
            string operation;
            switch (filter.Operator)
            {
                case PivotFilterOperator.Contains: operation = "contains"; break;
                case PivotFilterOperator.Equals: operation = "="; break;
                case PivotFilterOperator.NotEquals: operation = "<>"; break;
                case PivotFilterOperator.GreaterThan: operation = ">"; break;
                case PivotFilterOperator.GreaterThanOrEqual: operation = ">="; break;
                case PivotFilterOperator.LessThan: operation = "<"; break;
                case PivotFilterOperator.LessThanOrEqual: operation = "<="; break;
                default: operation = filter.Operator.ToString(); break;
            }
            return field + " " + operation + " " + Label(filter.Text);
        }

        internal static string Label(object value) => value == null || value == DBNull.Value ? "(NULL)" :
            "'" + Convert.ToString(value, CultureInfo.InvariantCulture).Replace("'", "''") + "'";

        private static IAggregatorFactory CreateFactory(PivotAggregation aggregation, string field)
        {
            switch (aggregation)
            {
                case PivotAggregation.CountRows: return new CountAggregatorFactory();
                case PivotAggregation.CountValues: return new CountAggregatorFactory(field);
                case PivotAggregation.DistinctCount: return new CountUniqueAggregatorFactory(field);
                case PivotAggregation.Sum: return new SumAggregatorFactory(field);
                case PivotAggregation.Average: return new AverageAggregatorFactory(field);
                case PivotAggregation.Minimum: return new MinAggregatorFactory(field);
                case PivotAggregation.Maximum: return new MaxAggregatorFactory(field);
                default: throw new ArgumentOutOfRangeException(nameof(aggregation));
            }
        }
    }
}
