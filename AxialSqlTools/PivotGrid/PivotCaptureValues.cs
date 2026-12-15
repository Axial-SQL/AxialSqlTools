using System;
using System.Data.SqlTypes;
using System.Globalization;

namespace AxialSqlTools.PivotGrid
{
    // Only used while copying a result. Never retain the grid or a provider object
    // in a pivot tab, and never intern result text globally in the SSMS process.
    internal sealed class PivotCaptureValues
    {
        private readonly Func<long, int, string> readText;
        private readonly Func<long, int, object> readTyped;
        private readonly bool[] scalar;
        private readonly string[] recent = new string[4096];

        internal PivotCaptureValues(PivotField[] fields, Func<long, int, string> readText,
            Func<long, int, object> readTyped)
        {
            this.readText = readText;
            this.readTyped = readTyped;
            scalar = new bool[fields.Length];
            for (int i = 0; i < fields.Length; i++)
            {
                var type = fields[i].DataType;
                scalar[i] = fields[i].IsNumeric || type == typeof(DateTime) ||
                    type == typeof(DateTimeOffset) || type == typeof(TimeSpan) || type == typeof(bool);
            }
        }

        internal string Read(int row, int column)
        {
            // Both public cell APIs use storage ordinals including the row-number
            // column. Schema rows and the captured string arrays are zero-based.
            int ordinal = column + 1;
            string text;
            if (readTyped == null) text = readText(row, ordinal);
            else if (scalar[column])
            {
                object value = readTyped(row, ordinal);
                if (IsNull(value)) return null;
                text = ScalarText(value) ?? readText(row, ordinal);
            }
            else
            {
                // Preserve the host's display limits and formatting for text, binary,
                // XML and unfamiliar types. Only the literal NULL needs disambiguation.
                text = readText(row, ordinal);
                if (text == "NULL" && IsNull(readTyped(row, ordinal))) return null;
            }

            // A bounded, per-capture cache coalesces repeated short group labels
            // without a dictionary entry per distinct value. Collisions are harmless.
            if (text == null || text.Length > 64) return text;
            int slot = text.GetHashCode() & (recent.Length - 1);
            if (recent[slot] != text) recent[slot] = text;
            return recent[slot];
        }

        private static bool IsNull(object value) =>
            value == null || value == DBNull.Value || (value is INullable sql && sql.IsNull);

        private static string ScalarText(object value)
        {
            // A SqlDecimal may carry all 38 SQL digits. Going through .Value
            // would round or overflow before the engine can check its precision.
            switch (value)
            {
                case SqlDecimal x: return x.ToString();
                case SqlMoney x: return x.Value.ToString(CultureInfo.InvariantCulture);
                case SqlByte x: return x.Value.ToString(CultureInfo.InvariantCulture);
                case SqlInt16 x: return x.Value.ToString(CultureInfo.InvariantCulture);
                case SqlInt32 x: return x.Value.ToString(CultureInfo.InvariantCulture);
                case SqlInt64 x: return x.Value.ToString(CultureInfo.InvariantCulture);
                case SqlSingle x: return x.Value.ToString("G9", CultureInfo.InvariantCulture);
                case SqlDouble x: return x.Value.ToString("G17", CultureInfo.InvariantCulture);
                case SqlBoolean x: return x.Value ? "1" : "0";
                case SqlDateTime x: return x.Value.ToString("yyyy-MM-dd HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture);
                case bool x: return x ? "1" : "0";
                case byte x: return x.ToString(CultureInfo.InvariantCulture);
                case short x: return x.ToString(CultureInfo.InvariantCulture);
                case int x: return x.ToString(CultureInfo.InvariantCulture);
                case long x: return x.ToString(CultureInfo.InvariantCulture);
                case decimal x: return x.ToString(CultureInfo.InvariantCulture);
                case float x: return x.ToString("G9", CultureInfo.InvariantCulture);
                case double x: return x.ToString("G17", CultureInfo.InvariantCulture);
                case DateTime x: return x.ToString("yyyy-MM-dd HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture);
                case DateTimeOffset x: return x.ToString("yyyy-MM-dd HH:mm:ss.FFFFFFF zzz", CultureInfo.InvariantCulture);
                case TimeSpan x: return x.ToString("c", CultureInfo.InvariantCulture);
                default: return null;
            }
        }
    }
}
