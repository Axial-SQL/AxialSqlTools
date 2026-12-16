using System;
using System.Data.SqlTypes;
using System.Globalization;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class CaptureTests
    {
        public static void Run()
        {
            var previous = CultureInfo.CurrentCulture;
            try
            {
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
                ScalarValues();
                TextAndNulls();
            }
            finally { CultureInfo.CurrentCulture = previous; }
        }

        private static void ScalarValues()
        {
            const string precise = "123456789012345678901234567890123456.78";
            var fields = new[]
            {
                new PivotField(0, "Amount", typeof(decimal)),
                new PivotField(1, "Time", typeof(DateTimeOffset)),
                new PivotField(2, "Fraction", typeof(double)),
                new PivotField(3, "Counter", typeof(long)),
                new PivotField(4, "Enabled", typeof(bool)),
                new PivotField(5, "Duration", typeof(TimeSpan)),
                new PivotField(6, "Recorded", typeof(DateTime))
            };
            var values = new object[]
            {
                SqlDecimal.Parse(precise),
                new DateTimeOffset(2026, 5, 9, 11, 15, 16, TimeSpan.FromMinutes(-210)).AddTicks(9),
                new SqlDouble(0.125), new SqlInt64(long.MaxValue), new SqlBoolean(true),
                TimeSpan.FromTicks(1), new DateTime(2023, 8, 3, 18, 12, 5).AddTicks(1200)
            };
            var capture = new PivotCaptureValues(fields, (row, col) => throw new Exception("Expected typed scalar"),
                (row, col) => row == 3 ? values[col - 1] : SqlDecimal.Null);
            Equal(precise, capture.Read(3, 0));
            Equal("2026-05-09 11:15:16.0000009 -03:30", capture.Read(3, 1));
            Equal("0.125", capture.Read(3, 2));
            Equal("9223372036854775807", capture.Read(3, 3));
            Equal("1", capture.Read(3, 4));
            Equal("00:00:00.0000001", capture.Read(3, 5));
            Equal("2023-08-03 18:12:05.00012", capture.Read(3, 6));
            Equal(null, capture.Read(4, 0));
            if (PivotEngine.TryParseDecimalExact(capture.Read(3, 0), out _))
                throw new Exception("SQL decimal precision was lost before validation.");
        }

        private static void TextAndNulls()
        {
            var fields = new[] { new PivotField(0, "Label", typeof(string)), new PivotField(1, "Bytes", typeof(byte[])) };
            var raw = new object[] { SqlString.Null, "NULL", DBNull.Value, null, "", "Redacted" };
            string Text(long row, int col) => col == 2 ? "0x1234" : row <= 3 ? "NULL" : (string)raw[row];
            var capture = new PivotCaptureValues(fields, Text,
                (row, col) => col == 1 && row <= 3 ? raw[row] : throw new Exception("Unexpected raw text or binary read"));
            var rows = new string[raw.Length][];
            for (int i = 0; i < raw.Length; i++) rows[i] = new[] { capture.Read(i, 0), capture.Read(i, 1) };
            Equal(null, rows[0][0]);
            Equal("NULL", rows[1][0]);
            Equal(null, rows[2][0]);
            Equal(null, rows[3][0]);
            Equal("", rows[4][0]);
            Equal("Redacted", rows[5][0]);
            Equal("0x1234", rows[5][1]);
            var source = new PivotSnapshot(fields, rows, hasTypedValues: true);
            var request = new PivotRequest
            {
                Filters = new[] { new PivotFilter { Field = 0, Operator = PivotFilterOperator.In, Values = new[] { "NULL" } } }
            };
            if (PivotEngine.Build(source, request, CancellationToken.None).MatchedRows != 1)
                throw new Exception("An exact filter on literal NULL matched a database null.");
            request.Filters[0].Operator = PivotFilterOperator.IsNull;
            if (PivotEngine.Build(source, request, CancellationToken.None).MatchedRows != 3)
                throw new Exception("SQL nulls must remain distinct from literal NULL and empty text.");

            var fallback = new PivotCaptureValues(fields, Text, null);
            Equal("NULL", fallback.Read(0, 0));
            Equal("0x1234", fallback.Read(5, 1));
        }

        private static void Equal(string expected, string actual)
        {
            if (expected != actual)
                throw new Exception("Expected " + (expected ?? "<null>") + ", got " + (actual ?? "<null>"));
        }
    }
}
