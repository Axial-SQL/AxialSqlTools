using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class ExportTests
    {
        internal static void Run()
        {
            string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
            var culture = CultureInfo.CurrentCulture;
            try
            {
                CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
                Csv(Path.Combine(directory, "pivot.csv"));
                Excel(Path.Combine(directory, "pivot.xlsx"));
                AtomicWrites(directory);
            }
            finally
            {
                CultureInfo.CurrentCulture = culture;
                Directory.Delete(directory, true);
            }
        }

        private static void Csv(string path)
        {
            var headers = new[] { "=Header", "Database", "Amount" };
            var rows = new[]
            {
                new PivotExportRow(new object[] { " \t@SUM(A3)", "雪,\"A\"\r\nB", -1.25m }),
                new PivotExportRow(new object[] { DBNull.Value, " +2", DBNull.Value }),
                new PivotExportRow(new object[] { "Grand total", "", 0m }, grandTotal: true)
            };
            PivotExport.Save(path, headers, 2, rows, CancellationToken.None);
            Check(File.ReadAllText(path) ==
                "\"'=Header\",\"Database\",\"Amount\"\r\n" +
                "\"' \t@SUM(A3)\",\"雪,\"\"A\"\"\r\nB\",-1.25\r\n" +
                "\"(NULL)\",\"' +2\",\"\"\r\n\"Grand total\",\"\",0\r\n", "CSV escaping, formula protection or ordering");

            PivotExport.Save(path, headers, 2, rows, CancellationToken.None, percent: true);
            Check(File.ReadAllText(path).Contains(",-125%\r\n"), "CSV percent replacement");
        }

        private static void Excel(string path)
        {
            var rows = new[]
            {
                new PivotExportRow(new object[] { "=North", "", 1234567890123456.78m }, subtotal: true),
                new PivotExportRow(new object[] { "=North", " A\r\u0001_x1234_\U0001F600 ", 1.25m }, 1),
                new PivotExportRow(new object[] { "=North", "004", DBNull.Value }, 1),
                new PivotExportRow(new object[] { "Grand total", "", 12 }, grandTotal: true)
            };
            PivotExport.Save(path, new[] { "Region", "Database", "Amount" }, 2, rows, CancellationToken.None);
            using (var document = SpreadsheetDocument.Open(path, false))
            {
                var errors = new OpenXmlValidator().Validate(document).Select(error => error.Description).ToArray();
                Check(errors.Length == 0, string.Join(", ", errors));
                var sheet = document.WorkbookPart.WorksheetParts.Single().Worksheet;
                var records = sheet.Descendants<Row>().ToArray();
                var cells = sheet.Descendants<Cell>().ToDictionary(c => c.CellReference.Value);
                Check(records.Length == 5 && records[2].OutlineLevel.Value == 1 &&
                    !sheet.Descendants<OutlineProperties>().Single().SummaryBelow.Value &&
                    sheet.Descendants<Pane>().Single().TopLeftCell == "C2", "outline and frozen groups");
                Check(!sheet.Descendants<CellFormula>().Any() && cells["A2"].InnerText == "=North" &&
                    cells["B3"].InnerText == " A_x000D__x0001__x005F_x1234_\U0001F600 " &&
                    cells["B4"].InnerText == "004", "literal text and XML escaping");
                Check(cells["C2"].DataType.Value == CellValues.InlineString &&
                    cells["C2"].InnerText == "1234567890123456.78" &&
                    cells["C3"].DataType.Value == CellValues.Number && cells["C3"].InnerText == "1.25" &&
                    cells["C4"].InnerText == "", "precision, numbers or empty intersections");
                Check(cells["A5"].InnerText == "Grand total" &&
                    new[] { "A2", "A3", "A5" }.Select(c => cells[c].StyleIndex.Value).Distinct().Count() == 3,
                    "subtotal and grand total styles");
            }

            var names = Enumerable.Range(1, 27).Select(i => "Field" + i).ToArray();
            var values = Enumerable.Repeat<object>(0.314m, names.Length).ToArray();
            PivotExport.Save(path, names, 1, new[] { new PivotExportRow(values) }, CancellationToken.None, true);
            using (var document = SpreadsheetDocument.Open(path, false))
            {
                var cell = document.WorkbookPart.WorksheetParts.Single().Worksheet.Descendants<Cell>().Last();
                var formats = document.WorkbookPart.WorkbookStylesPart.Stylesheet.CellFormats;
                var format = (CellFormat)formats.ChildElements[(int)cell.StyleIndex.Value];
                Check(cell.CellReference.Value == "AA2" && cell.InnerText == "0.314" && format.NumberFormatId.Value == 10U,
                    "wide worksheet and native percentage format");
            }
        }

        private static void AtomicWrites(string directory)
        {
            var headers = new[] { "Value" };
            foreach (string path in Directory.GetFiles(directory))
            {
                File.WriteAllText(path, "original");
                using (var source = new CancellationTokenSource())
                {
                    IEnumerable<PivotExportRow> CancelOnLastRow()
                    {
                        yield return new PivotExportRow(new object[] { 1 });
                        source.Cancel();
                    }
                    Expect<OperationCanceledException>(() => PivotExport.Save(path, headers, 0, CancelOnLastRow(), source.Token));
                }
                Check(File.ReadAllText(path) == "original", "cancel must preserve the previous file");
                var malformed = new[] { new PivotExportRow(new object[] { 1 }), new PivotExportRow(new object[0]) };
                Expect<InvalidOperationException>(() => PivotExport.Save(path, headers, 0, malformed, CancellationToken.None));
                Check(File.ReadAllText(path) == "original", "row error must preserve the previous file");
            }
            var oversized = new PivotExportRow(new object[] { new string('A', 32768) });
            string excel = Path.Combine(directory, "pivot.xlsx");
            Expect<InvalidOperationException>(() => PivotExport.Save(excel, headers, 1, new[] { oversized }, CancellationToken.None));
            Check(File.ReadAllText(excel) == "original" && Directory.GetFiles(directory).Length == 2, "failed write cleanup");
        }

        private static void Expect<T>(Action action) where T : Exception
        {
            try { action(); }
            catch (T) { return; }
            throw new InvalidOperationException("Expected " + typeof(T).Name);
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }
    }
}
