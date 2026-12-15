using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;

namespace AxialSqlTools
{
    internal static class AttachmentTests
    {
        public static void Run()
        {
            var first = new DataTable("Result 1");
            first.Columns.Add("Column_1").ExtendedProperties["columnName"] = "=header";
            first.Columns.Add("Number", typeof(decimal));
            first.Rows.Add("  =1+1", -2.5m);
            first.Rows.Add("Café, \"A\"\r\nB", DBNull.Value);
            var third = new DataTable("Result 3");
            third.Columns.Add("Name");
            third.Rows.Add("third");
            var grids = new List<DataTable> { first, third };
            var settings = new SettingsManager.ExcelExportSettings { includeSourceQuery = true };
            var token = CancellationToken.None;

            Assert(EmailAttachment.Build(grids, EmailDelivery.Inline, null, settings, "", token) == null, "Inline created a file");
            Assert(EmailAttachment.GetName("report.XLSX", EmailDelivery.Csv, 2) == "report.zip", "CSV archive name");
            Assert(EmailAttachment.GetName("a.b.csv", EmailDelivery.Excel, 1) == "a.b.xlsx", "Extension replacement");
            foreach (string invalid in new[] { "", "..", @"..\outside", "/report", "bad:stream", "a\r\nb", "CON.xlsx", "nul.txt" })
                Reject<ArgumentException>(() => EmailAttachment.GetName(invalid, EmailDelivery.Csv, 1));
            Reject<OperationCanceledException>(() => EmailAttachment.Build(grids, EmailDelivery.Excel, null, settings,
                "report", new CancellationToken(true)));

            var tooLong = new string('a', 32768);
            var wide = third.Copy();
            wide.Rows.Add(tooLong);
            Reject<InvalidOperationException>(() => EmailAttachment.Build(new List<DataTable> { wide },
                EmailDelivery.Excel, null, settings, "long-data", token));
            Reject<InvalidOperationException>(() => EmailAttachment.Build(grids,
                EmailDelivery.Excel, tooLong, settings, "long-source", token));

            const string csv = "\"'=header\",\"Number\"\r\n\"'  =1+1\",\"-2.5\"\r\n\"Café, \"\"A\"\"\r\nB\",\"\"\r\n";
            WithFile(EmailAttachment.Build(new List<DataTable> { first }, EmailDelivery.Csv, "private", settings, "report", token),
                path => Assert(File.ReadAllText(path) == csv, "CSV escaping, Unicode, numbers or SQL exclusion"));

            WithFile(EmailAttachment.Build(grids, EmailDelivery.Csv, "private", settings, "report", token), path =>
            {
                using (var zip = ZipFile.OpenRead(path))
                {
                    Assert(zip.Entries.Count == 2 && zip.GetEntry("Result 3.csv") != null, "Selected CSV sheets");
                    using (var reader = new StreamReader(zip.GetEntry("Result 1.csv").Open()))
                        Assert(reader.ReadToEnd() == csv, "CSV in ZIP");
                }
            });

            WithFile(EmailAttachment.Build(grids, EmailDelivery.ExcelWithPreview, null, settings, "report", token), path =>
            {
                using (var book = SpreadsheetDocument.Open(path, false))
                {
                    Validate(book);
                    var sheets = book.WorkbookPart.Workbook.Sheets.Elements<Sheet>().ToArray();
                    Assert(sheets.Select(s => s.Name.Value).SequenceEqual(new[] { "Result 1", "Result 3" }),
                        "Worksheet order or implicit SQL inclusion");
                    var part = (WorksheetPart)book.WorkbookPart.GetPartById(sheets[0].Id.Value);
                    Assert(part.Worksheet.Descendants<Row>().Count() == 3, "Missing workbook rows");
                    Assert(!part.Worksheet.Descendants<CellFormula>().Any(), "Unexpected formulas in workbook");
                }
                WithFile(EmailAttachment.Build(grids, EmailDelivery.Excel, "", settings, "report", token),
                    other => Assert(other != path, "Repeat export reused a previous file"));
            });

            WithFile(EmailAttachment.Build(grids, EmailDelivery.Zip, "SELECT 42", settings, "review", token), path =>
            {
                using (var zip = ZipFile.OpenRead(path))
                using (var data = new MemoryStream())
                {
                    Assert(zip.Entries.Single().FullName == "review.xlsx", "Zipped workbook name");
                    using (var entry = zip.Entries[0].Open())
                        entry.CopyTo(data);
                    data.Position = 0;
                    using (var book = SpreadsheetDocument.Open(data, false))
                    {
                        Validate(book);
                        var part = book.WorkbookPart;
                        var source = part.Workbook.Sheets.Elements<Sheet>().Single(s => s.Name.Value == "Source");
                        var sheet = (WorksheetPart)part.GetPartById(source.Id.Value);
                        Assert(sheet.Worksheet.Descendants<Text>().Single().Text == "SELECT 42", "Explicit source");
                    }
                }
            });
        }

        private static void Validate(SpreadsheetDocument book)
        {
            var error = new OpenXmlValidator().Validate(book).FirstOrDefault();
            if (error != null)
                throw new Exception("Invalid workbook: " + error.Description);
        }

        private static void WithFile(string path, Action<string> verify)
        {
            try { verify(path); }
            finally { EmailAttachment.Delete(path); }
            Assert(!Directory.Exists(Path.GetDirectoryName(path)), "Temporary attachment directory remains");
        }

        private static void Reject<T>(Action action) where T : Exception
        {
            try { action(); }
            catch (T) { return; }
            throw new Exception("Expected " + typeof(T).Name);
        }

        private static void Assert(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }
    }
}
