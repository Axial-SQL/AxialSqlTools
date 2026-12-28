using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using System.Linq;
using System.Threading;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;

namespace AxialSqlTools
{
    internal static class Program
    {
        private static readonly CancellationToken Token = CancellationToken.None;
        private static readonly CancellationToken Canceled = new CancellationToken(true);
        private const string Prefix = "AxialSqlTools-main/query-library/";
        private static int assertions;

        private static void Main()
        {
            string root = Path.Combine(Path.GetTempPath(), "axial-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            try
            {
                TestTemplates(root);
                TestExport(root);
                TestSheets().GetAwaiter().GetResult();
                Console.WriteLine($"{assertions} template and direct export checks passed.");
            }
            finally { Directory.Delete(root, true); }
        }

        private static void TestTemplates(string root)
        {
            string folder = Path.Combine(root, "templates");
            using (var stream = Zip(Prefix + "one.sql", Prefix + "sub/two.SQL", "outside.sql", Prefix + "notes.txt"))
            {
                var plan = TemplateDownload.Review(stream, folder, Token);
                Assert(plan.Count == 2 && plan.Conflicts == 0, "library filter");
                Assert(!Directory.Exists(folder), "review should not modify disk");
                Reject<OperationCanceledException>(() => plan.Install(false, null, Canceled));
                Assert(!Directory.Exists(folder), "pre-cancel");
                string one = Path.Combine(folder, "one.sql");
                Directory.CreateDirectory(folder);
                File.WriteAllText(one, "custom");
                Assert(plan.Install(true, null, Token) == 1, "skip new conflicts");
                Assert(File.ReadAllText(one) == "custom", "unreviewed file replaced");
                Assert(File.ReadAllText(Path.Combine(folder, "sub/two.SQL")) == "SELECT 1", "subfolder install");
                stream.Position = 0;
                var second = TemplateDownload.Review(stream, folder, Token);
                Assert(second.Conflicts == 2 && second.Summary.Count() == 2, "conflict list");
                Assert(second.Install(false, null, Token) == 0, "skip by default");
                Assert(File.ReadAllText(one) == "custom", "preserve custom script");
                File.SetLastWriteTimeUtc(one, DateTime.UtcNow.AddMinutes(-10));
                Assert(second.Install(true, null, Token) == 1, "skip modified since preview");
                Assert(File.ReadAllText(one) == "custom", "preserve changed script");
                stream.Position = 0;
                Assert(TemplateDownload.Review(stream, folder, Token).Install(true, null, Token) == 2, "explicit replace");
                Assert(File.ReadAllText(one) == "SELECT 1", "reviewed bytes");
                stream.Position = 0;
                Reject<OperationCanceledException>(() => TemplateDownload.Review(stream, folder, Canceled));
            }
            foreach (string entry in new[] { "../bad.sql", "sub/../../bad.sql", "one.sql:bad.sql", "/root.sql", "sub/.. /bad.sql" })
                using (var stream = Zip(Prefix + entry))
                    Reject<InvalidDataException>(() => TemplateDownload.Review(stream, folder, Token));
            using (var stream = Zip(Prefix + "a.sql", Prefix + "A.sql"))
                Reject<InvalidDataException>(() => TemplateDownload.Review(stream, folder, Token));
            using (var stream = Zip("not-a-template.sql"))
                Reject<InvalidDataException>(() => TemplateDownload.Review(stream, folder, Token));
        }

        private static MemoryStream Zip(params string[] names)
        {
            var stream = new MemoryStream();
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, true))
                foreach (string name in names)
                    using (var writer = new StreamWriter(archive.CreateEntry(name).Open()))
                        writer.Write("SELECT 1");
            stream.Position = 0;
            return stream;
        }

        private static void TestExport(string root)
        {
            string output = Path.Combine(root, "results.xlsx");
            var options = new SettingsManager.ExcelExportSettings { addAutofilter = true };
            var table = new DataTable();
            table.Columns.Add("Description");
            table.Rows.Add(new string('a', 32767));
            var grids = new List<DataTable> { table };
            File.WriteAllText(output, "previous");
            Reject<OperationCanceledException>(() => ExcelExport.WriteFile(grids, output, null, options, Canceled));
            Assert(File.ReadAllText(output) == "previous", "canceled workbook");
            string tooLong = new string('b', 32768);
            Reject<ExcelLimitException>(() => ExcelExport.WriteFile(grids, output, tooLong, options, Token));
            Assert(File.ReadAllText(output) == "previous", "long source SQL");
            table.Rows.Add(tooLong);
            Reject<ExcelLimitException>(() => ExcelExport.WriteFile(grids, output, null, options, Token));
            Assert(File.ReadAllText(output) == "previous", "long value");
            Assert(Directory.GetFiles(root).Length == 1, "incomplete workbook left on disk");
            Reject<ArgumentException>(() => ExcelExport.WriteFile(grids, output, null, options, Token, true));

            string csv = Path.ChangeExtension(output, ".csv");
            ExcelExport.WriteFile(grids, csv, "sensitive", options, Token, true);
            Assert(File.ReadAllText(csv).Contains(tooLong), "CSV truncated a long value");
            Assert(!File.ReadAllText(csv).Contains("sensitive"), "CSV included source SQL");
            string zip = Path.ChangeExtension(output, ".zip");
            ExcelExport.WriteFile(new List<DataTable> { table, table.Copy() }, zip, null, options, Token, true);
            using (var archive = ZipFile.OpenRead(zip))
                Assert(archive.Entries.Count == 2 && archive.GetEntry("QueryResult_2.csv") != null, "ZIP fallback");

            table.Rows.RemoveAt(1);
            ExcelExport.WriteFile(grids, output, "SELECT 42", options, Token);
            using (var book = SpreadsheetDocument.Open(output, false))
            {
                Assert(!new OpenXmlValidator().Validate(book).Any(), "invalid workbook");
                Assert(book.WorkbookPart.Workbook.Sheets.Elements<Sheet>().Count() == 2, "source sheet");
                Assert(book.WorkbookPart.WorksheetParts.SelectMany(p => p.Worksheet.Descendants<CellValue>())
                    .Any(c => c.Text.Length == 32767), "maximum cell length");
            }
        }

        private sealed class SheetsHandler : HttpMessageHandler
        {
            public readonly List<JObject> Requests = new List<JObject>();
            protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token)
            {
                token.ThrowIfCancellationRequested();
                var body = JObject.Parse(await request.Content.ReadAsStringAsync());
                Requests.Add(body);
                if (body["values"] != null)
                    Assert(request.RequestUri.Query == "?valueInputOption=RAW", "Google Sheets must not interpret SQL as formulas");
                var reply = new JObject { ["spreadsheetId"] = "mock-id" };
                if (body["sheets"] is JArray sheets)
                {
                    for (int i = 0; i < sheets.Count; i++) sheets[i]["properties"]["sheetId"] = i;
                    reply["sheets"] = sheets;
                }
                return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(reply.ToString()) };
            }
        }

        private static async Task TestSheets()
        {
            var data = new DataTable();
            data.Columns.Add("Account");
            data.Columns.Add("Label");
            data.Columns.Add("Active", typeof(bool));
            data.Rows.Add("00012", "=1+2", true);
            data.Rows.Add("00013", DBNull.Value, false);
            var tables = new List<DataTable> { data };
            var mock = new SheetsHandler();
            using (var client = new HttpClient(mock))
            {
                var response = await GoogleSheetsExport.UploadAsync(client, tables, true, "Records", "=SQL\nSELECT 2", Token);
                Assert(response.SpreadsheetId == "mock-id" && mock.Requests.Count == 4, "result and source sheets");
                var values = mock.Requests[1]["values"];
                Assert((string)values[1][0] == "00012" && (string)values[1][1] == "=1+2", "source strings preserved");
                Assert((int)values[1][2] == 1 && (int)values[2][2] == 0 && (string)values[2][1] == "", "typed flags and null");
                Assert((string)mock.Requests[2]["values"][1][0] == "=SQL", "source SQL preserved literally");
                var range = mock.Requests[3]["requests"][0]["setBasicFilter"]["filter"]["range"];
                Assert(range["endRowIndex"] == null, "filter includes all rows");
                mock.Requests.Clear();
                await GoogleSheetsExport.UploadAsync(client, tables, false, "Records", null, Token);
                Assert(mock.Requests.Count == 3 && mock.Requests[1]["values"][1][2].Type == JTokenType.Boolean,
                    "no source or numeric flag conversion");
                mock.Requests.Clear();
                Reject<OperationCanceledException>(() => GoogleSheetsExport.UploadAsync(client, tables, true, "Records",
                    null, Canceled).GetAwaiter().GetResult());
                Assert(mock.Requests.Count == 0, "pre-cancel must not create spreadsheet");
            }
            using (var stop = new CancellationTokenSource())
            using (var rows = GoogleSheetsExport.BuildValues(data, false, stop.Token).GetEnumerator())
            {
                Assert(rows.MoveNext() && rows.MoveNext(), "read header and first row");
                stop.Cancel();
                Reject<OperationCanceledException>(() => rows.MoveNext());
            }
        }

        private static void Assert(bool value, string condition)
        {
            if (!value) throw new Exception(condition);
            assertions++;
        }

        private static void Reject<T>(Action action) where T : Exception
        {
            try { action(); }
            catch (T) { assertions++; return; }
            throw new Exception("Expected " + typeof(T).Name);
        }
    }
}
