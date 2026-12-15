using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Net.Mail;
using System.Threading;

namespace AxialSqlTools
{
    internal static class DeliveryTests
    {
        // Exercise one complete export snapshot through each representation without a live relay.
        public static void Run()
        {
            var visible = new DataTable("Result 2");
            visible.Columns.Add("Column_0").ExtendedProperties["columnName"] = "Database";
            for (int i = 1; i <= 30; i++) visible.Rows.Add("Data " + i);
            var selection = new List<DataTable> { visible };
            var draft = new EmailExportPlan(selection, EmailDelivery.ExcelWithPreview, 20, "Backup review", null);
            selection.Clear();
            var content = new EmailBodyContent(draft.InlineTables, draft.RowLimit, draft.HasAttachment, "SQL01", "msdb");
            string html = content.ToHtml(buffer => EmailBodyContent.AppendRun(buffer, "Review", true, false, false));
            var settings = new SettingsManager.ExcelExportSettings { addAutofilter = true, includeSourceQuery = true };
            var path = EmailAttachment.Build(draft.Tables, draft.Mode, draft.Source, settings, draft.FileName, CancellationToken.None);
            try
            {
                using (var message = new MailMessage())
                using (var command = new SqlCommand())
                {
                    EmailSender.PrepareMessage(message, EmailAddresses.Parse("dba@example.com"), new List<string>(),
                        EmailAddresses.Parse("audit@example.com"), "Review", html, path);
                    EmailSender.ConfigureDatabaseMail(command, "Test", message);
                    if (message.Attachments.Single().Name != draft.FileName ||
                        (string)command.Parameters["@FileName"].Value != draft.FileName ||
                        (string)command.Parameters["@Body"].Value != message.Body ||
                        !message.Body.Contains("Data 20") || message.Body.Contains("Data 21") ||
                        message.Body.Contains("audit@example.com"))
                        throw new Exception("Preview and outgoing message disagree.");

                    using (var workbook = SpreadsheetDocument.Open(message.Attachments.Single().ContentStream, false))
                    {
                        var book = workbook.WorkbookPart;
                        var sheet = book.Workbook.Sheets.Elements<Sheet>().Single();
                        var part = (WorksheetPart)book.GetPartById(sheet.Id.Value);
                        if (sheet.Name.Value != visible.TableName || part.Worksheet.Descendants<Row>().Count() != 31 ||
                            part.Worksheet.Descendants<Cell>().Last().CellValue.Text != "Data 30")
                            throw new Exception("The attachment was limited by the inline preview or included the wrong result.");
                    }
                }
            }
            finally { EmailAttachment.Delete(path); }
        }
    }
}
