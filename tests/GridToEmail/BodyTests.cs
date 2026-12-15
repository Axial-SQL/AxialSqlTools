using System;
using System.Data;

namespace AxialSqlTools
{
    internal static class BodyTests
    {
        public static void Run()
        {
            var table = new DataTable("Result <1>");
            table.Columns.Add("Column_0").ExtendedProperties["columnName"] = "A & B";
            table.Columns.Add("Value", typeof(decimal));
            table.Rows.Add("<script>\r\n{GRID}", 17m);
            table.Rows.Add(DBNull.Value, 8m);
            table.Rows.Add("excluded", 9m);
            var second = table.Copy();
            second.TableName = "Result 2";
            second.Rows[0][0] = "Second table";

            var content = new EmailBodyContent(new[] { table, second }, 2, true, "server&", "<db>");
            string html = content.ToHtml(builder =>
                EmailBodyContent.AppendRun(builder, "one\ntwo\r<img> & {GRID}", true, true, true));
            Require(html.Contains("<strong><em><u>one<br>two<br>&lt;img&gt; &amp; {GRID}</u></em></strong>"), "Formatted draft");
            Require(html.Contains("Result &lt;1&gt; (3 rows)") && html.Contains("A &amp; B"), "Result and column labels");
            Require(html.Contains("&lt;script&gt;<br>{GRID}") && !html.Contains("<script>"), "Grid text is literal");
            Require(html.Contains("text-align:right'>17</td>") && html.Contains(">NULL</td>"), "Number and null display");
            Require(html.Contains("Showing 2 of 3 rows. All rows are in the attachment.") && !html.Contains("excluded"), "Row cap");
            Require(html.Contains("Result 2") && html.Contains("Second table"), "Cap is per result set");
            Require(html.Contains("server&amp; / &lt;db&gt;"), "Footer encoding");

            var inline = new EmailBodyContent(new[] { table }, 1, false, null, null);
            string body = inline.ToHtml(_ => { });
            Require(body.Contains("Showing 1 of 3 rows.") && !body.Contains("attachment"), "Inline-only truncation");
            Require(!body.Contains("border-top") && inline.Footer == string.Empty, "Footer opt-out");
            var attachmentOnly = new EmailBodyContent(Array.Empty<DataTable>(), 20, true, null, null);
            Require(!attachmentOnly.ToHtml(_ => { }).Contains("<table"), "Attachment-only body");

            table.Rows.Clear();
            string empty = new EmailBodyContent(new[] { table }, 20, true, null, null).ToHtml(_ => { });
            Require(empty.Contains("0 rows") && empty.Contains("A &amp; B") && !empty.Contains("Showing"), "Empty results");

            // A large result used to suppress every inline table in the email.
            for (int i = 0; i < 600; i++) table.Rows.Add("Item " + i, i);
            string mixed = new EmailBodyContent(new[] { table, second }, 20, true, null, null).ToHtml(_ => { });
            Require(mixed.Contains("Item 19") && !mixed.Contains("Item 20") && mixed.Contains("Second table"),
                "Large and small results preview independently");
        }

        private static void Require(bool ok, string subject)
        {
            if (!ok) throw new InvalidOperationException("Email body test failed: " + subject);
        }
    }
}
