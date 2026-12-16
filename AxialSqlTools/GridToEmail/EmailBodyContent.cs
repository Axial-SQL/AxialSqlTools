using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;

namespace AxialSqlTools
{
    // The preview and the HTML sender share the same projection of each result.
    // Read only the rows to be displayed, even for large attachments.
    internal sealed class EmailBodyContent
    {
        internal sealed class Result
        {
            private readonly DataTable data;
            public int ColumnCount => data.Columns.Count;
            public int VisibleRows { get; }
            public string Title { get; }
            public string Notice { get; }

            public Result(DataTable data, int rowLimit, bool hasAttachment)
            {
                this.data = data;
                int total = data.Rows.Count;
                VisibleRows = Math.Min(rowLimit, total);
                Title = $"{data.TableName} ({total:N0} {(total == 1 ? "row" : "rows")})";
                if (VisibleRows < total)
                {
                    Notice = $"Showing {VisibleRows:N0} of {total:N0} rows."
                        + (hasAttachment ? " All rows are in the attachment." : string.Empty);
                }
            }

            public string Header(int column)
            {
                DataColumn field = data.Columns[column];
                return field.ExtendedProperties["columnName"] as string ?? field.ColumnName;
            }

            public bool IsNumeric(int column)
            {
                TypeCode code = Type.GetTypeCode(data.Columns[column].DataType);
                return code >= TypeCode.SByte && code <= TypeCode.Decimal;
            }

            public string Value(int row, int column)
            {
                object value = data.Rows[row][column];
                return value == DBNull.Value ? "NULL" : Convert.ToString(value, CultureInfo.CurrentCulture);
            }
        }

        public IEnumerable<Result> Results { get; }
        public string Footer { get; }

        public EmailBodyContent(IEnumerable<DataTable> tables, int rowLimit, bool hasAttachment, string server, string database)
        {
            if (rowLimit < 1) throw new ArgumentOutOfRangeException(nameof(rowLimit));
            Results = tables.Select(t => new Result(t, rowLimit, hasAttachment)).ToArray();
            Footer = string.Join(" / ", new[] { server, database }.Where(s => !string.IsNullOrWhiteSpace(s)));
        }

        private static string Encode(string text)
        {
            return WebUtility.HtmlEncode(text).Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "<br>");
        }

        public static void AppendRun(StringBuilder html, string text, bool bold, bool italic, bool underline)
        {
            if (bold) html.Append("<strong>");
            if (italic) html.Append("<em>");
            if (underline) html.Append("<u>");
            html.Append(Encode(text));
            if (underline) html.Append("</u>");
            if (italic) html.Append("</em>");
            if (bold) html.Append("</strong>");
        }

        public string ToHtml(Action<StringBuilder> appendMessage)
        {
            var html = new StringBuilder();
            html.Append("<html><head><meta charset='utf-8'></head><body style='font:14px/1.5 Segoe UI,Arial,sans-serif;color:#1e2835;background:#fff'>");
            appendMessage(html);
            foreach (Result result in Results)
            {
                html.Append("<h4 style='margin:16px 0 8px'>").Append(Encode(result.Title)).Append("</h4>");
                html.Append("<table cellpadding='0' cellspacing='0' style='border-collapse:collapse;font-size:13px'><thead><tr style='background:#e7f2ff'>");
                for (int c = 0; c < result.ColumnCount; c++)
                    AppendCell(html, "th", result.Header(c), result.IsNumeric(c));
                html.Append("</tr></thead><tbody>");
                for (int r = 0; r < result.VisibleRows; r++)
                {
                    html.Append(r % 2 == 0 ? "<tr>" : "<tr style='background:#f6f8fb'>");
                    for (int c = 0; c < result.ColumnCount; c++)
                        AppendCell(html, "td", result.Value(r, c), result.IsNumeric(c));
                    html.Append("</tr>");
                }
                html.Append("</tbody></table>");
                if (result.Notice != null)
                    html.Append("<p style='font-size:12px;margin:6px 0'>").Append(Encode(result.Notice)).Append("</p>");
            }
            if (Footer.Length > 0)
                html.Append("<p style='font-size:12px;border-top:1px solid #dce1e7;padding-top:10px'>").Append(Encode(Footer)).Append("</p>");
            return html.Append("</body></html>").ToString();
        }

        private static void AppendCell(StringBuilder html, string tag, string text, bool numeric)
        {
            html.Append('<').Append(tag).Append(" style='vertical-align:top;padding:6px 9px;border-bottom:1px solid #dce1e7;white-space:pre-wrap;text-align:")
                .Append(numeric ? "right" : "left").Append("'>").Append(Encode(text)).Append("</").Append(tag).Append('>');
        }
    }
}
