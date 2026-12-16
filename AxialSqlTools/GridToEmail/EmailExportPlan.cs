using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

namespace AxialSqlTools
{
    // One selection drives the summary, attachment, preview and outgoing message.
    internal sealed class EmailExportPlan
    {
        internal List<DataTable> Tables { get; }
        internal List<DataTable> InlineTables { get; }
        internal EmailDelivery Mode { get; }
        internal int RowLimit { get; }
        internal string Source { get; }
        internal string FileName { get; }
        internal bool HasAttachment => Mode != EmailDelivery.Inline;
        internal long RowCount => Tables.Sum(t => (long)t.Rows.Count);
        internal long InlineRowCount => InlineTables.Sum(t => (long)Math.Min(RowLimit, t.Rows.Count));

        internal EmailExportPlan(IEnumerable<DataTable> tables, EmailDelivery mode, int rowLimit,
            string requestedName, string source)
        {
            Tables = tables.ToList();
            if (Tables.Count == 0) throw new ArgumentException("Select at least one result set.");
            if (rowLimit <= 0) throw new ArgumentOutOfRangeException(nameof(rowLimit));
            RowLimit = rowLimit;
            Mode = mode;
            InlineTables = mode == EmailDelivery.Inline || mode == EmailDelivery.ExcelWithPreview
                ? Tables : new List<DataTable>();
            Source = SupportsSource(mode) && !string.IsNullOrWhiteSpace(source) ? source : null;
            FileName = EmailAttachment.GetName(requestedName, mode, Tables.Count);
        }

        internal static int InitialSelection(List<DataTable> tables)
        {
            // A context menu can take focus away from the source grid. Never guess between results.
            return tables.Count == 1 ? 0 : tables.FindIndex(t => t.ExtendedProperties["FocusedGrid"] is true);
        }

        internal static bool SupportsSource(EmailDelivery mode) =>
            mode == EmailDelivery.Excel || mode == EmailDelivery.ExcelWithPreview || mode == EmailDelivery.Zip;

        internal bool SameAttachment(EmailExportPlan previous) =>
            previous != null && Mode == previous.Mode && Source == previous.Source &&
            FileName == previous.FileName && Tables.SequenceEqual(previous.Tables);

        internal string DeliverySummary
        {
            get
            {
                if (Mode == EmailDelivery.Csv && Tables.Count > 1)
                    return "One CSV per result set in a ZIP file.";
                if (InlineTables.Count == 0) return string.Empty;

                long shown = InlineRowCount;
                long total = RowCount;
                if (HasAttachment)
                    return shown < total
                        ? $"{shown:N0} of {total:N0} rows in the message. Excel includes all rows."
                        : "The message and Excel both include all selected rows.";
                return shown < total
                    ? $"Only {shown:N0} of {total:N0} rows will be sent."
                    : "All selected rows will be sent in the message.";
            }
        }

        internal string AttachmentSummary
        {
            get
            {
                int count = Tables.Count + (Source == null ? 0 : 1);
                string unit = Mode == EmailDelivery.Csv ? "CSV file" : "sheet";
                return $"{count} {unit}{(count == 1 ? "" : "s")}  ·  {RowCount:N0} rows";
            }
        }
    }
}
