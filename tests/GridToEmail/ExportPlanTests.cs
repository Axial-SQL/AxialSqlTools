using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

namespace AxialSqlTools
{
    internal static class ExportPlanTests
    {
        internal static void Run()
        {
            var first = Table("Result 1", 3);
            var second = Table("Result 2", 1254);
            var selection = new List<DataTable> { first, second };
            Assert(EmailExportPlan.InitialSelection(selection) == -1, "Ambiguous focus must require selection");
            Assert(EmailExportPlan.InitialSelection(new List<DataTable> { second }) == 0, "Single result default");
            second.ExtendedProperties["FocusedGrid"] = true;
            Assert(EmailExportPlan.InitialSelection(selection) == 1, "Focused result");

            var combined = new EmailExportPlan(selection, EmailDelivery.ExcelWithPreview, 20, "review", null);
            Assert(combined.RowCount == 1257 && combined.InlineRowCount == 23, "Inline cap applies independently");
            Assert(combined.DeliverySummary.Contains($"23 of {1257:N0}") && combined.DeliverySummary.Contains("Excel includes all rows"),
                "Distinguish the combined inline cap from the full workbook");
            Assert(combined.FileName == "review.xlsx" && combined.Source == null, "Default attachment");
            Assert(combined.SameAttachment(new EmailExportPlan(selection, combined.Mode, 5, "review.xlsx", null)), "Inline-only change");
            Assert(!combined.SameAttachment(new EmailExportPlan(selection, combined.Mode, 20, "changed", null)), "Rename");
            Assert(!combined.SameAttachment(new EmailExportPlan(selection, combined.Mode, 20, "review", "select 1")), "Source change");
            Assert(!combined.SameAttachment(new EmailExportPlan(selection, EmailDelivery.Zip, 20, "review", null)), "Mode change");
            var multiCsv = new EmailExportPlan(selection, EmailDelivery.Csv, 5, "review", null);
            Assert(multiCsv.DeliverySummary.Contains("ZIP"), "Multiple CSV files require an archive");
            var complete = new EmailExportPlan(new[] { first }, EmailDelivery.Inline, 3, "", null);
            Assert(complete.DeliverySummary.Contains("All selected rows"), "Exact row limit includes every row");
            selection.Remove(first);
            Assert(combined.Tables.Count == 2, "Capture the selected set");
            Assert(!combined.SameAttachment(new EmailExportPlan(selection, combined.Mode, 20, "review", null)), "Selection change");

            var body = new EmailExportPlan(selection, EmailDelivery.Inline, 3, "ignored", "private");
            Assert(!body.HasAttachment && body.Source == null && body.InlineRowCount == 3, "Inline only");
            Assert(body.DeliverySummary.Contains($"Only 3 of {1254:N0}") && !body.DeliverySummary.Contains("Excel"),
                "Inline only warns that excess rows are omitted");
            var csv = new EmailExportPlan(selection, EmailDelivery.Csv, 5, "review.xlsx", "private");
            Assert(csv.FileName == "review.csv" && csv.InlineTables.Count == 0 && csv.Source == null, "CSV only");
            var zipped = new EmailExportPlan(selection, EmailDelivery.Zip, 10, "review", "SQL");
            Assert(zipped.FileName == "review.zip" && zipped.Source == "SQL" && zipped.InlineTables.Count == 0, "ZIP only");
            var excel = new EmailExportPlan(selection, EmailDelivery.Excel, 50, "review", null);
            Assert(excel.HasAttachment && excel.InlineTables.Count == 0 && excel.Tables.Single() == second, "Excel only");

            Assert(csv.DeliverySummary == "" && excel.DeliverySummary == "" && zipped.DeliverySummary == "",
                "Attachment-only modes have no inline row notice");

            selection.Clear();
            try { new EmailExportPlan(selection, EmailDelivery.Inline, 20, "", null); }
            catch (ArgumentException) { return; }
            throw new Exception("An empty selection was allowed.");
        }

        private static DataTable Table(string name, int count)
        {
            var table = new DataTable(name);
            table.Columns.Add("n", typeof(int));
            for (int i = 0; i < count; i++) table.Rows.Add(i);
            return table;
        }

        private static void Assert(bool condition, string description)
        {
            if (!condition) throw new InvalidOperationException(description);
        }
    }
}
