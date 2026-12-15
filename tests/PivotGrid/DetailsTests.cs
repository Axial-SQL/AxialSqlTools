using System;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class DetailsTests
    {
        internal static void Run()
        {
            var fields = new[] { new PivotField(0, "Name", typeof(string)), new PivotField(1, "Name", typeof(string)) };
            var rows = Enumerable.Range(0, 450).Select(i => new[] { "Main", "Other" }).ToArray();
            rows[0] = new[] { "Main", "HIDDEN" };
            rows[1] = new[] { "Main", "Match" };
            rows[218] = new[] { "Matches", "Match" };
            rows[449] = new[] { "Match", null };
            var details = new PivotDetails(new PivotSnapshot(fields, rows), Enumerable.Range(1, 449).ToArray(), "Group A");
            var token = CancellationToken.None;
            var filtered = details.Search("mATch", -1, token);
            if (filtered.Count != 3 || filtered.Description != details.Description ||
                !filtered.GetPage(0).Rows.Cast<System.Data.DataRow>().Select(r => (int)r[0]).SequenceEqual(new[] { 2, 219, 450 }))
                throw new Exception("Searching across pages must retain source identities without double-counting rows.");
            if (details.Search("Match", 0, token).Count != 2 || details.Search("Match", 1, token).Count != 2 ||
                details.Search("NULL", -1, token).Count != 1 || details.Search("hidden", -1, token).Count != 0 ||
                details.Search("", 0, token) != details || details.Count != 449)
                throw new Exception("Scoped search, nulls or original drill-down membership changed.");
            var repeated = details.Search("Other", 1, token);
            if (repeated.Count != 446 || repeated.PageCount != 3 || repeated.GetPage(2).Rows.Count != 46)
                throw new Exception("Repeated matches must retain pagination.");
            try { details.Search("main", -1, new CancellationToken(true)); }
            catch (OperationCanceledException) { return; }
            throw new Exception("Cancelled detail search should stop.");
        }
    }
}
