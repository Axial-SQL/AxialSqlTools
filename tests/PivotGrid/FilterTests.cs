using System;
using System.Linq;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class FilterTests
    {
        public static void Run()
        {
            var field = new PivotField(0, "Account", typeof(string));
            var rows = new[] { null, "NULL", null, "", "a", "A", "a", "a" }
                .Concat(Enumerable.Range(0, 1200).Select(i => "Account-" + i.ToString("D4")))
                .Select(v => new[] { v }).ToArray();
            foreach (bool typed in new[] { false, true })
            foreach (bool nullText in new[] { false, true })
            {
                var source = new PivotSnapshot(new[] { field }, rows, typed);
                var values = PivotFilterIndex.CountValues(source, field, nullText, new[] { "missing", "NULL" }, CancellationToken.None);
                int nulls = !typed && nullText ? 3 : 2;
                if (values.Single(k => k.Key == null).Value != nulls || values.Sum(k => k.Value) != rows.Length ||
                    values.Single(k => k.Key == "missing").Value != 0 || values.Single(k => k.Key == "").Value != 1 ||
                    values.Single(k => k.Key == "A").Value != 1 || values.Single(k => k.Key == "a").Value != 3 ||
                    !values.Select(k => k.Value).SequenceEqual(values.Select(k => k.Value).OrderByDescending(n => n)))
                    throw new InvalidOperationException("Filter counts or saved selections");
                if (PivotFilterIndex.Search(values, "ACCOUNT-", CancellationToken.None).Length != 1200 ||
                    PivotFilterIndex.Search(values, "account-1199", CancellationToken.None).Single().Key != "Account-1199" ||
                    PivotFilterIndex.Search(values, "NULL", CancellationToken.None).Length != 4 - nulls)
                    throw new InvalidOperationException("Search skipped matches outside the first page");
                try
                {
                    PivotFilterIndex.Search(values, "a", new CancellationToken(true));
                    throw new InvalidOperationException("Search ignored cancellation");
                }
                catch (OperationCanceledException) { }
            }
        }
    }
}
