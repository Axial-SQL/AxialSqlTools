using System;
using System.Collections.Generic;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal sealed partial class PivotDetails
    {
        // Search the drill-down membership, never the entire source or just the visible page.
        // Keep only indexes so duplicates, original row numbers and the page size are preserved.
        internal PivotDetails Search(string term, int field, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (field < -1 || field >= source.Fields.Length)
                throw new ArgumentOutOfRangeException(nameof(field));
            if (string.IsNullOrEmpty(term)) return this;

            int start = field < 0 ? 0 : field;
            int end = field < 0 ? source.Fields.Length : field + 1;
            var matches = new List<int>();
            foreach (int index in indexes)
            {
                token.ThrowIfCancellationRequested();
                var row = source.Rows[index];
                for (int i = start; i < end; i++)
                {
                    var value = row[i] ?? "(NULL)";
                    if (value.IndexOf(term, StringComparison.OrdinalIgnoreCase) < 0) continue;
                    matches.Add(index);
                    break;
                }
            }
            return matches.Count == indexes.Length ? this : new PivotDetails(source, matches.ToArray(), Description);
        }
    }
}
