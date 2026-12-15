using System;
using System.Collections.Generic;
using System.Threading;

namespace AxialSqlTools.PivotGrid
{
    // Build one frequency index per field. Searching and paging reuse it.
    internal static class PivotFilterIndex
    {
        internal static KeyValuePair<string, int>[] CountValues(PivotSnapshot snapshot, PivotField field,
            bool nullTextIsNull, string[] saved, CancellationToken token)
        {
            // Keep unavailable selections from a saved layout visible as zero-count
            // entries so editing a filter never silently drops them.
            int nulls = 0;
            bool includeNull = false;
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var raw in saved)
            {
                token.ThrowIfCancellationRequested();
                string value = PivotEngine.NormalizeNull(snapshot, field, nullTextIsNull, raw);
                if (value == null) includeNull = true;
                else counts[value] = 0;
            }
            var request = new PivotRequest { NullTextIsNull = nullTextIsNull };
            for (int row = 0; row < snapshot.Rows.Length; row++)
            {
                if ((row & 2047) == 0) token.ThrowIfCancellationRequested();
                object raw = PivotEngine.ReadValue(snapshot, request, snapshot.Rows[row], field.Index);
                if (raw == DBNull.Value) { nulls++; continue; }
                string value = (string)raw;
                counts.TryGetValue(value, out int count);
                counts[value] = count + 1;
            }
            var entries = new KeyValuePair<string, int>[counts.Count + (includeNull || nulls > 0 ? 1 : 0)];
            ((ICollection<KeyValuePair<string, int>>)counts).CopyTo(entries, 0);
            if (counts.Count < entries.Length) entries[counts.Count] = new KeyValuePair<string, int>(null, nulls);
            token.ThrowIfCancellationRequested();
            int comparisons = 0;
            try
            {
                Array.Sort(entries, (left, right) =>
                {
                    if ((++comparisons & 8191) == 0) token.ThrowIfCancellationRequested();
                    int frequency = right.Value.CompareTo(left.Value);
                    return frequency != 0 ? frequency : StringComparer.Ordinal.Compare(left.Key, right.Key);
                });
            }
            catch (InvalidOperationException) when (token.IsCancellationRequested)
            {
                // Array.Sort wraps exceptions raised by the comparison delegate.
                throw new OperationCanceledException(token);
            }
            return entries;
        }

        internal static KeyValuePair<string, int>[] Search(KeyValuePair<string, int>[] source, string term, CancellationToken token)
        {
            var found = new List<KeyValuePair<string, int>>();
            for (int i = 0; i < source.Length; i++)
            {
                if ((i & 2047) == 0) token.ThrowIfCancellationRequested();
                string value = source[i].Key;
                if (value == null) value = "(NULL)";
                else if (value.Length == 0) value = "(Empty string)";
                if (value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0) found.Add(source[i]);
            }
            return found.ToArray();
        }
    }
}
