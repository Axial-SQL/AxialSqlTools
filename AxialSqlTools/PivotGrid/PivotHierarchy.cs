using NReco.PivotData;
using System;
using System.Collections.Generic;

namespace AxialSqlTools.PivotGrid
{
    // A key passed to NReco always contains the full set of row dimensions.
    // Only the prefix through Depth belongs to the row's drill-down/filter key.
    internal sealed class PivotAxisRow
    {
        public ValueKey Key { get; }
        public int Depth { get; }
        public int Parent { get; }

        internal PivotAxisRow(ValueKey key, int depth, int parent)
        {
            Key = key;
            Depth = depth;
            Parent = parent;
        }
    }

    internal static class PivotHierarchy
    {
        // Culture-equivalent strings can be distinct cube keys. Break ties at
        // each level to keep every parent's children contiguous in the result.
        public static IComparer<ValueKey> KeyOrder(PivotField[] fields = null) =>
            Comparer<ValueKey>.Create((left, right) => Compare(left, right, fields));

        private static int Compare(ValueKey left, ValueKey right, PivotField[] fields)
        {
            for (int i = 0; i < left.DimKeys.Length; i++)
            {
                var x = left.DimKeys[i];
                var y = right.DimKeys[i];
                if (Equals(x, y)) continue;
                if (x == DBNull.Value) return -1;
                if (y == DBNull.Value) return 1;
                int result = fields == null
                    ? StringComparer.CurrentCulture.Compare((string)x, (string)y)
                    : PivotPresentation.CompareLabels(x, y, fields[i]);
                return result != 0 ? result : string.CompareOrdinal((string)x, (string)y);
            }
            return 0;
        }

        // Emit a parent just before its first child. Key.Empty asks NReco to
        // merge aggregate states over that dimension, including for DISTINCT
        // and weighted averages. It is distinct from a real SQL null or blank.
        internal static IEnumerable<PivotAxisRow> Enumerate(ValueKey[] leaves, bool subtotals)
        {
            if (leaves.Length == 0) yield break;
            int levels = leaves[0].DimKeys.Length;
            var parents = new int[levels];
            parents[0] = -1;
            object[] previous = null;
            int ordinal = 0;
            foreach (var leaf in leaves)
            {
                if (subtotals)
                {
                    int shared = 0;
                    while (previous != null && shared < levels - 1 && Equals(previous[shared], leaf.DimKeys[shared]))
                        shared++;
                    for (int depth = shared + 1; depth < levels; depth++)
                    {
                        var prefix = (object[])leaf.DimKeys.Clone();
                        for (int i = depth; i < levels; i++) prefix[i] = Key.Empty;
                        parents[depth] = ordinal++;
                        yield return new PivotAxisRow(new ValueKey(prefix), depth, parents[depth - 1]);
                    }
                }
                yield return new PivotAxisRow(leaf, levels, subtotals ? parents[levels - 1] : -1);
                ordinal++;
                previous = leaf.DimKeys;
            }
        }
    }
}
