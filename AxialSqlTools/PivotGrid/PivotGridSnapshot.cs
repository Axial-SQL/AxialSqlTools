using Microsoft.SqlServer.Management.QueryExecution;
using Microsoft.SqlServer.Management.UI.Grid;
using Microsoft.VisualStudio.Shell;
using System;
using System.Data;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace AxialSqlTools.PivotGrid
{
    internal static class PivotGridSnapshot
    {
        // Bound additional memory inside the SSMS process. Never silently sample a result.
        internal const int MaxRows = 1000000;
        internal const int MaxCells = 5000000;
        internal const long MaxCharacters = 64000000;

        public static async Task<PivotSnapshot> CaptureAsync(IGridControl grid, CancellationToken cancellation,
            Action<int, int> progress)
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellation);
            cancellation.ThrowIfCancellationRequested();
            var storage = grid.GridStorage ?? throw new InvalidOperationException("The source grid is no longer available.");
            // The standard SSMS storage type exposes this public completion
            // property, but it is not part of the grid storage interface.
            if (GridAccess.GetProperty(storage, "StoredAllData") is false)
                throw new InvalidOperationException("Wait for the result grid to finish loading before opening Pivot Grid.");
            long rowCount = storage.NumRows();
            int columnCount = grid.ColumnsNumber - 1; // The first grid column contains row numbers.
            if (rowCount <= 0 || columnCount <= 0)
                throw new InvalidOperationException("The result grid is empty. Run a query first.");
            if (rowCount > MaxRows || rowCount * columnCount > MaxCells)
                throw new InvalidOperationException("This grid is too large to snapshot. Reduce the query to at most 1,000,000 rows and 5,000,000 cells.");

            // SSMS query grids expose typed, already-captured values. Other storage
            // implementations keep the legacy displayed-text path for the entire grid.
            var result = storage as IGridResultSet;
            // SSMS can show several physical FOR XML/JSON chunks as one grid row.
            // Reading the first chunk would silently create a partial snapshot.
            if (result != null && result.TotalNumberOfRows != rowCount)
                throw new InvalidOperationException("The grid combines several source rows. Select tabular results before opening Pivot Grid.");
            DataTable GetSchema() => result != null
                ? result.GetSchemaRow(0)?.Table
                : GridAccess.GetNonPublicField(storage, "m_schemaTable") as DataTable;
            var schema = GetSchema();
            if (schema == null || schema.Rows.Count != columnCount || !schema.Columns.Contains("DataType"))
                throw new InvalidOperationException("SSMS did not expose the result column types. Finish the query and try again.");

            void EnsureUnchanged()
            {
                if (!ReferenceEquals(grid.GridStorage, storage) || grid.ColumnsNumber != columnCount + 1 ||
                    storage.NumRows() != rowCount || (result != null && result.TotalNumberOfRows != rowCount) ||
                    !ReferenceEquals(GetSchema(), schema))
                    throw new InvalidOperationException("The result grid changed while copying. Wait for the query to finish and open Pivot Grid again.");
            }

            var fields = new PivotField[columnCount];
            for (int column = 0; column < columnCount; column++)
            {
                cancellation.ThrowIfCancellationRequested();
                grid.GetHeaderInfo(column + 1, out var name, out System.Drawing.Bitmap _);
                fields[column] = new PivotField(column, name, schema.Rows[column]["DataType"] as Type);
            }
            var values = new PivotCaptureValues(fields, storage.GetCellDataAsString,
                result == null ? null : new Func<long, int, object>(result.GetCellData));
            var rows = new string[(int)rowCount][];
            long characters = 0;
            var slice = Stopwatch.StartNew();
            for (int row = 0; row < rows.Length; row++)
            {
                rows[row] = new string[columnCount];
                for (int column = 0; column < columnCount; column++)
                {
                    // Wide results also need to yield partway through a row.
                    if ((column & 63) == 0)
                    {
                        cancellation.ThrowIfCancellationRequested();
                        if (slice.ElapsedMilliseconds >= 16)
                        {
                            progress(row, rows.Length);
                            await Dispatcher.Yield(DispatcherPriority.Background);
                            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync(cancellation);
                            cancellation.ThrowIfCancellationRequested();
                            EnsureUnchanged();
                            slice.Restart();
                        }
                    }

                    string value = values.Read(row, column);
                    rows[row][column] = value;
                    characters += value?.Length ?? 0;
                    if (characters > MaxCharacters)
                        throw new InvalidOperationException("The grid contains too much text to snapshot. Select fewer rows or columns in SQL.");
                }
            }
            cancellation.ThrowIfCancellationRequested();
            EnsureUnchanged();
            return new PivotSnapshot(fields, rows, hasTypedValues: result != null);
        }
    }
}
