using System;
using System.Data;

namespace AxialSqlTools
{
    internal static class StorageTests
    {
        public static void Run()
        {
            var previous = Sample();
            var current = previous.Copy();
            Check(HealthStorage.Summarize(null, null).Rows.Count == 0, "Missing storage sample");
            var initial = HealthStorage.Summarize(current, null);
            Check(initial.Rows.Count == 2, "Mounts must stay separate even if their labels match");
            var log = initial.Rows[0];
            Check((int)log["FileCount"] == 2 && (double)log["CapacityGB"] == 400 && (double)log["FreeGB"] == 18,
                "Capacity and free space cannot be added across files");
            Check((double)log["UsedGB"] == 382 && (double)log["FreePct"] == 4.5 && (double)log["UsedPct"] == 95.5,
                "Utilization was not computed from total and free space");
            Check(log.IsNull("ReadMs") && log.IsNull("WriteMs"), "The first sample must not use lifetime averages");

            // Two databases share a volume and the same file ID, with very different read counts.
            current.Rows[0]["Reads"] = 101L;
            current.Rows[0]["ReadStallMs"] = 120L;
            current.Rows[1]["Reads"] = 109L;
            current.Rows[1]["ReadStallMs"] = 110L;
            current.Rows[2]["Writes"] = 104L;
            current.Rows[2]["WriteStallMs"] = 107L;
            var summary = HealthStorage.Summarize(current, previous);
            Check((double)summary.Rows[0]["ReadMs"] == 3 && summary.Rows[0].IsNull("WriteMs"),
                "Latency must be weighted by I/O count, with NULL for idle directions");
            Check((double)summary.Rows[1]["WriteMs"] == 1.75 && summary.Rows[1].IsNull("ReadMs"),
                "Write latency must retain fractional milliseconds");

            foreach (var change in new Action<DataTable>[]
            {
                t => t.Rows[0]["ReadStallMs"] = 99L,
                t => t.Rows[0]["Writes"] = 0L,
                t => t.Rows[1]["Reads"] = DBNull.Value,
                t => t.Rows[1]["ServerStart"] = new DateTime(2026, 2, 1),
                t => t.Rows[1]["FileGuid"] = Guid.NewGuid(),
                t => t.Rows[0]["PhysicalName"] = @"L:\New.ldf",
                t => t.Rows[0]["DatabaseId"] = 77,
                t => t.Rows.RemoveAt(1)
            })
            {
                var changed = current.Copy();
                change(changed);
                var resampled = HealthStorage.Summarize(changed, previous);
                Check(resampled.Rows[0].IsNull("ReadMs"), "Missing, changed or reset files require a new baseline");
                Check((double)resampled.Rows[1]["WriteMs"] == 1.75, "Unchanged volume lost its baseline");
            }

            current.Rows[0]["CapacityGB"] = 0d;
            current.Rows[2]["FreeGB"] = DBNull.Value;
            summary = HealthStorage.Summarize(current, previous);
            Check(summary.Rows[0].IsNull("UsedPct") && summary.Rows[1].IsNull("FreePct"),
                "Missing capacity or availability must not imply a full or empty volume");
        }

        private static DataTable Sample()
        {
            var table = new DataTable();
            table.Columns.Add("Volume", typeof(string));
            table.Columns.Add("VolumeLabel", typeof(string));
            table.Columns.Add("CapacityGB", typeof(double));
            table.Columns.Add("FreeGB", typeof(double));
            table.Columns.Add("DatabaseId", typeof(int));
            table.Columns.Add("FileId", typeof(int));
            table.Columns.Add("FileGuid", typeof(Guid));
            table.Columns.Add("PhysicalName", typeof(string));
            table.Columns.Add("ServerStart", typeof(DateTime));
            foreach (string field in new[] { "Reads", "ReadStallMs", "Writes", "WriteStallMs" })
                table.Columns.Add(field, typeof(long));
            var start = new DateTime(2026, 1, 1);
            table.Rows.Add(@"L:\", "SQL", 400d, 18d, 5, 2, Guid.NewGuid(), @"L:\Sales.ldf", start, 100L, 100L, 100L, 100L);
            table.Rows.Add(@"L:\", "SQL", 400d, 18d, 6, 2, Guid.NewGuid(), @"L:\HR.ldf", start, 100L, 100L, 100L, 100L);
            table.Rows.Add(@"L:\Data\", "SQL", 800d, 90d, 5, 1, Guid.NewGuid(), @"L:\Data\Sales.mdf", start, 100L, 100L, 100L, 100L);
            return table;
        }

        private static void Check(bool condition, string message)
        {
            if (!condition) throw new Exception(message);
        }
    }
}
