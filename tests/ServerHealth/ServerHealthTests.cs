using AxialSqlTools;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;

internal static class ServerHealthTests
{
    private static readonly DateTime Start = new DateTime(2026, 1, 1, 23, 59, 0, DateTimeKind.Utc);

    private static void Main()
    {
        Rates();
        WaitDeltas();
        SameBucketSpikes();
        WeightedWindow();
        HistoryRollover();
        Retention();
        Freshness();
        Snapshot();
        StorageTests.Run();
        OperationsTests.Run();
        Console.WriteLine("Server Health tests passed.");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static void Near(double actual, double expected, string message) =>
        Require(Math.Abs(actual - expected) < 0.000001, $"{message}. Expected {expected}, got {actual}.");

    private static DataTable Table(params string[] columns)
    {
        var table = new DataTable();
        foreach (string column in columns) table.Columns.Add(column, typeof(object));
        return table;
    }

    private static HealthSnapshot Sample(int second, long total = 100, long startTicks = 1)
    {
        DateTime at = Start.AddSeconds(second);
        var core = Table("ServerName", "ServiceName", "StartTicks", "ActiveRequests", "BlockedRequests",
            "ProductVersion", "LongestWaitSeconds", "OnlineDatabases", "TotalDatabases");
        core.Rows.Add("host", "instance", startTicks, 10, 3, "16.0", 80, 8, 8);
        var counters = Table(HealthSnapshot.CounterNames.Concat(new[] { "GrantsPending" }).ToArray());
        counters.Rows.Add(Enumerable.Repeat<object>(total, counters.Columns.Count).ToArray());
        var sample = new HealthSnapshot
        {
            Core = new HealthReading(at, core),
            Counters = new HealthReading(at, counters),
            CollectionMs = 20
        };
        HealthHistory.ComputeRates(sample, null);
        return sample;
    }

    private static void Rates()
    {
        var first = Sample(0);
        Require(first.Rates.All(double.IsNaN), "First poll incorrectly reported rates.");
        var next = Sample(5, 110);
        next.Counters = new HealthReading(Start.AddSeconds(4), next.Counters.Rows);
        next.Counters.First["Compilations"] = 1L;
        next.Counters.First["PageReads"] = DBNull.Value;
        next.Counters.First["PageWrites"] = 100L;
        HealthHistory.ComputeRates(next, first);
        Near(next.IntervalSeconds, 5, "Sample interval");
        Near(next.Rates[0], 2.5, "Fractional batch rate based on counter capture time");
        Require(double.IsNaN(next.Rates[1]) && double.IsNaN(next.Rates[2]), "Reset or missing counter was graphed.");
        Near(next.Rates[3], 0, "Unchanged counter");

        foreach (var invalid in new[] { Sample(0), Sample(-1), Sample(16), Sample(5, 120, 2) })
        {
            HealthHistory.ComputeRates(invalid, first);
            Require(invalid.IntervalSeconds == 0 && invalid.Rates.All(double.IsNaN),
                "Duplicate, out-of-order, stale or restarted sample contributed rates.");
        }
        var failed = Sample(4);
        failed.Counters = new HealthReading(failed.At, null, "Unavailable");
        HealthHistory.ComputeRates(failed, first);
        Require(failed.Rates.All(double.IsNaN), "Missing counters produced false zero rates.");
    }

    private static void WaitDeltas()
    {
        var old = new Dictionary<string, long> { ["LCK_M_S"] = 2000, ["WRITELOG"] = 10000 };
        var now = new Dictionary<string, long>(old) { ["LCK_M_S"] = 2250, ["PAGEIOLATCH_SH"] = 800 };
        var delta = HealthHistory.Delta(now, old);
        Near(delta["LCK_M_S"], 0.25, "Wait milliseconds converted to seconds");
        Near(delta["PAGEIOLATCH_SH"], 0.8, "New wait type");
        Require(!delta.ContainsKey("WRITELOG"), "Unchanged wait was included.");
        Require(HealthHistory.Delta(now, null) == null && HealthHistory.Delta(null, old) == null, "Missing wait baseline");
        now["WRITELOG"] = 1;
        Require(HealthHistory.Delta(now, old) == null, "Wait clear produced a misleading partial delta.");
        now.Remove("WRITELOG");
        Require(HealthHistory.Delta(now, old) == null, "Vanished wait type was ignored.");
        Require(HealthHistory.Group("LCK_M_U") == 0 && HealthHistory.Group("IO_COMPLETION") == 1 &&
            HealthHistory.Group("LOGBUFFER") == 2 && HealthHistory.Group("SOS_SCHEDULER_YIELD") == 3, "Wait classification");
    }

    private static void SameBucketSpikes()
    {
        HealthSnapshot Point(int second, int? cpu, double batches, int active, int blocked)
        {
            var sample = Sample(second);
            var metrics = Table("CpuPercent", "SampleAgeSeconds");
            metrics.Rows.Add(cpu, 1);
            sample.Cpu = new HealthReading(sample.At, metrics);
            sample.Rates[0] = batches;
            sample.Server["ActiveRequests"] = active;
            sample.Server["BlockedRequests"] = blocked;
            return sample;
        }

        var readings = new[]
        {
            Point(1, 80, 100, 100, 75), Point(2, 20, 20, 20, 3),
            Point(5, null, double.NaN, 0, 0), Point(10, 10, 30, 12, 2)
        };
        var window = new HealthWindow(readings.Select(s => new HealthPoint(s)), Start.AddMinutes(5), 5);
        Near(window.Plots[0][0][0], 50, "CPU bucket ignores missing observations");
        Near(window.Plots[1][0][0], 60, "Batch rate bucket mean");
        Near(window.Plots[2][0][0], 100, "Peak active requests before a quiet poll");
        Near(window.Plots[3][0][0], 75, "Peak blocked requests before a quiet poll");
        Near(window.Average(0), 110.0 / 3, "CPU mean across observations");
        Near(window.Peak(0), 80, "CPU peak before averaging");
        Near(window.Average(1), 50, "Batch rate average across unequal buckets");
        Near(window.Peak(1), 100, "Batch rate peak before averaging");
        Near(window.Average(2), 33, "Active request mean across observations");
        Near(window.Average(3), 20, "Blocked request mean across observations");
        Near(window.Peak(3), 75, "Blocked request peak");
        Require(window.CoveredSeconds == 0 && double.IsNaN(window.Average(4)) && double.IsNaN(window.Peak(4)),
            "A window without valid wait deltas reported zero waits.");
        var empty = new HealthWindow(readings.Select(s => new HealthPoint(s)), Start.AddMinutes(15), 5);
        Require(Enumerable.Range(0, 5).All(i => double.IsNaN(empty.Average(i)) && double.IsNaN(empty.Peak(i))),
            "A window without readings produced statistics.");
    }

    private static void WeightedWindow()
    {
        var history = new HealthHistory();
        // Five-minute window, five-second buckets. The first interval overlaps the left edge by two seconds.
        var first = Sample(2);
        first.IntervalSeconds = 6;
        first.WaitSeconds = new Dictionary<string, double> { ["LCK_M_U"] = 18 };
        var second = Sample(8);
        second.IntervalSeconds = 6;
        second.WaitSeconds = new Dictionary<string, double>
            { ["PAGEIOLATCH_SH"] = 6, ["WRITELOG"] = 12, ["THREADPOOL"] = 3 };
        var idle = Sample(15);
        idle.IntervalSeconds = 5;
        idle.WaitSeconds = new Dictionary<string, double>();
        var end = Sample(300);
        var later = Sample(305);
        later.IntervalSeconds = 5;
        later.WaitSeconds = new Dictionary<string, double> { ["WRITELOG"] = 900 };
        foreach (var sample in new[] { first, second, idle, end, later }) history.Add(sample);

        var window = history.Window(end, 5);
        Require(window.Times.Length == 60 && window.Times[0] == Start.AddSeconds(5) && window.Times.Last() == end.At,
            "Historical selection followed the newest poll.");
        Near(window.Totals["LCK_M_U"], 6, "Partial interval before the window");
        Near(window.Totals["WRITELOG"], 12, "Future samples excluded");
        Near(window.CoveredSeconds, 13, "Wait coverage includes idle time and excludes gaps and clipped seconds");
        Near(window.Average(4), 27.0 / 13, "Duration-weighted wait average");
        Near(window.Peak(4), 3.5, "Wait rate peak");
        Near(window.Plots[4][0][0], 1.2, "Two seconds of lock waits across five sampled seconds");
        Near(window.Plots[4][0][1], 0.6, "Three seconds of data I/O across five sampled seconds");
        Near(window.Plots[4][1][2], 2, "Unobserved seconds excluded from denominator");
        Near(window.Spark(4)[0][0], 3.3, "Stacked wait rate");
        Near(second.WaitRate, 3.5, "Snapshot wait rate");
        Near(window.Spark(4)[2][0], 0, "Idle interval");
        Require(double.IsNaN(window.Spark(4)[3][0]) && double.IsNaN(window.Plots[2][3][0]), "Unsampled bucket filled.");
        Near(window.Plots[3].Last()[0], 3, "Right edge included");
        foreach (int minutes in new[] { 5, 15, 60 })
        {
            var times = history.Window(end, minutes).Times;
            Require(times[1] - times[0] == TimeSpan.FromSeconds(minutes) && times.Last() == end.At, "Window resolution");
        }
    }

    private static void HistoryRollover()
    {
        var history = new HealthHistory();
        history.Add(Sample(0));
        history.Add(Sample(10));
        history.Add(Sample(3601));
        Require(history.Samples.Count == 2 && history.Samples[0].At == Start.AddSeconds(10), "One-hour eviction");
        history.Add(Sample(3602, startTicks: 2));
        Require(history.Samples.Count == 1, "History crossed a SQL restart.");
        var different = Sample(3603, startTicks: 2);
        different.Server["ServiceName"] = "named";
        history.Add(different);
        Require(history.Samples.Count == 1 && history.Last == different, "History crossed a named instance switch.");
        var earlier = Sample(3599, startTicks: 2);
        earlier.Server["ServiceName"] = "named";
        history.Add(earlier);
        Require(history.Samples.Count == 1 && history.Last == earlier, "Clock reversal retained future data.");
    }

    private static void Retention()
    {
        var history = new HealthHistory(3);
        var shared = Table("Volume");
        shared.Rows.Add("D");
        shared.Rows.Add("L");
        var files = new HealthReading(Start, shared);
        var cpu = Table("CpuPercent", "SampleAgeSeconds");
        cpu.Rows.Add(86, 1);
        for (int n = 0; n <= 12; n++)
        {
            var sample = Sample(n * 10);
            sample.Files = files;
            sample.Cpu = new HealthReading(sample.At, cpu);
            history.Add(sample);
        }
        Require(history.Samples.Count == 13, "Shared file snapshots counted repeatedly.");
        Require(history.SustainedCpu(history.Last), "Sustained CPU threshold ignored.");
        var latest = Sample(125);
        latest.Files = new HealthReading(latest.At, shared.Copy());
        history.Add(latest);
        Require(history.Samples.Count == 1 && history.Last == latest, "Old detail rows evicted incorrectly.");
        Near(history.Window(latest, 5).Peak(0), 86, "Trimming detail destroyed trend points");
        Require(!history.SustainedCpu(latest), "Unavailable CPU data sustained an alert.");
    }

    private static void Freshness()
    {
        var sample = Sample(10);
        var cpu = Table("CpuPercent", "SampleAgeSeconds");
        cpu.Rows.Add(33, 170);
        sample.Cpu = new HealthReading(Start, cpu);
        Near(sample.CpuPercent, 33, "CPU freshness boundary");
        cpu.Rows[0]["SampleAgeSeconds"] = 171;
        Require(double.IsNaN(sample.CpuPercent), "Cached CPU stayed fresh beyond three minutes.");
        cpu.Rows[0]["SampleAgeSeconds"] = -1;
        Require(double.IsNaN(sample.CpuPercent), "Future CPU accepted.");
        var error = new HealthReading(Start, null, "Unavailable");
        Require(!error.Due(Start.AddSeconds(29), 5) && error.Due(Start.AddSeconds(30), 5), "Error retry delay");
        Require(!error.Due(Start.AddSeconds(31), 60) && error.Due(Start.AddSeconds(-1), 60), "Slow refresh or clock change");
    }

    private static void Snapshot()
    {
        var sample = Sample(10);
        var requests = Table("SessionId", "IsHeadBlocker", "HeadBlockerId", "Status", "OpenTransactions");
        requests.Rows.Add(80, true, 80, "running", 1);
        requests.Rows.Add(87, true, 87, "sleeping", 1);
        requests.Rows.Add(90, false, 80, "suspended", 0);
        requests.Rows.Add(91, false, 87, "suspended", 0);
        requests.Rows.Add(92, false, 87, "suspended", 0);
        sample.Requests = new HealthReading(sample.At, requests);
        Require(sample.Head.Number("SessionId") == 87 && sample.Active == 10 && sample.Blocked == 3, "Head blocker or request totals");
        var volumes = Table("Volume", "FreePct", "FreeGB");
        volumes.Rows.Add("unknown", DBNull.Value, DBNull.Value);
        volumes.Rows.Add("data", 10d, 40d);
        sample.Storage = new HealthReading(sample.At, volumes);
        Require(!sample.LowSpace, "Missing free space treated as zero.");
        volumes.Rows.Add("log", 4.5d, 18d);
        Require(sample.LowSpace && sample.LowestSpace.Str("Volume") == "log", "Lowest volume");
        var replicas = Table("Suspended", "Connection", "Health", "DatabaseHealth");
        replicas.Rows.Add(true, "CONNECTED", "HEALTHY", "HEALTHY");
        sample.Availability = new HealthReading(sample.At, replicas);
        Require(sample.AgIssue, "Suspended database treated as healthy.");
        var files = Table("Volume", "PhysicalName");
        files.Rows.Add("log", @"L:\internal.ldf");
        sample.Files = new HealthReading(sample.At, files);
        sample.Databases = new HealthReading(sample.At, null, "Database access denied");
        sample.TempDb = new HealthReading(sample.At, null, "Tempdb timeout");
        sample.Jobs = new HealthReading(sample.At, Table("JobId", "Result"));
        sample.Backups = new HealthReading(sample.At, null, "Backup access denied");
        sample.WaitError = "private diagnostic";
        string errors = sample.Errors();
        Require(new[] { sample.Databases.Error, sample.TempDb.Error, sample.Backups.Error, sample.WaitError }.All(errors.Contains),
            "Independent failure details unavailable in dashboard.");
        string report = sample.Report(24, 60, "Paused");
        Require(report.Contains("Paused") && report.Contains("87") && report.Contains("SQL Agent") &&
            !report.Contains(sample.WaitError) && !report.Contains("internal.ldf"),
            "Shared summary lost state or disclosed internal details.");
    }
}
