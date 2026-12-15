using System;
using System.Collections.Generic;
using System.Linq;

namespace AxialSqlTools
{
    // Keep trend points independent of the much larger file, job and session tables.
    internal readonly struct HealthPoint
    {
        internal readonly DateTime At;
        internal readonly double CpuPercent, Batches, IntervalSeconds;
        internal readonly int Active, Blocked;
        internal readonly Dictionary<string, double> WaitSeconds;

        internal HealthPoint(HealthSnapshot sample)
        {
            At = sample.At;
            CpuPercent = sample.CpuPercent;
            Batches = sample.Rates[0];
            Active = sample.Active;
            Blocked = sample.Blocked;
            IntervalSeconds = sample.IntervalSeconds;
            WaitSeconds = sample.WaitSeconds;
        }
    }

    internal sealed class HealthHistory
    {
        private readonly List<HealthSnapshot> samples = new List<HealthSnapshot>();
        private readonly List<HealthPoint> trends = new List<HealthPoint>();
        private readonly int detailBudget;
        internal HealthHistory(int detailBudget = 50000) { this.detailBudget = detailBudget; }
        internal IReadOnlyList<HealthSnapshot> Samples => samples;
        internal HealthSnapshot Last => samples.LastOrDefault();

        // Retain an hour of in-process readings. Never combine different SQL processes.
        internal void Add(HealthSnapshot next)
        {
            if (Last != null && (!next.SameInstance(Last) || next.At <= Last.At))
            {
                samples.Clear();
                trends.Clear();
            }
            trends.RemoveAll(s => next.At - s.At > TimeSpan.FromHours(1));
            trends.Add(new HealthPoint(next));
            samples.Add(next);

            // A busy server can produce hundreds of blocked requests every poll. Count
            // shared tables only once, and always keep at least the latest complete sample.
            var counted = new HashSet<HealthReading>();
            long used = 0;
            void Count(HealthReading data, int cost = 1)
            {
                if (data?.Rows != null && counted.Add(data)) used += (long)data.Rows.Rows.Count * cost;
            }
            for (int i = samples.Count - 1; i >= 0; i--)
            {
                var s = samples[i];
                Count(s.Requests);
                Count(s.Availability);
                Count(s.Files);
                Count(s.Databases);
                Count(s.Jobs, 4); // Includes potentially long job messages.
                Count(s.Backups);
                if (s != next && (used > detailBudget || next.At - s.At > TimeSpan.FromHours(1)))
                {
                    samples.RemoveRange(0, i + 1);
                    break;
                }
            }
        }

        internal bool SustainedCpu(HealthSnapshot end)
        {
            DateTime newer = end.At;
            for (int i = trends.Count - 1; i >= 0; i--)
            {
                var point = trends[i];
                if (point.At > end.At) continue;
                if ((newer - point.At).TotalSeconds > 15 || !(point.CpuPercent >= 85)) return false;
                if ((end.At - point.At).TotalSeconds >= 120) return true;
                newer = point.At;
            }
            return false;
        }

        internal static readonly string[] Groups = { "Locks", "Data I/O", "Log I/O", "Other" };

        internal static int Group(string name)
        {
            if (name.StartsWith("LCK_M_", StringComparison.Ordinal)) return 0;
            if (name.StartsWith("PAGEIOLATCH_", StringComparison.Ordinal) ||
                name == "IO_COMPLETION" || name == "ASYNC_IO_COMPLETION") return 1;
            if (name == "WRITELOG" || name == "LOGBUFFER" || name == "LOG_RATE_GOVERNOR") return 2;
            return 3;
        }

        internal static bool Continuous(HealthSnapshot previous, HealthSnapshot next)
        {
            return next.SameInstance(previous) && next.At > previous.At && (next.At - previous.At).TotalSeconds <= 15;
        }

        internal static void ComputeRates(HealthSnapshot next, HealthSnapshot previous)
        {
            bool valid = Continuous(previous, next);
            next.IntervalSeconds = valid ? (next.At - previous.At).TotalSeconds : 0;
            double seconds = valid ? (next.Counters.At - previous.Counters.At).TotalSeconds : 0;
            next.Rates = HealthSnapshot.CounterNames.Select(column =>
            {
                long? value = next.Counters.First.Number(column);
                long? before = previous?.Counters.First.Number(column);
                return !valid || seconds <= 0 || seconds > 15 || !before.HasValue || !value.HasValue || value < before
                    ? double.NaN : (value.Value - before.Value) / seconds;
            }).ToArray();
        }

        // A counter reset, restart, or failed poll invalidates one interval. Rank only AFTER
        // calculating the differences over all non-idle waits, including new wait types.
        internal static Dictionary<string, double> Delta(Dictionary<string, long> now, Dictionary<string, long> before)
        {
            if (now == null || before == null ||
                before.Any(pair => !now.TryGetValue(pair.Key, out long n) || n < pair.Value)) return null;
            var result = new Dictionary<string, double>(StringComparer.Ordinal);
            foreach (var pair in now)
            {
                before.TryGetValue(pair.Key, out long old);
                if (pair.Value > old) result.Add(pair.Key, (pair.Value - old) / 1000.0);
            }
            return result;
        }

        internal HealthWindow Window(HealthSnapshot end, int minutes) => new HealthWindow(trends, end.At, minutes);
    }

    internal sealed class HealthWindow
    {
        internal readonly DateTime[] Times = new DateTime[60];
        internal readonly double[][][] Plots = new double[5][][];
        internal readonly Dictionary<string, double> Totals = new Dictionary<string, double>(StringComparer.Ordinal);
        private readonly double[] sums = new double[5];
        private readonly double[] weights = new double[5];
        private readonly double[] peaks = new double[5];

        // Statistics use the underlying observations, independent of the plotted resolution.
        // Each valid point has one vote. A wait rate represents a measured interval instead.
        internal double CoveredSeconds => weights[4];
        internal double Average(int metric) => weights[metric] > 0 ? sums[metric] / weights[metric] : double.NaN;
        internal double Peak(int metric) => weights[metric] > 0 ? peaks[metric] : double.NaN;

        private void Observe(int metric, double value, double weight)
        {
            if (weights[metric] == 0 || value > peaks[metric]) peaks[metric] = value;
            sums[metric] += value * weight;
            weights[metric] += weight;
        }

        // Weight each interval by time spent in the bucket. Unsampled time stays empty.
        internal HealthWindow(IEnumerable<HealthPoint> samples, DateTime end, int minutes)
        {
            var start = end.AddMinutes(-minutes);
            for (int i = 0; i < Times.Length; i++) Times[i] = start.AddSeconds((i + 1) * minutes);
            for (int m = 0; m < Plots.Length; m++)
                Plots[m] = Times.Select(_ => m == 4 ? new double[4] : new[] { double.NaN }).ToArray();

            var counts = new int[2, Times.Length];
            void Point(int metric, int bucket, double value)
            {
                if (double.IsNaN(value) || double.IsInfinity(value)) return;
                Observe(metric, value, 1);
                var point = Plots[metric][bucket];
                if (metric < 2)
                {
                    // Average CPU and batch rates using only valid observations.
                    int n = ++counts[metric, bucket];
                    point[0] = n == 1 ? value : point[0] + (value - point[0]) / n;
                }
                else if (double.IsNaN(point[0]) || value > point[0])
                {
                    // A short request or blocking spike must survive later quiet polls.
                    point[0] = value;
                }
            }

            var elapsed = new double[Times.Length];
            foreach (var s in samples)
            {
                if (s.At <= start || s.At > end) continue;
                double right = (s.At - start).TotalSeconds;
                int index = (int)Math.Ceiling(right / minutes) - 1;
                Point(0, index, s.CpuPercent);
                Point(1, index, s.Batches);
                Point(2, index, s.Active);
                Point(3, index, s.Blocked);
                if (s.WaitSeconds == null || s.IntervalSeconds <= 0) continue;
                double left = Math.Max(0, right - s.IntervalSeconds);
                var waits = new double[4];
                foreach (var pair in s.WaitSeconds)
                {
                    Totals.TryGetValue(pair.Key, out double prior);
                    Totals[pair.Key] = prior + pair.Value * (right - left) / s.IntervalSeconds;
                    waits[HealthHistory.Group(pair.Key)] += pair.Value;
                }
                Observe(4, waits.Sum() / s.IntervalSeconds, right - left);
                for (int j = (int)(left / minutes); j <= index; j++)
                {
                    double seconds = Math.Min(right, (j + 1) * minutes) - Math.Max(left, j * minutes);
                    elapsed[j] += seconds;
                    for (int k = 0; k < 4; k++) Plots[4][j][k] += waits[k] * seconds / s.IntervalSeconds;
                }
            }
            for (int i = 0; i < Times.Length; i++)
                for (int k = 0; k < 4; k++)
                    Plots[4][i][k] = elapsed[i] > 0 ? Plots[4][i][k] / elapsed[i] : double.NaN;
        }

        internal double[][] Spark(int metric) => metric == 4
            ? Plots[4].Select(group => new[] { group.Sum() }).ToArray() : Plots[metric];
    }
}
