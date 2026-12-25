using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;

namespace AxialSqlTools
{
    public class StatisticsSummaryResultViewModel
    {
        public string Title { get; set; }

        public ObservableCollection<StatisticsTableSummary> Tables { get; } = new ObservableCollection<StatisticsTableSummary>();
        public string CapturedAtText { get; set; }
        public string SourceText { get; set; }
        public string TotalReadsText { get; set; }
        public string TotalElapsedText { get; set; }
        public string TotalCpuText { get; set; }
        public string QueryTextPreview { get; set; }
        public bool HasTableData => Tables.Count > 0;
        public string TableStatusMessage { get; set; }
        public bool ShowTableStatus => !string.IsNullOrWhiteSpace(TableStatusMessage);

        internal static StatisticsSummaryResultViewModel Create(string title, StatisticsSummaryStoreResult storeResult)
        {
            var result = new StatisticsSummaryResultViewModel
            {
                Title = title,
                CapturedAtText = "-",
                SourceText = "-",
                TotalReadsText = "-",
                TotalElapsedText = "-",
                TotalCpuText = "-",
                QueryTextPreview = string.Empty,
            };

            if (storeResult == null)
            {
                result.TableStatusMessage = title == "Latest result"
                    ? "Execute a query to see statistics summary"
                    : "No previous result";
                return result;
            }

            if (storeResult.Status != StatisticsSummaryCaptureStatus.Success)
            {
                result.TableStatusMessage = BuildStatusMessage(storeResult.Status, title);
                return result;
            }

            var summary = storeResult.Summary;
            if (summary == null || !summary.HasData)
            {
                result.TableStatusMessage = "Failed to retrieve data";
                return result;
            }

            foreach (var table in summary.Tables.OrderByDescending(table => table.TotalReads))
            {
                result.Tables.Add(table);
            }

            result.CapturedAtText = summary.CapturedAt.ToString("yyyy-MM-dd HH:mm:ss");
            result.SourceText = BuildSourceText(summary);
            result.TotalReadsText = summary.TotalReads.ToString("N0");
            result.TotalElapsedText = FormatMilliseconds(summary.TotalElapsedMilliseconds);
            result.TotalCpuText = FormatMilliseconds(summary.TotalCpuMilliseconds);
            result.QueryTextPreview = summary.QueryText ?? string.Empty;

            if (!result.HasTableData)
            {
                result.TotalReadsText = "-";
                result.TableStatusMessage = "SET STATISTICS IO ON to see read summary";
            }

            return result;
        }

        private static string BuildStatusMessage(StatisticsSummaryCaptureStatus status, string title)
        {
            switch (status)
            {
                case StatisticsSummaryCaptureStatus.Loading:
                    return "Loading latest statistics output...";
                case StatisticsSummaryCaptureStatus.StatisticsDisabled:
                    return "STATISTICS IO / TIME not turned on";
                case StatisticsSummaryCaptureStatus.Failed:
                    return "Failed to retrieve data";
                default:
                    return title == "Latest result"
                        ? "Execute a query to see statistics summary"
                        : "No previous result";
            }
        }

        private static string BuildSourceText(StatisticsSummary summary)
        {
            if (string.IsNullOrWhiteSpace(summary.DataSource) && string.IsNullOrWhiteSpace(summary.DatabaseName))
            {
                return "-";
            }

            if (string.IsNullOrWhiteSpace(summary.DatabaseName))
            {
                return summary.DataSource;
            }

            return summary.DataSource + " / " + summary.DatabaseName;
        }

        private static string FormatMilliseconds(long? milliseconds)
        {
            if (!milliseconds.HasValue)
            {
                return "-";
            }

            if (milliseconds.Value >= 1000)
            {
                return (milliseconds.Value / 1000d).ToString("0.00") + " s";
            }

            return milliseconds.Value.ToString("N0") + " ms";
        }
    }

    public sealed class StatisticsComparisonRow
    {
        public string TableName { get; set; }
        public long? Scans { get; set; }
        public long? Reads { get; set; }
        public long? PriorScans { get; set; }
        public long? PriorReads { get; set; }
        public long? Change { get; set; }
    }

    public sealed class StatisticsSummaryViewModel : INotifyPropertyChanged
    {
        private StatisticsSummaryStoreResult pinned;
        private StatisticsSummaryStoreResult latest;
        public ObservableCollection<StatisticsSummaryResultViewModel> Results { get; } =
            new ObservableCollection<StatisticsSummaryResultViewModel>();
        public ObservableCollection<StatisticsComparisonRow> Rows { get; private set; }
        public bool IsLoading { get; private set; }
        public bool CanPin => pinned != null || (!IsLoading && Usable(latest));
        public string PinLabel => pinned != null ? "Unpin baseline" : "Pin latest as baseline";
        public string ComparisonLabel => pinned != null ? "Pinned" : "Previous";
        public bool HasBaseline { get; private set; }
        public bool CompareReads { get; private set; }
        public string ReadDelta { get; private set; }
        public string ElapsedDelta { get; private set; }
        public string CpuDelta { get; private set; }
        public string Status { get; private set; }
        public string SourceHint { get; private set; }

        public StatisticsSummaryViewModel() { RefreshFromStore(); }

        public void ToggleBaseline()
        {
            if (!CanPin) return;
            pinned = pinned == null ? latest : null;
            RefreshFromStore();
        }

        private static bool Usable(StatisticsSummaryStoreResult capture) =>
            capture?.Status == StatisticsSummaryCaptureStatus.Success && capture.Summary?.HasData == true;

        internal static string Delta(long? current, long? prior, string unit = "")
        {
            if (!current.HasValue || !prior.HasValue) return "-";
            decimal difference = (decimal)current.Value - prior.Value;
            string amount = difference.ToString("+#,0;-#,0;0") + unit;
            if (prior.Value <= 0 || difference == 0) return amount;
            return amount + " (" + (difference / prior.Value).ToString("+0.#%;-0.#%;0%") + ")";
        }

        public void RefreshFromStore()
        {
            var state = StatisticsSummaryStore.GetState();
            IsLoading = state.IsLoading;
            latest = state.Results?.FirstOrDefault();
            var prior = pinned ?? state.Results?.ElementAtOrDefault(1);
            // A pinned capture only needs one panel until the next execution.
            HasBaseline = Usable(prior) && !ReferenceEquals(prior.Summary, latest?.Summary);
            var current = Usable(latest) ? latest.Summary : null;
            var baseline = HasBaseline ? prior.Summary : null;
            CompareReads = current?.Tables.Count > 0 && baseline?.Tables.Count > 0;
            Results.Clear();
            var active = StatisticsSummaryResultViewModel.Create("Latest result", latest);
            Results.Add(active);
            if (HasBaseline) Results.Add(StatisticsSummaryResultViewModel.Create(ComparisonLabel, prior));
            Status = active.TableStatusMessage ?? string.Empty;
            if (pinned != null && !HasBaseline && current != null) Status = "Baseline pinned. Run another query to compare.";
            SourceHint = current != null && baseline != null &&
                (!string.Equals(current.DataSource, baseline.DataSource, StringComparison.OrdinalIgnoreCase) ||
                 !string.Equals(current.DatabaseName, baseline.DatabaseName, StringComparison.OrdinalIgnoreCase))
                ? "The captures come from different servers or databases. Read counts are matched by table name." : string.Empty;
            ReadDelta = CompareReads ? Delta(current.TotalReads, baseline.TotalReads) : "-";
            ElapsedDelta = Delta(current?.TotalElapsedMilliseconds, baseline?.TotalElapsedMilliseconds, " ms");
            CpuDelta = Delta(current?.TotalCpuMilliseconds, baseline?.TotalCpuMilliseconds, " ms");

            var rows = new System.Collections.Generic.Dictionary<string, StatisticsComparisonRow>(StringComparer.OrdinalIgnoreCase);
            if (current != null)
                foreach (var t in current.Tables)
                    rows[t.TableName] = new StatisticsComparisonRow { TableName = t.TableName, Reads = t.TotalReads, Scans = t.ScanCount };
            if (baseline != null)
                foreach (var t in baseline.Tables)
                {
                    if (!rows.TryGetValue(t.TableName, out var row))
                        rows.Add(t.TableName, row = new StatisticsComparisonRow { TableName = t.TableName });
                    row.PriorReads = t.TotalReads;
                    row.PriorScans = t.ScanCount;
                }
            if (CompareReads)
                foreach (var row in rows.Values)
                    row.Change = (row.Reads ?? 0L) - (row.PriorReads ?? 0L);
            Rows = new ObservableCollection<StatisticsComparisonRow>(rows.Values.OrderByDescending(row => row.Reads)
                .ThenByDescending(row => row.PriorReads).ThenBy(row => row.TableName));
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(string.Empty));
        }

        public event PropertyChangedEventHandler PropertyChanged;
    }
}
