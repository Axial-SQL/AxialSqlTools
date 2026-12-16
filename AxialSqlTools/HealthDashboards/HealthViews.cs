using System;
using System.Data;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Threading.Tasks;
using static AxialSqlTools.HealthData;

namespace AxialSqlTools
{
    public partial class HealthDashboard_ServerControl
    {
        private static readonly string[] TileNames = { "SQL CPU", "Batches/sec", "Active requests", "Blocked", "Waits (s/s)" };
        private static readonly string[] Titles = { "SQL process CPU", "Batch requests", "Active requests", "Blocked requests", "Wait time by category" };
        private static readonly string[] Units = { "%", "/s", "", "", " s/s" };
        private readonly HealthChart[] sparks = new HealthChart[5];
        private readonly TextBlock[] figures = new TextBlock[5];
        private readonly Button[] keys = new Button[HealthHistory.Groups.Length];
        private readonly Button[] checkButtons = new Button[6];
        private readonly TextBlock[] checkValues = new TextBlock[6];
        private readonly TextBlock[] checkIcons = new TextBlock[6];

        private void InitializeViews()
        {
            for (int i = 0; i < TileNames.Length; i++)
            {
                var tile = new RadioButton { Style = (Style)FindResource("MetricChoice"), Padding = new Thickness(11, 9, 11, 10) };
                var contents = new StackPanel();
                contents.Children.Add(new TextBlock { Text = TileNames[i], TextWrapping = TextWrapping.Wrap });
                var row = new DockPanel { Margin = new Thickness(0, 5, 0, 0) };
                figures[i] = new TextBlock { FontWeight = FontWeights.SemiBold, FontSize = 22, Margin = new Thickness(0, 0, 8, 0) };
                sparks[i] = new HealthChart { Height = 26, MaxWidth = 105 };
                row.Children.Add(figures[i]);
                row.Children.Add(sparks[i]);
                contents.Children.Add(row);
                tile.Content = contents;
                Tiles.Children.Add(tile);
                tile.IsChecked = metric == i;
            }
            for (int i = 0; i < keys.Length; i++)
            {
                int group = i;
                keys[i] = new Button { Style = (Style)FindResource("InlineValue"), FontSize = 12, Padding = new Thickness(4, 3, 4, 3) };
                keys[i].Click += (sender, e) => { Chart.ToggleSeries(group); ShowLegend(); };
                Legend.Children.Add(keys[i]);
            }
            ShowLegend();
            string[] names = { "Log / data space", "Databases", "Memory", "Always On", "Agent jobs", "Backups" };
            Page[] pages = { Page.Storage, Page.Instance, Page.Instance, Page.Availability, Page.Operations, Page.Operations };
            for (int i = 0; i < names.Length; i++)
            {
                Page destination = pages[i];
                var button = new Button { Style = (Style)FindResource("InlineValue"), Padding = new Thickness(0), MinHeight = 40 };
                var row = new DockPanel();
                checkIcons[i] = new TextBlock { VerticalAlignment = VerticalAlignment.Center, FontSize = 15, Margin = new Thickness(10, 0, 7, 0) };
                row.Children.Add(checkIcons[i]);
                var label = new TextBlock { Text = names[i], VerticalAlignment = VerticalAlignment.Center };
                row.Children.Add(label);
                var arrow = new TextBlock { Text = "›", FontSize = 17, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(7, 0, 10, 0) };
                DockPanel.SetDock(arrow, Dock.Right);
                row.Children.Add(arrow);
                checkValues[i] = new TextBlock { VerticalAlignment = VerticalAlignment.Center, FontSize = 12, TextAlignment = TextAlignment.Right,
                    TextTrimming = TextTrimming.CharacterEllipsis, Margin = new Thickness(6, 3, 0, 3) };
                row.Children.Add(checkValues[i]);
                button.Content = row;
                button.Click += (sender, e) => Go(destination);
                checkButtons[i] = button;
                Checks.Children.Add(button);
            }
            InitializeGrids();
        }

        private static void Column(DataGrid grid, string property, string label, int width = 105, string format = null)
        {
            var style = new Style(typeof(TextBlock));
            style.Setters.Add(new Setter(VerticalAlignmentProperty, VerticalAlignment.Center));
            style.Setters.Add(new Setter(MarginProperty, new Thickness(7, 0, 7, 0)));
            style.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
            style.Setters.Add(new Setter(ToolTipProperty, new Binding("Text") { RelativeSource = RelativeSource.Self }));
            if (format != null) style.Setters.Add(new Setter(TextBlock.TextAlignmentProperty, TextAlignment.Right));
            grid.Columns.Add(new DataGridTextColumn
            {
                Header = label, MinWidth = width, Width = new DataGridLength(width, DataGridLengthUnitType.Star),
                SortMemberPath = property, ElementStyle = style,
                Binding = new Binding(property) { Mode = BindingMode.OneWay, StringFormat = format, TargetNullValue = "N/A" }
            });
        }

        private void InitializeGrids()
        {
            Column(Sessions, "SessionId", "Session", 82);
            Column(Sessions, "BlockerId", "Blocked by", 91);
            Column(Sessions, "HeadBlockerId", "Chain root", 86);
            Column(Sessions, "DatabaseName", "Database", 120);
            Column(Sessions, "Status", "Status", 90);
            Column(Sessions, "WaitType", "Wait", 134);
            Column(Sessions, "WaitMs", "Wait ms", 88, "N0");
            Column(Sessions, "CpuMs", "CPU ms", 90, "N0");
            Column(Sessions, "LogicalReads", "Logical reads", 115, "N0");
            Column(Sessions, "ElapsedMs", "Elapsed ms", 98, "N0");
            Column(WaitGrid, "Name", "Wait type", 210);
            Column(WaitGrid, "Group", "Category");
            Column(WaitGrid, "Seconds", "Seconds", 98, "N2");
            Column(WaitGrid, "Share", "Share", 85, "P1");
            Column(Volumes, "Volume", "Volume", 108);
            Column(Volumes, "VolumeLabel", "Label", 106);
            Column(Volumes, "CapacityGB", "Size GB", 86, "N1");
            Column(Volumes, "UsedPct", "Used %", 82, "N1");
            Column(Volumes, "FreeGB", "Free GB", 85, "N2");
            Column(Volumes, "FreePct", "Free %", 78, "N1");
            Column(Volumes, "ReadMs", "Read ms", 85, "N2");
            Column(Volumes, "WriteMs", "Write ms", 85, "N2");
            Column(Files, "DatabaseName", "Database", 115);
            Column(Files, "LogicalName", "File", 125);
            Column(Files, "FileType", "Type", 65);
            Column(Files, "SizeGB", "Size GB", 84, "N2");
            Column(Files, "LogReuseWait", "Log reuse wait", 165);
            Column(Files, "PhysicalName", "Path", 230);
            Column(Replicas, "GroupName", "Group", 120);
            Column(Replicas, "Replica", "Replica", 155);
            Column(Replicas, "Role", "Role", 100);
            Column(Replicas, "Connection", "Connection", 113);
            Column(Replicas, "Health", "Health", 120);
            Column(Replicas, "CommitMode", "Commit", 164);
            Column(Replicas, "FailoverMode", "Failover", 109);
            Column(AgDatabases, "DatabaseName", "Database", 118);
            Column(AgDatabases, "SyncState", "Sync state", 152);
            Column(AgDatabases, "DatabaseHealth", "Health", 102);
            Column(AgDatabases, "SendKB", "Send KB", 86, "N0");
            Column(AgDatabases, "RedoKB", "Redo KB", 86, "N0");
            Column(AgDatabases, "LagSeconds", "Lag sec", 83, "N0");
            Column(AgDatabases, "Suspended", "Suspended", 105);
            Column(AgDatabases, "SuspendReason", "Reason", 116);
            Column(Counters, "Memory", "Memory", 174);
            Column(Counters, "Reading", "Value", 100);
            Column(Counters, "Throughput", "Throughput", 154);
            Column(Counters, "Rate", "Per second", 108);
            Column(Databases, "DatabaseName", "Database", 144);
            Column(Databases, "State", "State", 113);
            Column(Databases, "RecoveryModel", "Recovery", 108);
            Column(Databases, "DataKB", "Data KB", 102, "N0");
            Column(Databases, "LogKB", "Log KB", 102, "N0");
            Column(Databases, "LogUsedKB", "Log used KB", 112, "N0");
            Column(JobGrid, "Job", "Job", 195);
            Column(JobGrid, "Start", "Started", 146, "yyyy-MM-dd HH:mm:ss");
            Column(JobGrid, "Duration", "Duration", 96);
            Column(JobGrid, "Result", "Result", 102);
            Column(JobGrid, "Step", "Step", 142);
            Column(Coverage, "Type", "Type", 78);
            Column(Coverage, "Database", "Oldest database", 155);
            Column(Coverage, "Age", "Age", 96);
            Column(Coverage, "Target", "Target", 90);
            Column(Coverage, "InTarget", "Within target", 107);
            Column(Coverage, "Unknown", "Unknown", 94);
            Column(BackupGrid, "Database", "Database", 133);
            Column(BackupGrid, "State", "State", 108);
            Column(BackupGrid, "Recovery", "Recovery", 110);
            Column(BackupGrid, "LastFull", "Last full", 155, "yyyy-MM-dd HH:mm:ss");
            Column(BackupGrid, "LastLog", "Last log", 155, "yyyy-MM-dd HH:mm:ss");
            Column(BackupGrid, "InAG", "In AG", 70);
        }

        private void ShowLegend()
        {
            for (int i = 0; i < keys.Length; i++)
            {
                var label = new TextBlock { Text = HealthHistory.Groups[i] };
                if (!Chart.IsVisibleSeries(i)) label.TextDecorations = TextDecorations.Strikethrough;
                var item = new StackPanel { Orientation = Orientation.Horizontal };
                item.Children.Add(new System.Windows.Shapes.Rectangle
                {
                    Width = 12, Height = 12, Margin = new Thickness(0, 0, 5, 0), Fill = Chart.SeriesBrush(i)
                });
                item.Children.Add(label);
                keys[i].Content = item;
                System.Windows.Automation.AutomationProperties.SetName(keys[i],
                    (Chart.IsVisibleSeries(i) ? "Hide " : "Show ") + HealthHistory.Groups[i]);
            }
        }

        private void ShowChart(HealthSnapshot s)
        {
            int selected = page == Page.Waits ? 4 : metric;
            var window = history.Window(s, minutes);
            if (page == Page.Overview)
            {
                var values = new[] { s.CpuPercent, s.Rates[0], s.Active, s.Blocked, s.WaitRate };
                for (int i = 0; i < sparks.Length; i++)
                {
                    bool alert = i == 3 && s.Blocked > 0;
                    figures[i].SetResourceReference(ForegroundProperty, alert ? "AxialThemeStatusErrorBrush" : "AxialThemeForegroundBrush");
                    figures[i].Text = Value(values[i], i == 4 ? "N1" : "N0", i == 0 ? "%" : "");
                    sparks[i].Plot(window.Times, window.Spark(i), new[] { Titles[i] }, false, true, Units[i], alert);
                }
                figures[0].ToolTip = double.IsNaN(s.CpuPercent) ? "No recent CPU sample" :
                    "SQL process CPU sampled at " + s.Cpu.At.AddSeconds(-s.Cpu.First.Number("SampleAgeSeconds").Value).ToLocalTime().ToString("HH:mm:ss");
            }
            bool waits = selected == 4;
            ChartTitle.Text = Titles[selected];
            ChartUnit.Text = waits ? "Seconds of non-idle waits per second" : selected == 0 ? "Percent of host CPU" :
                selected == 1 ? "Batches per second" : "User requests";
            Chart.Plot(window.Times, window.Plots[selected], waits ? HealthHistory.Groups : new[] { Titles[selected] },
                waits, false, Units[selected], selected == 3 && s.Blocked > 0);
            Legend.Visibility = Visible(waits);
            ChartStats.Visibility = Visible(!waits);
            Drill.Content = waits && page == Page.Overview ? "Top waits  →" :
                (selected >= 3 && s.Blocked > 0 ? "Inspect blocking  →" : "Top CPU requests  →");
            if (!waits)
            {
                ChartStats.Text = double.IsNaN(window.Average(selected)) ? "Waiting for a sample" :
                    $"Average {window.Average(selected):N1}    Peak {window.Peak(selected):N0}";
            }
            if (waits && window.CoveredSeconds == 0)
                ChartUnit.Text = s.WaitError == null ? "Waiting for a second valid sample" : "Wait data unavailable";
            if (page != Page.Waits) return;
            double sum = window.Totals.Values.Sum();
            WaitInfo.Text = window.CoveredSeconds == 0 ? ChartUnit.Text :
                $"{sum:N2} wait seconds in {window.CoveredSeconds:N0} sampled seconds. Totals include all categories.";
            ReplaceRows(WaitGrid, window.Totals.OrderByDescending(p => p.Value)
                .Select(p => new { Name = p.Key, Group = HealthHistory.Groups[HealthHistory.Group(p.Key)], Seconds = p.Value, Share = p.Value / sum }).ToArray());
        }

        private void ShowOverview(HealthSnapshot s)
        {
            int warnings = 0;
            void Check(int index, string value, bool? warning, HealthReading source)
            {
                if (warning == true) warnings++;
                string brush = warning == true ? "AxialThemeStatusWarningBrush" : warning == false ? "AxialThemeStatusSuccessBrush" : "AxialThemeMutedForegroundBrush";
                checkIcons[index].Text = warning == true ? "⚠" : warning == false ? "✓" : "•";
                checkIcons[index].SetResourceReference(ForegroundProperty, brush);
                checkValues[index].SetResourceReference(ForegroundProperty, warning == true ? brush : "AxialThemeMutedForegroundBrush");
                checkValues[index].Text = value;
                checkButtons[index].ToolTip = value + Environment.NewLine + Stamp(source);
            }

            var disk = s.LowestSpace;
            var core = s.Server;
            bool offline = core.Number("OnlineDatabases") != core.Number("TotalDatabases");
            var grants = s.Counters.First.Number("GrantsPending");
            bool ag = s.Availability.All().Any();
            bool missingAg = s.AgPartial;
            string jobs = HealthOperations.JobsSummary(s.Jobs.Rows, out bool jobWarn);
            string backups = HealthOperations.BackupSummary(s.Backups.Rows, fullHours, logMinutes, out bool backupWarn);
            Check(0, disk == null ? "Unknown" : $"{disk["Volume"]}  {disk["FreeGB"]:N1} GB free", disk == null ? (bool?)null : s.LowSpace, s.Storage);
            Check(1, $"{core.Str("OnlineDatabases")} / {core.Str("TotalDatabases")} online", offline, s.Core);
            Check(2, grants.HasValue ? $"{grants} grants pending" : "Unknown", grants.HasValue ? grants > 0 : (bool?)null, s.Counters);
            Check(3, !ag ? (s.Availability.Error == null ? "No groups" : "Unknown") : s.AgIssue ? "Needs attention" : missingAg ? "Partial" : "Healthy",
                !ag || (missingAg && !s.AgIssue) ? (bool?)null : s.AgIssue, s.Availability);
            checkButtons[3].IsEnabled = ag || s.Availability.Error != null;
            Check(4, jobs, jobs == "Unknown" || jobs == "No runs in 24h" ? (bool?)null : jobWarn, s.Jobs);
            Check(5, backups, !backupWarn && backups.IndexOf("unknown", StringComparison.OrdinalIgnoreCase) >= 0 ? (bool?)null : backupWarn, s.Backups);
            CheckCount.Text = warnings == 0 ? "" : warnings == 1 ? "1 warning" : $"{warnings} warnings";

            Alert.Visibility = Visibility.Visible;
            bool critical = s.Blocked > 0 || offline || s.AgIssue;
            string severity = critical ? "AxialThemeStatusErrorBrush" : "AxialThemeStatusWarningBrush";
            Alert.SetResourceReference(Border.BorderBrushProperty, severity);
            AlertTitle.SetResourceReference(ForegroundProperty, severity);

            void Issue(string heading, string summary, Page destination, string link)
            {
                AlertTitle.Text = heading;
                AlertText.Text = summary;
                alertPage = destination;
                Inspect.Content = link + "  →";
            }

            if (s.Blocked > 0)
            {
                var root = s.Head;
                var affected = s.Requests.All().Where(r => r.Number("BlockerId") > 0).Select(r => r.Str("DatabaseName", "")).Distinct().ToArray();
                string where = affected.Length == 1 && affected[0] != "" && s.Requests.All().Count(r => r.Number("BlockerId") > 0) == s.Blocked ? " in " + affected[0] : "";
                string lead = root == null ? "" : $"Head blocker {root.Str("SessionId")} · {root.Str("Status")} · Open transactions {root.Str("OpenTransactions")}.  ";
                Issue(s.Blocked + (s.Blocked == 1 ? " request blocked" : " requests blocked") + where,
                    lead + "Longest wait " + Duration(core.Number("LongestWaitSeconds")) + ".", Page.Activity, "Inspect blocking");
            }
            else if (offline) Issue("User databases require attention", "One or more user databases are not online.", Page.Instance, "Inspect databases");
            else if (s.AgIssue) Issue("Availability group needs attention", "Review replica status and database queues.", Page.Availability, "Inspect replicas");
            else if (history.SustainedCpu(s)) Issue("Sustained SQL CPU pressure", "SQL process CPU has been at least 85% for two minutes. Review the busiest requests.", Page.Activity, "Inspect CPU");
            else if (s.LowSpace) Issue($"Volume {disk["Volume"]} has {disk["FreePct"]:N1}% free", $"{disk["FreeGB"]:N2} GB remaining. Review file sizes and log reuse waits.", Page.Storage, "Inspect storage");
            else if (grants > 0) Issue("Queries are waiting for memory", $"{grants} pending memory grants.", Page.Instance, "Inspect memory");
            else if (jobWarn || backupWarn) Issue(jobWarn ? "SQL Agent needs attention" : "Backup target missed", jobWarn ? jobs : backups, Page.Operations, "Review history");
            else Alert.Visibility = Visibility.Collapsed;
        }

        private static string Stamp(HealthReading reading) => reading == null ? "No sample" :
            reading.Error ?? "Checked at " + reading.At.ToLocalTime().ToString("HH:mm:ss");

        // DataGrid clears user sorting when a poll replaces ItemsSource. Keep the
        // requested order, excluding columns hidden by a change of activity mode.
        private static void ReplaceRows(DataGrid grid, System.Collections.IEnumerable rows)
        {
            var order = grid.Items.SortDescriptions.Where(sort => grid.Columns.Any(column =>
                column.Visibility == Visibility.Visible && column.SortMemberPath == sort.PropertyName)).ToArray();
            grid.ItemsSource = rows;
            if (rows == null || order.Length == 0 || !grid.Items.CanSort) return;

            using (grid.Items.DeferRefresh())
            {
                grid.Items.SortDescriptions.Clear();
                foreach (var sort in order)
                {
                    grid.Items.SortDescriptions.Add(sort);
                    grid.Columns.First(c => c.SortMemberPath == sort.PropertyName).SortDirection = sort.Direction;
                }
            }
        }

        private static DataRow Selected(DataGrid grid) => (grid.SelectedItem as DataRowView)?.Row;
        private bool bindingRows;
        private void Bind(DataGrid grid, DataTable table, params string[] keys)
        {
            if (ReferenceEquals(grid.ItemsSource, table?.DefaultView)) return;
            var prior = Selected(grid);
            bindingRows = true;
            try
            {
                ReplaceRows(grid, table?.DefaultView);
                if (table == null || table.Rows.Count == 0) return;
                var selected = prior == null || keys.Length == 0 ? null : table.DefaultView.Cast<DataRowView>()
                    .FirstOrDefault(item => keys.All(k => Equals(item[k], prior[k])));
                grid.SelectedItem = selected ?? table.DefaultView[0];
            }
            finally { bindingRows = false; }
        }

        private void ActivityChanged(object sender, SelectionChangedEventArgs args)
        {
            if (ready && page == Page.Activity && Sample != null) ShowSessions(Sample);
        }

        private DataRow statementRow;
        private int statementGeneration;
        private static bool SameRequest(DataRow a, DataRow b) =>
            a != null && b != null && Equals(a["SessionId"], b["SessionId"]) && Equals(a["LoginTime"], b["LoginTime"]) &&
            Equals(a["RequestId"], b["RequestId"]) && Equals(a["RequestStartTime"], b["RequestStartTime"]);

        private void ShowSessions(HealthSnapshot s)
        {
            bool chain = ActivityMode.SelectedIndex == 0;
            var view = s.Requests?.Rows?.Clone();
            var rows = s.Requests.All();
            var selected = chain ? rows.Where(r => r.Flag("IsHeadBlocker") || r.Number("BlockerId") > 0)
                : rows.Where(r => r.Flag("HasRequest")).OrderByDescending(r => r.Number("CpuMs")).Take(50);
            foreach (var r in selected) view.ImportRow(r);
            string message = s.Requests == null ? (pinned == null ? "Collecting session details..." : "Session details were not collected at this time.")
                : s.Requests.Error ?? (view.Rows.Count == 0 ? (chain ? "No blocking chain detected." : "No active user requests.") :
                    chain ? "Showing up to 500 sessions. A zero blocker ID indicates a root." : "Top 50 active sessions by request CPU.");
            SessionCount.Text = $"{s.Active} active requests   ·   {s.Blocked} blocked   ·   {s.Server.Str("ConnectionCount")} connections.   {message}";
            foreach (var col in Sessions.Columns)
            {
                string name = col.SortMemberPath;
                if (name == "BlockerId" || name == "HeadBlockerId" || name == "WaitMs")
                    col.Visibility = Visible(chain);
                if (name == "CpuMs" || name == "LogicalReads" || name == "ElapsedMs")
                    col.Visibility = Visible(!chain);
            }
            Bind(Sessions, view, "SessionId", "LoginTime");
            ShowSession();
        }

        private void SessionChanged(object sender, SelectionChangedEventArgs args)
        {
            if (!bindingRows && ready) ShowSession();
        }

        private void ShowSession()
        {
            var row = Selected(Sessions);
            if (!SameRequest(row, statementRow)) ResetStatement();
            SessionPanel.Visibility = Visible(row != null);
            if (row == null) return;
            SessionName.Text = $"Session {row.Str("SessionId")}   ·   {row.Str("DatabaseName")}" + (row.Flag("IsHeadBlocker") ? "   ·   Head blocker" : "");
            string age = row.IsNull("TransactionSeconds") ? "" : "   ·   Oldest transaction " + Duration(row.Number("TransactionSeconds"));
            SessionFacts.Text = $"{row.Str("HostName")}   ·   {row.Str("ApplicationName")}   ·   {row.Str("LoginName")}\n" +
                $"{row.Str("Status")}   ·   {row.Str("OpenTransactions")} open transaction(s){age}";
            LoadSql.Content = row.Flag("HasRequest") ? "Show current SQL" : "Show last batch";
            LoadSql.ToolTip = "Reads text on demand only if the original session and request are still current. Limited to 16,384 characters.";
        }

        private void ResetStatement()
        {
            statementGeneration++;
            statementRow = null;
            Statement.Clear();
            Statement.Visibility = Visibility.Collapsed;
            LoadSql.IsEnabled = true;
        }

        private void ReadSql(object sender, RoutedEventArgs args) => _ = ReadStatementAsync();

        private async Task ReadStatementAsync()
        {
            var row = Selected(Sessions);
            if (row == null || disposed) return;
            int generation = ++statementGeneration;
            statementRow = row;
            Statement.Visibility = Visibility.Visible;
            LoadSql.IsEnabled = false;
            Statement.Text = "Reading SQL text...";
            var token = lifetime.Token;
            var service = sampler;
            var snapshot = Sample;
            try
            {
                string text = await Task.Run(() => service.ReadStatementAsync(snapshot, row, token), token);
                if (!disposed && generation == statementGeneration) Statement.Text = text;
            }
            catch (Exception ex)
            {
                if (!disposed && generation == statementGeneration) Statement.Text = MetricsService.ErrorMessage(ex);
            }
            finally { if (!disposed && generation == statementGeneration) LoadSql.IsEnabled = true; }
        }

        private void ShowStorage(HealthSnapshot s)
        {
            VolumeInfo.Text = Stamp(s.Storage) + "   ·   Average latency since the previous volume sample. No baseline or no I/O is shown as N/A.";
            if (ReferenceEquals(displayedStorage, s.Storage) && ReferenceEquals(displayedTempDb, s.TempDb)) return;
            displayedStorage = s.Storage;
            displayedTempDb = s.TempDb;
            bool first = Selected(Volumes) == null;
            Bind(Volumes, s.Storage.Rows, "Volume");
            var lowest = s.LowestSpace;
            if (first && lowest != null)
            {
                bindingRows = true;
                try { Volumes.SelectedItem = s.Storage.Rows.DefaultView.Cast<DataRowView>().First(r => r.Row == lowest); }
                finally { bindingRows = false; }
            }
            ShowFiles(s);
            var temp = s.TempDb.First;
            TempUsage.Text = temp == null ? "tempdb   ·   " + Stamp(s.TempDb) :
                $"tempdb data   ·   {temp["FileCount"]} files   ·   Total {temp["TotalGB"]:N2} GB   ·   Free {temp["FreeGB"]:N2} GB\n" +
                $"User objects {temp["UserGB"]:N2} GB   ·   Internal {temp["InternalGB"]:N2} GB   ·   Version store {temp["VersionStoreGB"]:N2} GB";
        }

        private void VolumeChanged(object sender, SelectionChangedEventArgs args)
        {
            if (!bindingRows && Sample != null) ShowFiles(Sample);
        }

        private void ShowFiles(HealthSnapshot s)
        {
            var volume = Selected(Volumes);
            if (volume == null) { FilesHeading.Text = "Database files"; Files.ItemsSource = null; return; }
            FilesHeading.Text = $"Files on {volume.Str("Volume")}   ·   {volume.Str("FileCount")} files";
            var slice = s.Files.Rows.Clone();
            foreach (var row in s.Files.All().Where(r => r.Str("Volume") == volume.Str("Volume"))) slice.ImportRow(row);
            Bind(Files, slice, "DatabaseId", "FileId");
        }

        private HealthReading displayedAvailability, displayedStorage, displayedTempDb;

        private void ShowAvailability(HealthSnapshot s)
        {
            AgInfo.Text = Stamp(s.Availability) + "   ·   Only locally observable replica states are shown.";
            if (ReferenceEquals(displayedAvailability, s.Availability)) return;
            displayedAvailability = s.Availability;
            var groups = s.Availability.Rows?.Clone();
            foreach (var group in s.Availability.All().GroupBy(r => new { Group = r.Str("GroupName"), Replica = r.Str("Replica") }))
                groups.ImportRow(group.First());
            Bind(Replicas, groups, "GroupName", "Replica");
            ShowReplica(s);
        }

        private void ReplicaChanged(object sender, SelectionChangedEventArgs args)
        {
            if (!bindingRows && Sample != null) ShowReplica(Sample);
        }

        private void ShowReplica(HealthSnapshot s)
        {
            var replica = Selected(Replicas);
            if (replica == null) { AgDatabases.ItemsSource = null; return; }
            var slice = s.Availability.Rows.Clone();
            foreach (var r in s.Availability.All().Where(x => x.Str("GroupName") == replica.Str("GroupName") &&
                x.Str("Replica") == replica.Str("Replica") && !x.IsNull("DatabaseName"))) slice.ImportRow(r);
            Bind(AgDatabases, slice, "DatabaseName");
        }

        private void ShowInstance(HealthSnapshot s)
        {
            var core = s.Server;
            var perf = s.Counters.First;
            InstanceInfo.Text = $"{core.Str("ServiceName")}   ·   {core.Str("CpuCount")} logical CPUs   ·   {core.Str("ConnectionCount")} connections ({core.Str("EncryptedConnections")} encrypted)   ·   {s.Active} active requests";
            string GB(long? kb) => Value(kb / 1048576.0, "N2", " GB");
            var memory = new[] { "Host memory", "OS available", "Total server memory", "Target server memory", "Memory grants pending", "Page life expectancy", "SQL CPU" };
            var readings = new[] { GB(core.Number("HostMemoryKB")), GB(core.Number("AvailableMemoryKB")),
                GB(perf.Number("TotalServerMemoryKB")), GB(perf.Number("TargetServerMemoryKB")),
                perf.Str("GrantsPending"), Value(perf.Number("PLE"), "N0", " s"), Value(s.CpuPercent, "N0", "%") };
            var rates = new[] { "Batch requests", "Compilations", "Page reads", "Page writes", "Log flushes", "Transactions", "Lock waits" };
            ReplaceRows(Counters, Enumerable.Range(0, rates.Length).Select(i => new
            {
                Memory = memory[i], Reading = readings[i], Throughput = rates[i], Rate = Value(s.Rates[i], "N2")
            }).ToArray());
            DatabaseInfo.Text = "Database files   ·   " + Stamp(s.Databases);
            Bind(Databases, s.Databases.Rows, "DatabaseName");
        }

        private void ShowJobs(HealthSnapshot s)
        {
            JobHeading.Text = "SQL Server Agent   ·   " + HealthOperations.JobsSummary(s.Jobs.Rows, out _) + "   ·   " + Stamp(s.Jobs);
            Bind(JobGrid, s.Jobs.Rows, "JobId", "Start");
            ShowJobMessage();
            BackupHeading.Text = "Backup coverage   ·   " + HealthOperations.BackupSummary(s.Backups.Rows, fullHours, logMinutes, out _) + "   ·   " + Stamp(s.Backups);
            Bind(Coverage, HealthOperations.Coverage(s.Backups.Rows, fullHours, logMinutes));
            Bind(BackupGrid, s.Backups.Rows, "Database");
        }

        private void JobChanged(object sender, SelectionChangedEventArgs args)
        {
            if (!bindingRows && ready) ShowJobMessage();
        }

        private void ShowJobMessage()
        {
            JobMessage.Text = Selected(JobGrid).Str("Message", "");
            JobMessage.Visibility = Visible(JobMessage.Text.Length > 0);
        }
    }
}
