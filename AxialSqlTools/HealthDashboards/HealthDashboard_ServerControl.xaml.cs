using Microsoft.SqlServer.Management.UI.ConnectionDlg;
using Microsoft.SqlServer.Management.UI.VSIntegration;
using Microsoft.SqlServer.Management.UI.VSIntegration.Editors;
using Microsoft.VisualStudio.Shell;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using System.Threading;
using Task = System.Threading.Tasks.Task;

namespace AxialSqlTools
{
    public partial class HealthDashboard_ServerControl : UserControl, IDisposable
    {
        private enum Page { Overview, Activity, Waits, Storage, Availability, Instance, Operations }

        private readonly ToolWindowThemeController theme;
        private readonly DispatcherTimer clock = new DispatcherTimer(DispatcherPriority.Background);
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private readonly HealthHistory history = new HealthHistory();
        private ScriptFactoryAccess.ConnectionInfo target;
        private MetricsService sampler;
        private HealthSnapshot pinned;
        private HealthSnapshot Sample => pinned ?? history.Last;
        private Page page, alertPage;
        private int metric = 4, minutes = 15, fullHours, logMinutes;
        private bool ready, busy, disposed, updatingSnapshots;
        private DateTime nextPoll;
        private string lastError, details;
        private DateTime? lastFailure;

        public HealthDashboard_ServerControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, ApplyTheme);
            fullHours = ReadTarget("HealthFullHours", 24);
            logMinutes = ReadTarget("HealthLogMinutes", 15);
            FullHours.Text = fullHours.ToString();
            LogMinutes.Text = logMinutes.ToString();
            TargetNotice.Text = "Targets apply to new Server Health windows for this user.";
            InitializeViews();
            Snapshots.DisplayMemberPath = nameof(SnapshotOption.Label);
            Snapshots.ItemsSource = new[] { new SnapshotOption() };
            Snapshots.SelectedIndex = 0;
            ((RadioButton)Navigation.Children[0]).IsChecked = true;
            SizeChanged += (s, e) => LayoutOverview();
            IsVisibleChanged += (s, e) =>
            {
                if (IsVisible && ready && !disposed) { LayoutOverview(); Render(); }
            };
            clock.Interval = TimeSpan.FromSeconds(1);
            clock.Tick += Tick;
            ready = true;
        }

        private void ApplyTheme()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            var bg = VsThemeBrushResolver.GetBrushColor((Brush)FindResource("AxialThemeBackgroundBrush"), Colors.White);
            var fg = VsThemeBrushResolver.GetBrushColor((Brush)FindResource("AxialThemeForegroundBrush"), Colors.Black);
            var accent = VsThemeBrushResolver.GetBrushColor((Brush)FindResource("AxialThemeLinkBrush"), Colors.SteelBlue);
            bool dark = VsThemeBrushResolver.GetRelativeLuminance(bg) < .5;
            Color amber = dark ? Color.FromRgb(255, 192, 104) : Color.FromRgb(151, 91, 0);
            Brush Blend(Color color, double weight) => new SolidColorBrush(
                VsThemeBrushResolver.BlendColors(bg, color, SystemParameters.HighContrast ? (weight < .5 ? 0 : 1) : weight));
            Resources["HealthEdge"] = SystemParameters.HighContrast ? SystemColors.WindowTextBrush : Blend(fg, .18);
            Resources["HealthMuted"] = Blend(fg, .72);
            Resources["HealthTint"] = Blend(accent, .09);
            Resources["HealthAmber"] = new SolidColorBrush(VsThemeBrushResolver.EnsureTextContrast(amber, bg, fg));
            Resources["HealthWarningBackground"] = Blend(amber, .10);
            Resources["HealthAlertBackground"] = Blend(Colors.Tomato, dark ? .14 : .085);
            if (ready) Render();
        }

        internal void StartMonitoring(ScriptFactoryAccess.ConnectionInfo connection)
        {
            if (sampler != null || disposed) return;
            target = connection;
            sampler = new MetricsService(connection.FullConnectionString);
            Target.Text = "Pinned to " + target.ServerName;
            ServerTitle.Text = target.ServerName;
            ServerSubtitle.Text = "Connecting and collecting the first sample...";
            clock.Start();
        }

        private void Tick(object sender, EventArgs e) => _ = PollAsync();

        private async Task PollAsync()
        {
            if (disposed || sampler == null) return;
            if (IsVisible) ShowStatus();
            if (busy || DateTime.UtcNow < nextPoll) return;
            busy = true;
            var token = lifetime.Token;
            var service = sampler;
            var activity = page == Page.Activity && IsVisible && pinned == null;
            try
            {
                var next = await Task.Run(() => service.SampleAsync(activity, token), token);
                if (disposed) return;
                if (history.Last != null && !next.SameInstance(history.Last)) ResetStatement();
                history.Add(next);
                if (pinned != null && !history.Samples.Contains(pinned)) ReturnToLive();
                lastError = null;
                lastFailure = null;
                if (pinned == null && IsVisible) Render();
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { }
            catch (Exception ex)
            {
                lastError = MetricsService.ErrorMessage(ex);
                lastFailure = DateTime.UtcNow;
            }
            finally
            {
                busy = false;
                if (!disposed)
                {
                    nextPoll = DateTime.UtcNow.AddSeconds(lastError != null ? 10 : IsVisible ? 3 : 9);
                    ShowStatus();
                }
            }
        }

        private string StateText()
        {
            if (lastFailure.HasValue) return $"Collection failed at {lastFailure.Value.ToLocalTime():HH:mm:ss}. Retrying automatically.";
            if (history.Last != null && (DateTime.UtcNow - history.Last.At).TotalSeconds > 20)
                return "Data is stale. Waiting for the next successful collection.";
            return string.Empty;
        }

        private void ShowStatus()
        {
            var s = Sample;
            string state = StateText();
            string errors = s?.Errors();
            details = string.Join(Environment.NewLine, new[] { lastError, errors }.Where(t => !string.IsNullOrEmpty(t)));
            if (s == null)
            {
                if (lastError != null) ServerSubtitle.Text = "Unable to collect the first sample. " + lastError;
                PollState.Text = busy ? "Collecting..." : "Waiting for connection";
            }
            else
            {
                string time = s.At.ToLocalTime().ToString("HH:mm:ss");
                if (pinned != null) state += " Viewing snapshot at " + time + ". Select Live to resume.";
                else if (state.Length > 0) state += " Last sample at " + time + ".";
                if (!string.IsNullOrEmpty(errors)) state += " Some checks are unavailable.";
                PollState.Text = $"{(pinned == null ? "Sample" : "Snapshot")} {time} local   |   Collected in {s.CollectionMs:N0} ms";
            }
            if (NoticeText.Text != state.Trim()) NoticeText.Text = state.Trim();
            Notice.Visibility = Visible(state.Length > 0);
            DetailsButton.Visibility = Visible(details.Length > 0);
        }

        private sealed class SnapshotOption
        {
            internal DateTime? At;
            public string Label => At?.ToLocalTime().ToString("HH:mm:ss") ?? "Live";
        }

        private void SnapshotOpened(object sender, EventArgs args)
        {
            updatingSnapshots = true;
            // Keep the list lightweight and avoid retaining expired data in the picker.
            var choices = new List<SnapshotOption> { new SnapshotOption() };
            int index = 0;
            foreach (var entry in history.Samples.Reverse())
            {
                if (pinned == entry) index = choices.Count;
                choices.Add(new SnapshotOption { At = entry.At });
            }
            Snapshots.ItemsSource = choices;
            Snapshots.SelectedIndex = index;
            updatingSnapshots = false;
        }

        private void SnapshotSelected(object sender, SelectionChangedEventArgs args)
        {
            if (!ready || updatingSnapshots) return;
            var selected = Snapshots.SelectedItem as SnapshotOption;
            pinned = selected?.At is DateTime at ? history.Samples.FirstOrDefault(s => s.At == at) : null;
            if (pinned == null) ReturnToLive();
            ResetStatement();
            Render();
        }

        private void ReturnToLive()
        {
            pinned = null;
            updatingSnapshots = true;
            Snapshots.SelectedIndex = 0;
            updatingSnapshots = false;
        }

        private static Visibility Visible(bool show) => show ? Visibility.Visible : Visibility.Collapsed;

        private void Go(Page destination)
        {
            ((RadioButton)Navigation.Children[(int)destination]).IsChecked = true;
        }

        private void Navigate(object sender, RoutedEventArgs args)
        {
            if (!ready) return;
            page = (Page)Navigation.Children.IndexOf((RadioButton)args.OriginalSource);
            if (page == Page.Activity)
            {
                ActivityMode.SelectedIndex = Sample?.Blocked > 0 ? 0 : 1;
                nextPoll = DateTime.MinValue;
            }
            else ResetStatement();
            Scroll.ScrollToTop();
            Render();
        }

        private void InspectClick(object sender, RoutedEventArgs args) => Go(alertPage);

        private void MetricChanged(object sender, RoutedEventArgs args)
        {
            if (!ready) return;
            metric = Tiles.Children.IndexOf((RadioButton)args.OriginalSource);
            Render();
        }

        private void RangeChanged(object sender, RoutedEventArgs args)
        {
            if (!ready) return;
            minutes = int.Parse((string)((RadioButton)args.OriginalSource).Tag);
            Render();
        }

        private void DrillClick(object sender, RoutedEventArgs args)
        {
            if (page == Page.Overview && metric == 4) Go(Page.Waits);
            else
            {
                bool blocking = page == Page.Waits || metric == 3;
                Go(Page.Activity);
                ActivityMode.SelectedIndex = blocking && Sample.Blocked > 0 ? 0 : 1;
            }
        }

        private void ScrollWheel(object sender, MouseWheelEventArgs e)
        {
            // Let nested grids and text boxes scroll until they reach the edge.
            var node = e.OriginalSource as DependencyObject;
            while (node != null && node != Scroll)
            {
                if (node is ScrollViewer inner)
                {
                    if (e.Delta > 0 ? inner.VerticalOffset > 0 : inner.VerticalOffset < inner.ScrollableHeight) return;
                    e.Handled = true;
                    Scroll.RaiseEvent(new MouseWheelEventArgs(e.MouseDevice, e.Timestamp, e.Delta)
                    {
                        RoutedEvent = Mouse.MouseWheelEvent
                    });
                    return;
                }
                node = node is Visual ? VisualTreeHelper.GetParent(node) : LogicalTreeHelper.GetParent(node);
            }
        }

        private void LayoutOverview()
        {
            bool stackedHeader = ActualWidth < 660;
            DockPanel.SetDock(HeaderActions, stackedHeader ? Dock.Bottom : Dock.Right);
            HeaderActions.Margin = stackedHeader ? new Thickness(0, 8, 0, 0) : new Thickness(10, 0, 0, 0);
            DockPanel.SetDock(PollState, ActualWidth < 520 ? Dock.Bottom : Dock.Right);
            bool stackedAlert = ActualWidth < 550;
            DockPanel.SetDock(Inspect, stackedAlert ? Dock.Bottom : Dock.Right);
            Inspect.Margin = stackedAlert ? new Thickness(0, 8, 0, 0) : new Thickness(10, 0, 0, 0);

            Tiles.Columns = ActualWidth < 620 ? 3 : 5;
            bool slim = (ActualWidth - 50) / Tiles.Columns < 150;
            for (int i = 0; i < figures.Length; i++)
            {
                DockPanel.SetDock(figures[i], slim ? Dock.Top : Dock.Left);
                figures[i].FontSize = slim ? 18 : 22;
                figures[i].Margin = slim ? new Thickness(0, 0, 0, 2) : new Thickness(0, 0, 8, 0);
                sparks[i].Height = slim ? 21 : 26;
            }

            bool narrow = ActualWidth < 800;
            Grid.SetColumn(CheckPanel, narrow ? 0 : 1);
            Grid.SetRow(CheckPanel, narrow ? 1 : 0);
            CheckPanel.Margin = new Thickness(narrow ? 0 : 14, 0, 0, 14);
            CheckPanel.Width = narrow ? double.NaN : Math.Min(400, Math.Max(290, ActualWidth * .33));
        }

        private void Render()
        {
            var s = Sample;
            if (!ready || disposed || s == null) return;
            ServerTitle.Text = s.Server.Str("ServerName");
            ServerTitle.ToolTip = ServerTitle.Text;
            ServerSubtitle.Text = $"SQL Server {s.Server.Str("ProductVersion")}   ·   {s.Server.Str("Edition")}   ·   Up {HealthData.Duration(s.Server.Number("UptimeSeconds"))}";
            SummaryButton.IsEnabled = true;
            Body.Visibility = Visibility.Visible;
            AgTab.Visibility = Visible(s.Availability.Rows == null || s.Availability.Rows.Rows.Count > 0 || page == Page.Availability);
            Overview.Visibility = Visible(page == Page.Overview);
            CheckPanel.Visibility = Overview.Visibility;
            ChartArea.Visibility = Visible(page == Page.Overview || page == Page.Waits);
            Activity.Visibility = Visible(page == Page.Activity);
            WaitPanel.Visibility = Visible(page == Page.Waits);
            StoragePanel.Visibility = Visible(page == Page.Storage);
            AgPanel.Visibility = Visible(page == Page.Availability);
            InstancePanel.Visibility = Visible(page == Page.Instance);
            JobsPanel.Visibility = Visible(page == Page.Operations);
            ShowStatus();
            switch (page)
            {
                case Page.Overview:
                    ShowOverview(s);
                    ShowChart(s);
                    break;
                case Page.Waits: ShowChart(s); break;
                case Page.Activity: ShowSessions(s); break;
                case Page.Storage: ShowStorage(s); break;
                case Page.Availability: ShowAvailability(s); break;
                case Page.Instance: ShowInstance(s); break;
                case Page.Operations: ShowJobs(s); break;
            }
        }

        private static int ReadTarget(string key, int fallback) =>
            int.TryParse(SettingsFileStore.GetValue(key), out int v) && v > 0 && v <= 525600 ? v : fallback;

        private void TargetsClick(object sender, RoutedEventArgs args)
        {
            if (!int.TryParse(FullHours.Text, out int full) || full <= 0 || full > 8760 ||
                !int.TryParse(LogMinutes.Text, out int log) || log <= 0 || log > 525600)
            {
                TargetNotice.Text = "Use whole hours from 1 to 8760 and whole minutes from 1 to 525600.";
                return;
            }
            if (!SettingsFileStore.SaveValues(new Dictionary<string, object> { ["HealthFullHours"] = full, ["HealthLogMinutes"] = log }))
            {
                TargetNotice.Text = "Unable to save targets. " + SettingsFileStore.LastSaveError;
                return;
            }
            fullHours = full;
            logMinutes = log;
            TargetNotice.Text = "Saved for this window and future dashboards.";
            Render();
        }

        private void SummaryClick(object sender, RoutedEventArgs args)
        {
            var s = Sample;
            if (s != null) OpenPreview("Incident summary", s.Report(fullHours, logMinutes, StateText()));
        }

        private void ErrorDetails(object sender, RoutedEventArgs args) => OpenPreview("Collection details", details);

        private void OpenPreview(string title, string text)
        {
            PreviewTitle.Text = title + "   |   " + target.ServerName;
            PreviewText.Text = text;
            CopyResult.Text = "";
            Preview.Visibility = Visibility.Visible;
            PreviewText.Focus();
        }

        private void CopyClick(object sender, RoutedEventArgs args)
        {
            try { Clipboard.SetText(PreviewText.Text); CopyResult.Text = "Copied"; }
            catch (System.Runtime.InteropServices.ExternalException)
            {
                PreviewText.SelectAll();
                PreviewText.Focus();
                CopyResult.Text = "Clipboard busy. Press Ctrl+C to retry.";
            }
        }

        private void PreviewKey(object sender, KeyEventArgs args)
        {
            if (args.Key == Key.Escape) { ClosePreview(sender, args); args.Handled = true; }
        }

        private void ClosePreview(object sender, RoutedEventArgs args)
        {
            Preview.Visibility = Visibility.Collapsed;
            PreviewText.Clear();
            SummaryButton.Focus();
        }

        // Build the query editor from the same captured connection used for monitoring.
        // If the SSMS shell cannot represent this authentication method, keep a local preview.
        private void Diagnostics(object sender, RoutedEventArgs args)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            string sql;
            switch (((Button)sender).Tag as string)
            {
                case "Blocking": sql = HealthActivity.BlockingSql; break;
                case "AG": sql = HealthStorage.Availability; break;
                case "Who": sql = HealthQueries.WhoIsActive; break;
                case "Log": sql = HealthQueries.LogUsage; break;
                case "Backup": sql = HealthOperations.Backups; break;
                default: sql = HealthQueries.Databases; break;
            }
            try
            {
                var connection = UIConnectionInfoUtil.GetUIConnectionInfoFromConnectionString(target.FullConnectionString, new SqlServerType());
                if (connection != null && string.Equals(connection.ServerName, target.ServerName, StringComparison.OrdinalIgnoreCase))
                {
                    UIConnectionInfoUtil.SetDatabaseName(connection, "master");
                    var dte = ServiceCache.ExtensibilityModel.Application;
                    var before = dte.ActiveDocument;
                    ServiceCache.ScriptFactory.CreateNewBlankScript(ScriptType.Sql, connection, null);
                    var editor = dte.ActiveDocument;
                    var opened = ServiceCache.ScriptFactory.CurrentlyActiveWndConnectionInfo?.UIConnectionInfo;
                    if (string.Equals(opened?.ServerName, target.ServerName, StringComparison.OrdinalIgnoreCase)
                        && editor != null && editor != before && editor.Object("TextDocument") is EnvDTE.TextDocument document
                        && document.StartPoint.AtEndOfDocument)
                    {
                        document.EndPoint.CreateEditPoint().Insert(sql);
                        return;
                    }
                }
            }
            catch (Exception) { /* The fallback never inserts SQL into a different editor. */ }
            OpenPreview("Diagnostic SQL preview", sql);
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            clock.Stop();
            clock.Tick -= Tick;
            lifetime.Cancel();
            lifetime.Dispose();
            theme.Dispose();
            target = null;
            sampler = null;
        }
    }
}
