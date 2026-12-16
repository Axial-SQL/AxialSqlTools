using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Level = AxialSqlTools.DistributedAgHealthLevel;
using Replica = AxialSqlTools.DistributedAgMemberHealth;

namespace AxialSqlTools
{
    public partial class DistributedAgDashboardControl : UserControl, IDisposable
    {
        private readonly ToolWindowThemeController themeController;
        private readonly DispatcherTimer refreshTimer;
        private readonly DistributedAgQueueHistory history = new DistributedAgQueueHistory();
        private CancellationTokenSource refreshCancellation;
        internal event Action<string> GroupSelected;
        private string connectionString;
        private string connectedServer;
        private string selectedGroup;
        private bool groupsLoaded;
        private bool changingSelection;
        private bool refreshOnResume;
        private bool disposed;
        private bool stale;
        private bool detailsOpen = true;
        private DistributedAgHealthSnapshot snapshot;
        private DistributedAgDashboardView view;
        private DateTime sampleUtc;
        private Replica memberScope;
        private bool Local => LocalTab.IsChecked == true;
        private bool Members => MemberTab.IsChecked == true;

        public DistributedAgDashboardControl()
        {
            InitializeComponent();
            themeController = new ToolWindowThemeController(this, ApplyTheme);
            refreshTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(30) };
            refreshTimer.Tick += TimerTick;
            Topology.MemberSelected += SelectMember;
            Topology.PathSelected += SelectPath;
            Loaded += ControlLoaded;
            Unloaded += ControlUnloaded;
            IsVisibleChanged += VisibilityChanged;
        }

        public void Initialize(ScriptFactoryAccess.ConnectionInfo connection, string availabilityGroupName)
        {
            if (connection == null || string.IsNullOrWhiteSpace(connection.FullConnectionString))
                throw new ArgumentException("Select a connected SQL Server instance in Object Explorer.", nameof(connection));
            connectionString = connection.FullConnectionString;
            connectedServer = connection.ServerName;
            selectedGroup = availabilityGroupName;
            ConnectionLabel.Text = connection.ServerName;
            RefreshButton.IsEnabled = true;
            if (IsLoaded && IsVisible) _ = RefreshAsync();
        }

        private void ControlLoaded(object sender, RoutedEventArgs e)
        {
            if (!disposed && IsVisible) Resume();
        }

        private void VisibilityChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            if (!IsLoaded || disposed) return;
            if (IsVisible) Resume();
            else Pause();
        }

        private void Resume()
        {
            UpdateTimer();
            if (refreshCancellation != null)
            {
                // Reopening a pane may race the cancelled query's completion.
                refreshOnResume = refreshCancellation.IsCancellationRequested;
                return;
            }
            _ = RefreshAsync();
        }

        private void ControlUnloaded(object sender, RoutedEventArgs e) => Pause();

        private void Pause()
        {
            refreshTimer.Stop();
            refreshOnResume = false;
            history.MarkGap();
            refreshCancellation?.Cancel();
        }

        private void IntervalChanged(object sender, SelectionChangedEventArgs e)
        {
            if (refreshTimer != null) UpdateTimer();
        }

        private void UpdateTimer()
        {
            refreshTimer.Stop();
            var item = IntervalPicker.SelectedItem as ComboBoxItem;
            if (!int.TryParse(item?.Tag as string, out int seconds) || seconds == 0)
            {
                history.MarkGap();
                return;
            }
            refreshTimer.Interval = TimeSpan.FromSeconds(seconds);
            if (IsLoaded && IsVisible && !disposed) refreshTimer.Start();
        }

        private async void TimerTick(object sender, EventArgs e)
        {
            if (IsVisible) await RefreshAsync();
        }

        private async void RefreshClick(object sender, RoutedEventArgs e) => await RefreshAsync(true);

        private async void GroupChanged(object sender, SelectionChangedEventArgs e)
        {
            if (changingSelection || disposed || !(GroupPicker.SelectedItem is string name) || name == selectedGroup) return;
            selectedGroup = name;
            GroupSelected?.Invoke(name);
            snapshot = null;
            view = null;
            history.Clear();
            stale = false;
            ResetView(LocalTab);
            Rows.ItemsSource = null;
            Topology.ShowSnapshot(null, null);
            Map.Visibility = KindBadge.Visibility = TargetPicker.Visibility = Inspector.Visibility = OpenDetails.Visibility = Visibility.Collapsed;
            LocalCount.Text = DatabaseCount.Text = MemberCount.Text = Legend.Text = "";
            HealthyButton.Content = IssueButton.Content = UnknownButton.Content = null;
            Notice.Visibility = ScopeButton.Visibility = Visibility.Collapsed;
            ErrorLabel.Text = "";
            ConnectionLabel.Text = connectedServer;
            Footer.Text = "Read-only   |   " + connectedServer + " only";
            ConnectionLabel.ToolTip = LocalTab.ToolTip = MemberTab.ToolTip = UpdatedLabel.ToolTip = null;
            DatabaseAlert.Visibility = MemberAlert.Visibility = Visibility.Collapsed;
            SearchHint.Text = "Find database";
            HealthyOption.Content = "Healthy locally";
            Rows.Visibility = Visibility.Collapsed;
            UpdatedLabel.Text = "Not refreshed";
            await RefreshAsync();
        }

        private async Task RefreshAsync(bool reloadGroups = false)
        {
            if (disposed || refreshCancellation != null || string.IsNullOrEmpty(connectionString)) return;
            var cancellation = new CancellationTokenSource();
            refreshCancellation = cancellation;
            RefreshButton.IsEnabled = GroupPicker.IsEnabled = false;
            BusyIndicator.Visibility = Visibility.Visible;
            Feedback.Text = "Refreshing...";
            if (snapshot == null) ShowEmpty("Reading availability group health...");
            try
            {
                if (!groupsLoaded || reloadGroups)
                {
                    var names = new List<string>(await DistributedAgHealthService.ListGroupsAsync(connectionString, cancellation.Token));
                    cancellation.Token.ThrowIfCancellationRequested();
                    if (!string.IsNullOrEmpty(selectedGroup) && !names.Contains(selectedGroup)) names.Insert(0, selectedGroup);
                    changingSelection = true;
                    try
                    {
                        GroupPicker.ItemsSource = names;
                        if (string.IsNullOrEmpty(selectedGroup)) selectedGroup = names.FirstOrDefault();
                        GroupPicker.SelectedItem = selectedGroup;
                    }
                    finally { changingSelection = false; }
                    groupsLoaded = names.Count > 0;
                    if (!groupsLoaded)
                    {
                        Notice.Visibility = Visibility.Collapsed;
                        ShowEmpty("No availability groups visible. Check the selected instance and metadata permissions.");
                        return;
                    }
                }

                var result = await DistributedAgHealthService.LoadAsync(connectionString, selectedGroup, cancellation.Token);
                cancellation.Token.ThrowIfCancellationRequested();
                if (disposed) return;
                bool newSource = snapshot != null && (snapshot.ServerName != result.ServerName || snapshot.GroupId != result.GroupId);
                string previousTarget = newSource ? null : view?.Target?.Name;
                if (newSource) ResetView(LocalTab);
                snapshot = result;
                stale = false;
                sampleUtc = result.CollectedAt.ToUniversalTime();
                history.Record(result, sampleUtc);
                BindSnapshot(previousTarget);
                Notice.Visibility = Visibility.Collapsed;
                UpdatedLabel.Text = "Updated  " + result.CollectedAt.ToString("HH:mm:ss");
                UpdatedLabel.ToolTip = result.CollectedAt.ToString("G") + " (local time)";
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested)
            {
                // Hidden or closed. Resume will take a new sample before continuing the timer.
            }
            catch (Exception error)
            {
                if (disposed) return;
                history.MarkGap();
                stale = snapshot != null;
                ErrorLabel.Text = (stale ? "Stale data. Last successful refresh " + snapshot.CollectedAt.ToString("G") + ". "
                    : "Unable to refresh. ") + error.Message;
                Notice.Visibility = Visibility.Visible;
                if (stale) UpdatedLabel.Text = "Last success  " + snapshot.CollectedAt.ToString("HH:mm:ss");
                else ShowEmpty("No health data available. Resolve the error and refresh.");
            }
            finally
            {
                refreshCancellation = null;
                cancellation.Dispose();
                if (!disposed)
                {
                    Feedback.Text = "";
                    BusyIndicator.Visibility = Visibility.Collapsed;
                    RefreshButton.IsEnabled = GroupPicker.IsEnabled = true;
                    if (refreshOnResume && IsLoaded && IsVisible)
                    {
                        refreshOnResume = false;
                        await RefreshAsync();
                    }
                }
            }
        }

        private void BindSnapshot(string target)
        {
            view = new DistributedAgDashboardView(snapshot, target);
            GroupSelected?.Invoke(snapshot.GroupName);
            Rows.Visibility = Visibility.Visible;
            Kind.Text = snapshot.IsDistributed ? "Distributed AG" : "Regular AG";
            KindBadge.Visibility = Map.Visibility = Visibility.Visible;
            var physical = snapshot.Members.FirstOrDefault(m => !m.IsDistributedGroup && m.IsLocal == true);
            var role = snapshot.IsDistributed ? snapshot.Members.FirstOrDefault(m => m.IsDistributedGroup && m.IsLocal == true)?.Role
                ?? "Distributed role not visible" : snapshot.LocalRole;
            ConnectionLabel.Text = snapshot.ServerName + "   |   " + role +
                (snapshot.IsDistributed && physical != null ? "   ·   " + physical.Role + " of " + physical.GroupName : "");
            ConnectionLabel.ToolTip = ConnectionLabel.Text + Environment.NewLine + "SQL Server " + snapshot.ServerVersion;
            Footer.Text = "Read-only   |   " + snapshot.ServerName + " only   |   Server timestamps   ·   Session history";
            Footer.ToolTip = "DMV timestamps use SQL Server time. Refresh times and chart labels use local time.";
            LocalCount.Text = view.Local.Count.ToString();
            DatabaseCount.Text = view.Databases.Count.ToString();
            MemberCount.Text = view.Members.Count.ToString();
            SetIssueBadge(DatabaseAlert, view.Databases);
            SetIssueBadge(MemberAlert, view.Members);
            MemberTab.ToolTip = snapshot.StatusText + ". " + snapshot.StatusDetail;
            LocalTab.ToolTip = snapshot.LocalStatusText + ". " + snapshot.LocalStatusDetail;
            Topology.ShowSnapshot(snapshot, view.Target);
            changingSelection = true;
            try
            {
                TargetPicker.ItemsSource = view.Targets;
                TargetPicker.SelectedItem = view.Targets.Count == 0 ? null : view.Target;
            }
            finally { changingSelection = false; }
            RenderView();
        }

        private static void SetIssueBadge(TextBlock label, IReadOnlyList<AgDashboardRow> rows)
        {
            int issues = rows.Count(r => r.HasIssue);
            label.Visibility = VisibleIf(issues != 0);
            label.Text = "! " + issues;
            label.ToolTip = issues == 1 ? "One row needs attention" : issues + " rows need attention";
            label.SetResourceReference(TextBlock.ForegroundProperty, StatusBrushKey(rows.Any(r => r.Priority == 0) ? Level.Critical : Level.Warning));
        }

        private void TargetChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!changingSelection && TargetPicker.SelectedItem is Replica peer) BindSnapshot(peer.Name);
        }

        private void TabChanged(object sender, RoutedEventArgs e)
        {
            if (changingSelection || view == null || !(sender is RadioButton tab)) return;
            ResetView(tab);
            RenderView();
        }

        private void ResetView(RadioButton tab)
        {
            changingSelection = true;
            try
            {
                tab.IsChecked = true;
                Search.Clear();
                Filter.SelectedIndex = 0;
                memberScope = null;
                detailsOpen = true;
                Rows.SelectedItem = null;
                foreach (var col in Rows.Columns) col.SortDirection = null;
                Rows.Items.SortDescriptions.Clear();
                DetailScroll.ScrollToTop();
            }
            finally { changingSelection = false; }
        }

        private void SelectMember(Replica member)
        {
            ResetView(MemberTab);
            RenderView(member);
        }

        private void SelectPath(Replica member)
        {
            if (member == null || view.InspectConnection(member))
            {
                SelectMember(member);
                return;
            }
            if (member.GroupName == snapshot.GroupName &&
                (member == view.Target || view.Targets.Contains(member)) && view.Local.Count > 0)
            {
                ResetView(LocalTab);
                BindSnapshot(member.Name);
                if (view.Local.Any(r => r.HasIssue)) Filter.SelectedIndex = 1;
            }
            else ShowMemberDatabases(member);
        }

        private void ShowMemberDatabases(Replica member)
        {
            ResetView(DatabaseTab);
            memberScope = member;
            RenderView();
        }

        private bool InScope(AgDashboardRow row) => memberScope == null ||
            (row.Group == memberScope.GroupName && row.Instance == memberScope.Name);

        private void RenderView(Replica focus = null)
        {
            if (view == null) return;
            NameColumn.Header = Members ? "Member" : "Database";
            FirstColumn.Visibility = VisibleIf(Local);
            FirstColumn.Header = view.FirstHeader;
            ReplicaColumn.Visibility = VisibleIf(!Local && !Members);
            GroupColumn.Visibility = VisibleIf(!Local);
            ModeColumn.Visibility = RoleColumn.Visibility = VisibleIf(Members);
            LagColumn.Visibility = QueueColumn.Visibility = VisibleIf(!Members);
            StatusColumn.Header = Members ? "Health" : Local ? view.StatusHeader : "Synchronization";
            QueueColumn.Header = Local ? view.QueueHeader : "Queue";
            TargetPicker.Visibility = VisibleIf(Local && view.Targets.Count > 1);
            SearchHint.Text = Members ? "Find replica" : "Find database";
            HealthyOption.Content = Local ? "Healthy locally" : "Healthy";
            Legend.Text = Local ? view.Legend : Members ? "Replica state as reported to " + snapshot.ServerName + ". Missing remote state remains unknown." :
                "Select a row for both queues and rates. Remote replicas show the latest report received here.";

            var all = Local ? view.Local : Members ? view.Members : view.Databases;
            var scoped = all.Where(InScope).ToList();
            int healthy = scoped.Count(r => r.Healthy);
            var issues = scoped.Where(r => r.HasIssue).ToList();
            int unknown = scoped.Count(r => r.HasUnknown);
            HealthyButton.Content = new AgSignal(healthy + " of " + scoped.Count + (Local ? " healthy locally" : " healthy"), Level.Healthy);
            HealthyButton.Visibility = VisibleIf(scoped.Count > 0);
            string issueText = issues.All(r => r.Metrics?.IsSuspended == true && r.First?.IsIssue != true)
                ? (Local && view.HasPath ? (issues.Count == 1 ? " link suspended" : " links suspended") : " suspended") :
                issues.All(r => r.State.Text == "Catching up") ? " catching up" : " with issues";
            IssueButton.Content = new AgSignal(issues.Count + issueText, issues.Any(r => r.Priority == 0) ? Level.Critical : Level.Warning);
            IssueButton.Visibility = VisibleIf(issues.Count > 0);
            UnknownButton.Content = new AgSignal(unknown + (Local && view.HasPath && scoped.Where(r => r.HasUnknown).All(r => r.First.Level != Level.Unknown)
                ? (unknown == 1 ? " link not visible" : " links not visible") : " not visible"), Level.Unknown);
            UnknownButton.Visibility = VisibleIf(unknown > 0);
            ShowRows(scoped, focus);
        }

        private void ShowRows(IEnumerable<AgDashboardRow> scoped, Replica focus = null)
        {
            var previous = Rows.SelectedItem as AgDashboardRow;
            var matches = scoped.Where(r => r.Matches(Search.Text) &&
                (Filter.SelectedIndex == 0 || Filter.SelectedIndex == 1 && r.HasIssue ||
                 Filter.SelectedIndex == 2 && r.Healthy || Filter.SelectedIndex == 3 && r.HasUnknown)).ToList();
            SearchHint.Visibility = VisibleIf(Search.Text.Length == 0);
            ScopeButton.Visibility = VisibleIf(memberScope != null);
            ScopeButton.Content = memberScope?.Name + "   ×";
            var sort = Rows.Items.SortDescriptions.ToList();
            changingSelection = true;
            try
            {
                Rows.ItemsSource = matches;
                Rows.Items.SortDescriptions.Clear();
                foreach (var direction in sort)
                {
                    var column = Rows.Columns.FirstOrDefault(c => c.SortMemberPath == direction.PropertyName);
                    if (column == null || column.Visibility != Visibility.Visible) continue;
                    Rows.Items.SortDescriptions.Add(direction);
                    column.SortDirection = direction.Direction;
                }
                Rows.SelectedItem = matches.FirstOrDefault(r => focus != null ? r.Member == focus : r.SameRow(previous))
                    ?? (matches.Count > 0 ? Rows.Items[0] : null);
            }
            finally { changingSelection = false; }
            if (matches.Count == 0)
            {
                bool filtered = Search.Text.Length > 0 || Filter.SelectedIndex != 0 || memberScope != null;
                ShowEmpty(filtered ? "No matching rows." : Local ? "No local database state is visible for this group." :
                    "No replica state is visible for this group.", filtered);
            }
            else
            {
                Empty.Visibility = Visibility.Collapsed;
                if (previous == null || focus != null || !previous.SameRow(Rows.SelectedItem as AgDashboardRow))
                {
                    DetailScroll.ScrollToTop();
                    Rows.ScrollIntoView(Rows.SelectedItem);
                }
            }
            RenderDetails();
        }

        private void ShowEmpty(string text, bool canClear = false)
        {
            Empty.Visibility = Visibility.Visible;
            EmptyText.Text = text;
            ClearButton.Visibility = VisibleIf(canClear);
            Inspector.Visibility = OpenDetails.Visibility = Visibility.Collapsed;
        }

        private void FilterChanged(object sender, RoutedEventArgs e)
        {
            if (changingSelection || view == null) return;
            ShowRows((Local ? view.Local : Members ? view.Members : view.Databases).Where(InScope));
        }

        private void SummaryClick(object sender, RoutedEventArgs e)
        {
            int filter = int.Parse((string)((Button)sender).Tag);
            Filter.SelectedIndex = Filter.SelectedIndex == filter ? 0 : filter;
        }

        private void ClearClick(object sender, RoutedEventArgs e)
        {
            ResetView(Local ? LocalTab : Members ? MemberTab : DatabaseTab);
            RenderView();
        }

        private void RowSelected(object sender, SelectionChangedEventArgs e)
        {
            if (changingSelection || view == null) return;
            detailsOpen = true;
            DetailScroll.ScrollToTop();
            RenderDetails();
        }

        private void InspectClick(object sender, RoutedEventArgs e)
        {
            if (Rows.SelectedItem is AgDashboardRow row && row.Member != null) ShowMemberDatabases(row.Member);
        }

        private void ShowRowDetails(object sender, MouseButtonEventArgs e)
        {
            if (e.OriginalSource is DependencyObject source && ItemsControl.ContainerFromElement(Rows, source) is DataGridRow)
                OpenClick(sender, e);
        }

        private void OpenClick(object sender, RoutedEventArgs e)
        {
            detailsOpen = true;
            RenderDetails();
        }

        private void CloseClick(object sender, RoutedEventArgs e)
        {
            detailsOpen = false;
            RenderDetails();
        }

        private async void DashboardKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.F5 && Keyboard.Modifiers == ModifierKeys.None)
            {
                e.Handled = true;
                await RefreshAsync(true);
            }
            else if (e.Key == Key.F && Keyboard.Modifiers == ModifierKeys.Control)
            {
                e.Handled = true;
                Search.Focus();
                Search.SelectAll();
            }
            else if (e.Key == Key.Escape && !GroupPicker.IsDropDownOpen && !Filter.IsDropDownOpen &&
                !TargetPicker.IsDropDownOpen && !IntervalPicker.IsDropDownOpen)
            {
                if (Search.Text.Length > 0) Search.Clear();
                else if (memberScope != null || Filter.SelectedIndex != 0) ClearClick(sender, e);
                else if (detailsOpen) CloseClick(sender, e);
                else return;
                e.Handled = true;
            }
        }

        private void DashboardResized(object sender, SizeChangedEventArgs e)
        {
            if (!IsInitialized) return;
            double width = e.NewSize.Width;
            bool compact = e.NewSize.Height < 765;
            AutoLabel.Visibility = VisibleIf(width >= 880);
            GroupPicker.MaxWidth = Math.Max(120, Math.Min(450, width - (width >= 880 ? 605 : 510)));
            Inspector.Width = Math.Max(282, Math.Min(425, width * 0.28));
            Rows.RowHeight = compact ? 36 : 43;
            Chart.Height = compact ? 89 : 102;
            Map.Padding = compact ? new Thickness(12, 6, 12, 6) : new Thickness(20, 13, 20, 13);
            // In narrow tool panes, let the inspector cover the right edge until dismissed.
            Grid.SetColumn(Inspector, width < 970 ? 0 : 1);
            Inspector.HorizontalAlignment = HorizontalAlignment.Right;
        }

        private static Visibility VisibleIf(bool show) => show ? Visibility.Visible : Visibility.Collapsed;

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            Pause();
            history.Clear();
            refreshTimer.Tick -= TimerTick;
            Loaded -= ControlLoaded;
            Unloaded -= ControlUnloaded;
            IsVisibleChanged -= VisibilityChanged;
            Topology.MemberSelected -= SelectMember;
            Topology.PathSelected -= SelectPath;
            connectionString = null;
            themeController.Dispose();
        }
    }
}
