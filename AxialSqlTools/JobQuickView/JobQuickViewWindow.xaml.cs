using ICSharpCode.AvalonEdit.Document;
using ICSharpCode.AvalonEdit.Search;
using Microsoft.VisualStudio;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using System;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace AxialSqlTools.JobQuickView
{
    public partial class JobQuickViewWindow : UserControl, IDisposable
    {
        private readonly JobQuickViewService service;
        private readonly string serverName;
        private readonly string requestedJobName;
        private readonly CancellationTokenSource lifetime = new CancellationTokenSource();
        private readonly CancellationToken token;
        private readonly ToolWindowThemeController theme;
        private readonly SearchPanel searchPanel;
        private readonly ObservableCollection<StepDraft> drafts = new ObservableCollection<StepDraft>();
        private JobQuickViewSnapshot snapshot;
        private StepDraft selectedDraft;
        private readonly ListCollectionView stepView;
        private readonly DispatcherTimer activityTimer;
        private readonly Stopwatch activitySampleAge = Stopwatch.StartNew();
        private readonly Stopwatch activityPollAge = Stopwatch.StartNew();
        private CancellationTokenSource executionRefreshCancellation;
        private long executionRefreshVersion;
        private bool executionRefreshing;
        private bool activityStale;
        private string activityRefreshError;
        private bool loaded;
        private bool closed;
        private bool refreshing;
        private bool busy;
        private bool saving;
        private bool mutating;
        private bool applyingSnapshot;
        private bool stateUpdatePending;
        private string lastMessage;

        internal string Caption { get; private set; }
        internal string JobName => snapshot?.Name ?? requestedJobName;
        internal event EventHandler CaptionChanged;

        // WPF event handlers start work on the UI thread. Let the shell observe the
        // returned tasks, including exceptions raised outside the database calls.
        private static void RunUiTask(Func<Task> operation)
            => operation().FileAndForget("AxialSqlTools/QuickManage/Action");

        private bool CanStartJob => !closed && snapshot != null && !busy && !refreshing &&
            !activityStale && snapshot.IsRunning == false && snapshot.ExecutionStatus == "Idle";

        private void SetCaption(string value)
        {
            if (Caption == value) return;
            Caption = value;
            CaptionChanged?.Invoke(this, EventArgs.Empty);
        }

        internal JobQuickViewWindow(JobQuickViewService service, string serverName, string jobName)
        {
            this.service = service ?? throw new ArgumentNullException(nameof(service));
            this.serverName = serverName ?? string.Empty;
            requestedJobName = jobName ?? throw new ArgumentNullException(nameof(jobName));
            token = lifetime.Token;
            InitializeComponent();
            JobNameText.Text = requestedJobName;
            ServerText.Text = this.serverName;
            SetCaption(requestedJobName + " - Quick Manage");
            stepView = new ListCollectionView(drafts)
            {
                Filter = item => JobQuickViewPresentation.MatchesStep(((StepDraft)item).Latest, StepSearch.Text)
            };
            StepsList.ItemsSource = stepView;
            completedView = new ListCollectionView(executionHistory.Rows) { Filter = ShowCompleted };
            completedView.GroupDescriptions.Add(new PropertyGroupDescription(nameof(JobQuickViewExecutionRow.DayLabel)));
            HistoryList.ItemsSource = completedView;
            activityTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher)
            {
                Interval = TimeSpan.FromSeconds(1)
            };
            activityTimer.Tick += ActivityTimer_Tick;
            CommandEditor.Options.ConvertTabsToSpaces = false;
            CommandEditor.Options.IndentationSize = 4;
            CommandEditor.TextArea.Caret.PositionChanged += Caret_PositionChanged;
            searchPanel = SearchPanel.Install(CommandEditor);
            searchPanel.SetResourceReference(Control.BackgroundProperty, "AxialThemeHeaderBackgroundBrush");
            searchPanel.SetResourceReference(Control.ForegroundProperty, "AxialThemeForegroundBrush");
            theme = new ToolWindowThemeController(this, ApplyTheme);
        }

        private void Window_Loaded(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (closed) return;
            UpdateActivityTimer();
            if (loaded) return;
            loaded = true;
            JobCommandEditorSupport.ApplyHostEditorFont(CommandEditor);
            RunUiTask(RefreshAsync);
        }

        private void Window_Unloaded(object sender, RoutedEventArgs e)
        {
            activityTimer?.Stop();
            CancelExecutionRefresh();
        }

        private void Window_IsVisibleChanged(object sender, DependencyPropertyChangedEventArgs e)
        {
            UpdateActivityTimer();
        }

        private void UpdateActivityTimer()
        {
            if (activityTimer == null) return;
            if (!closed && IsLoaded && IsVisible)
                activityTimer.Start();
            else
            {
                activityTimer.Stop();
                CancelExecutionRefresh();
            }
        }

        private void ActivityTimer_Tick(object sender, EventArgs e)
        {
            if (closed || !IsLoaded || !IsVisible) return;
            if (!activityStale && executionHistory.ActiveRun != null)
            {
                executionHistory.ActiveRun.UpdateElapsed(activitySampleAge.Elapsed);
                if (selectedHistory?.IsActive == true) UpdateActiveHistoryDetails();
            }
            if (snapshot != null && !busy && !refreshing && !executionRefreshing
                && activityPollAge.Elapsed >= TimeSpan.FromSeconds(5))
                RunUiTask(RefreshExecutionAsync);
        }

        private async Task RefreshExecutionAsync()
        {
            if (closed || snapshot == null || busy || refreshing || executionRefreshing) return;
            var cancellation = CancellationTokenSource.CreateLinkedTokenSource(token);
            executionRefreshCancellation = cancellation;
            executionRefreshing = true;
            long version = ++executionRefreshVersion;
            try
            {
                var result = await service.LoadExecutionAsync(snapshot.JobId, cancellation.Token);
                if (closed || cancellation.IsCancellationRequested || version != executionRefreshVersion) return;
                // Background updates touch execution state only, never step drafts or schedules.
                PreserveExecutionHistory(result);
                snapshot.IsEnabled = result.IsEnabled;
                snapshot.IsRunning = result.IsRunning;
                snapshot.ExecutionStatus = result.ExecutionStatus;
                snapshot.RunningSince = result.RunningSince;
                snapshot.RunningDuration = result.RunningDuration;
                snapshot.AgentSessionId = result.AgentSessionId;
                snapshot.LastCompletedHistoryId = result.LastCompletedHistoryId;
                snapshot.ExecutionServer = result.ExecutionServer;
                snapshot.ServerNow = result.ServerNow;
                snapshot.ActivityStartedAt = result.ActivityStartedAt;
                snapshot.ActivityStoppedAt = result.ActivityStoppedAt;
                snapshot.LastRunStarted = result.LastRunStarted;
                snapshot.LastRunDuration = result.LastRunDuration;
                snapshot.LastRunOutcome = result.LastRunOutcome;
                snapshot.NextRun = result.NextRun;
                snapshot.History = result.History;
                snapshot.HistoryLoaded = result.HistoryLoaded;
                snapshot.HistoryNote = result.HistoryNote;
                snapshot.ActivityWarning = result.ActivityWarning;
                ApplyActivityState(result);
                bool completedSelection = ApplyHistory(snapshot);
                ApplyExecutionSummary(snapshot);
                RefreshText.Text = SampleTime(result);
                RefreshText.ToolTip = result.ActivityWarning;
                UpdateActions();
                // The user already selected this execution while it was running. Once its
                // summary appears, load its final details once; other selections stay untouched.
                if (completedSelection) await LoadSelectedHistoryAsync();
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { }
            catch (Exception ex)
            {
                if (!closed && !cancellation.IsCancellationRequested && version == executionRefreshVersion)
                {
                    MarkActivityStale(ex.Message);
                    RefreshText.Text = "Live status unavailable";
                    RefreshText.ToolTip = ex.Message;
                    UpdateActions();
                }
            }
            finally
            {
                if (ReferenceEquals(executionRefreshCancellation, cancellation))
                {
                    executionRefreshCancellation = null;
                    executionRefreshing = false;
                    activityPollAge.Restart();
                }
                cancellation.Dispose();
            }
        }

        private void CancelExecutionRefresh()
        {
            executionRefreshVersion++;
            executionRefreshCancellation?.Cancel();
            executionRefreshCancellation = null;
            executionRefreshing = false;
        }

        private void PreserveExecutionHistory(JobQuickViewSnapshot result)
        {
            if (!result.HistoryLoaded && snapshot != null)
            {
                result.History = snapshot.History;
                result.HistoryNote = snapshot.HistoryNote;
                result.LastRunStarted = snapshot.LastRunStarted;
                result.LastRunDuration = snapshot.LastRunDuration;
                result.LastRunOutcome = snapshot.LastRunOutcome;
            }
        }

        private void ApplyActivityState(JobQuickViewSnapshot result)
        {
            activityStale = !result.IsRunning.HasValue;
            activityRefreshError = activityStale ? "Current execution status is unavailable" : null;
            activitySampleAge.Restart();
            activityPollAge.Restart();
        }

        private void MarkActivityStale(string error)
        {
            activityStale = true;
            activityRefreshError = "Live status update failed";
            executionHistory.MarkActivityStale();
            RunningText.Text = "Status unavailable";
            RunningText.ToolTip = error;
            RunningSpinner.Tag = false;
            RunningTime.Visibility = Visibility.Collapsed;
            ApplyStatusBadges();
            if (snapshot != null) UpdateHistoryStatus(snapshot);
            if (selectedHistory?.IsActive == true) UpdateActiveHistoryDetails();
        }

        private async Task<bool> RefreshAsync()
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
            if (closed || busy || refreshing) return false;
            refreshing = true;
            CancelExecutionRefresh();
            if (historyDetailsLoading) ResetHistoryDetails(selectedHistory);
            CancelHistoryDetails();
            RefreshText.Text = snapshot == null ? "Loading job information..." : "Refreshing...";
            UpdateActions();
            try
            {
                var result = snapshot == null
                    ? await service.LoadAsync(requestedJobName, token)
                    : await service.LoadAsync(snapshot.JobId, token);
                if (closed) return false;
                ApplySnapshot(result);
                if (selectedHistory != null) await LoadSelectedHistoryAsync();
                if (closed) return false;
                RefreshText.Text = SampleTime(result);
                RefreshText.ToolTip = result.ActivityWarning;
                if (!string.IsNullOrWhiteSpace(result.ActivityWarning))
                {
                    ShowMessage(result.ActivityWarning, false);
                }
                else
                {
                    ShowMessage("Job information refreshed.", false);
                }
                return true;
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { return false; }
            catch (Exception ex)
            {
                if (!closed)
                {
                    RefreshText.Text = "Refresh failed";
                    MarkActivityStale(ex.Message);
                    ShowMessage("Could not refresh this job. " + ex.Message +
                        (snapshot == null ? " Use Refresh to retry." : " Displayed information may be out of date; drafts are preserved."), true);
                    if (snapshot == null)
                    {
                        ScheduleStatusText.Text = "Schedules could not be loaded. Use Refresh to retry.";
                        HistoryStatusText.Text = string.Empty;
                        HistoryEmptyText.Text = "Execution history could not be loaded. Use Refresh to retry.";
                        LastRunSummaryText.Text = "Unavailable";
                        NextRunText.Text = "Unavailable";
                        EnabledText.Text = "Unknown";
                        RunningText.Text = "Status unknown";
                        ApplyStatusBadges();
                        EditorEmptyText.Text = "Job steps could not be loaded. Use Refresh to retry.";
                    }
                }
                return false;
            }
            finally
            {
                refreshing = false;
                activityPollAge.Restart();
                if (!closed) UpdateActions();
            }
        }

        private void ApplySnapshot(JobQuickViewSnapshot result)
        {
            PreserveExecutionHistory(result);
            snapshot = result;
            ApplyActivityState(result);
            JobNameText.Text = result.Name;
            JobNameText.ToolTip = result.Name;
            OwnerText.Text = "Owner  " + EmptyValue(result.Owner);
            DetailsServer.Text = serverName;
            DetailsOwner.Text = EmptyValue(result.Owner);
            DescriptionText.Text = EmptyValue(result.Description, "No description.");
            CategoryText.Text = EmptyValue(result.Category);
            CreatedText.Text = ServerDate(result.CreatedAt);
            ModifiedText.Text = ServerDate(result.ModifiedAt);
            JobIdText.Text = result.JobId.ToString();
            var initial = result.Steps.FirstOrDefault(step => step.StepId == result.StartStepId);
            InitialStepText.Text = initial == null ? "Not available" : initial.StepId + ". " + initial.Name;
            ScheduleStatusText.Text = !result.SchedulesLoaded ? "Schedules could not be loaded. Use Refresh to retry." :
                result.Schedules.Count == 0 ? "No schedules attached. This job can be started manually." :
                result.Schedules.Count(s => s.IsEnabled) + " enabled / " + result.Schedules.Count + " total";
            SchedulesGrid.ItemsSource = result.Schedules.Select(schedule => new ScheduleRow
            {
                Name = schedule.Name,
                Status = schedule.IsEnabled ? "Enabled" : "Disabled",
                Description = EmptyValue(schedule.Description),
                NextRun = !schedule.IsEnabled ? "Schedule disabled" :
                    JobQuickViewPresentation.ServerTime(schedule.NextRun, result.ServerNow, "No scheduled time")
            }).ToList();
            ScheduleNoteText.Text = JobQuickViewSnapshot.NextRunNote;
            ApplyHistory(result);
            ApplyExecutionSummary(result);

            // Keep the original server command as the concurrency baseline for every draft.
            // A server refresh may update clean documents, but never replaces unsaved work.
            var previousSelection = selectedDraft;
            applyingSnapshot = true;
            try
            {
                var existing = drafts.ToDictionary(d => d.Original.StepUid);
                var next = new System.Collections.Generic.List<StepDraft>();
                foreach (var step in result.Steps)
                {
                    if (existing.TryGetValue(step.StepUid, out var draft)) draft.Merge(step);
                    else
                    {
                        draft = new StepDraft(step);
                        draft.PropertyChanged += Draft_Changed;
                    }
                    draft.SetStartingStep(result.StartStepId);
                    next.Add(draft);
                    existing.Remove(step.StepUid);
                }
                foreach (var removed in existing.Values)
                {
                    if (removed.IsDirty)
                    {
                        removed.MarkRemoved();
                        next.Add(removed);
                    }
                    else removed.PropertyChanged -= Draft_Changed;
                }
                if (!drafts.SequenceEqual(next))
                {
                    drafts.Clear();
                    foreach (var draft in next) drafts.Add(draft);
                }
                stepView.Refresh();
                SelectVisibleStep(previousSelection);
            }
            finally { applyingSnapshot = false; }
            StepsCountText.Text = result.Steps.Count.ToString(CultureInfo.CurrentCulture);
            SelectDraft(StepsList.SelectedItem as StepDraft);
        }

        private static string SampleTime(JobQuickViewSnapshot result)
            => result.ServerNow.HasValue
                ? "Updated " + result.ServerNow.Value.ToString("HH:mm:ss", CultureInfo.InvariantCulture) + "  ·  Server time"
                : "Checked " + DateTime.Now.ToString("T", CultureInfo.CurrentCulture) + "  ·  Local time";

        private void ApplyExecutionSummary(JobQuickViewSnapshot result)
        {
            EnabledText.Text = result.IsEnabled ? "Enabled" : "Disabled";
            RunningText.Text = activityStale ? "Status unknown" : EmptyValue(result.ExecutionStatus, "Status unknown");
            RunningText.ToolTip = result.RunningSince.HasValue ? "Started " + ServerDate(result.RunningSince) + " (server local time)" : null;
            RunningSpinner.Tag = result.IsRunning == true && !activityStale;
            ApplyStatusBadges();

            // During Completing the final row may already exist in msdb. Use the reconciled
            // list so Last run always opens the same execution as the newest timeline mark.
            bool pending = JobQuickViewPresentation.HasPendingSummary(result);
            var latest = pending ? null : recentRows.LastOrDefault()?.Item;
            bool useFallback = pending || result.History.Count == 0;
            if (pending) LastRunButton.ToolTip = "Waiting for SQL Server Agent to record the execution summary.";
            string outcome = latest?.Outcome ?? (useFallback ? result.LastRunOutcome : null);
            DateTime? started = latest?.StartedAt ?? (useFallback ? result.LastRunStarted : null);
            var duration = latest?.Duration ?? (useFallback ? result.LastRunDuration : null);
            LastRunMark.DataContext = pending ? null : recentRows.LastOrDefault();
            LastRunMark.Visibility = latest == null ? Visibility.Collapsed : Visibility.Visible;
            LastRunSummaryText.Text = EmptyValue(outcome, result.HistoryLoaded ? "No history" : "Unavailable");
            LastRunSummaryText.SetResourceReference(TextBlock.ForegroundProperty,
                outcome == "Failed" ? "QuickManageRedForegroundBrush" : outcome == "Succeeded"
                    ? "QuickManageGreenForegroundBrush" : "QuickManageMutedBrush");
            LastRunDetailText.Text = JobQuickViewPresentation.ServerTime(started, result.ServerNow, string.Empty) +
                (duration.HasValue ? "   |   " + JobQuickViewPresentation.Duration(duration) : string.Empty);
            NextRunText.Text = !result.IsEnabled ? "Job disabled" :
                JobQuickViewPresentation.ServerTime(result.NextRun, result.ServerNow, "No scheduled time");
            NextRunText.ToolTip = NextRunText.Text + Environment.NewLine + (!result.IsEnabled
                ? "Enable the job to allow scheduled runs" : JobQuickViewSnapshot.NextRunNote);
        }

        private void SelectVisibleStep(StepDraft preferred)
        {
            var visible = stepView.Cast<StepDraft>();
            StepsList.SelectedItem = preferred != null && stepView.Contains(preferred) ? preferred :
                visible.FirstOrDefault(d => d.IsStartingStep) ?? visible.FirstOrDefault();
        }

        private void StepSearch_Changed(object sender, TextChangedEventArgs e)
        {
            if (stepView == null || closed || applyingSnapshot) return;
            applyingSnapshot = true;
            try
            {
                stepView.Refresh();
                SelectVisibleStep(selectedDraft);
            }
            finally { applyingSnapshot = false; }
            SelectDraft(StepsList.SelectedItem as StepDraft);
        }

        private void ClearSearch_Click(object sender, RoutedEventArgs e) => StepSearch.Clear();

        private void StepSearch_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape) StepSearch.Clear();
            else if (e.Key == Key.Enter && selectedDraft != null) CommandEditor.Focus();
            else return;
            e.Handled = true;
        }

        private void Steps_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!applyingSnapshot) SelectDraft(StepsList.SelectedItem as StepDraft);
        }

        private void SelectDraft(StepDraft draft)
        {
            if (!ReferenceEquals(selectedDraft, draft))
            {
                if (selectedDraft != null)
                {
                    selectedDraft.CaretOffset = CommandEditor.CaretOffset;
                    selectedDraft.VerticalOffset = CommandEditor.VerticalOffset;
                }
                selectedDraft = draft;
                CommandEditor.Document = draft?.Document ?? new TextDocument();
                if (draft != null)
                {
                    CommandEditor.CaretOffset = Math.Min(draft.CaretOffset, draft.Document.TextLength);
                    CommandEditor.ScrollToVerticalOffset(draft.VerticalOffset);
                }
            }
            // The editor footer and step list observe the same draft, including format/undo/redo.
            EditorFooter.DataContext = draft;
            EditorEmptyText.Visibility = draft == null ? Visibility.Visible : Visibility.Collapsed;
            EditorEmptyText.Text = snapshot == null ? "Loading job steps..." :
                drafts.Count == 0 ? "This job has no steps." : "No matching steps. Clear the filter to see all steps.";
            StepNameText.Text = draft == null ? "Select a job step" : draft.DisplayName;
            StepContextText.Text = draft?.Details ?? string.Empty;
            StepFlow.Visibility = draft == null ? Visibility.Collapsed : Visibility.Visible;
            SuccessText.Text = EmptyValue(draft?.Latest.SuccessAction);
            FailureText.Text = EmptyValue(draft?.Latest.FailureAction);
            StartStepText.Text = draft == null ? "Start from step" : "Start from step " + draft.Latest.StepId;
            ApplyEditorTheme();
            UpdateActions();
        }

        private void Draft_Changed(object sender, PropertyChangedEventArgs e)
        {
            if (closed || applyingSnapshot || stateUpdatePending) return;
            stateUpdatePending = true;
            RunUiTask(async () =>
            {
                await Task.Yield();
                stateUpdatePending = false;
                if (!closed) UpdateActions();
            });
        }

        private void UpdateActions()
        {
            if (closed) return;
            bool canAct = snapshot != null && !busy && !refreshing;
            bool running = snapshot?.IsRunning == true;
            StartActions.Visibility = running ? Visibility.Collapsed : Visibility.Visible;
            StopButton.Visibility = running ? Visibility.Visible : Visibility.Collapsed;
            StartButton.IsEnabled = CanStartJob;
            StartMenuButton.IsEnabled = CanStartJob && snapshot.Steps.Any(step => step.StepUid != Guid.Empty);
            StartStepButton.IsEnabled = CanStartJob && selectedDraft != null && !selectedDraft.IsRemoved &&
                selectedDraft.Latest.StepUid != Guid.Empty;
            StartStepButton.ToolTip = activityStale ? "Refresh to confirm the job is idle before starting it."
                : running ? "Wait for the current execution to finish before starting another."
                : selectedDraft == null
                ? "Select a step to start the job from that point using its saved commands."
                : selectedDraft.IsRemoved ? "This step was removed from the job. Refresh and select an existing step."
                : "Start the job at step " + selectedDraft.DisplayName + ". Uses the commands saved on the server " +
                    "and follows the job's configured success and failure actions.";
            StopButton.IsEnabled = canAct && !activityStale && running;
            EnabledButton.IsEnabled = canAct && !activityStale;
            RefreshButton.IsEnabled = !busy && !refreshing;
            HistoryList.IsEnabled = RecentRuns.IsEnabled = ActiveRunButton.IsEnabled = OutcomeFilter.IsEnabled = !refreshing;
            LastRunButton.IsEnabled = !refreshing && recentRows.Length > 0 && !JobQuickViewPresentation.HasPendingSummary(snapshot);
            HistoryDetailsRetryButton.IsEnabled = selectedHistory != null && !historyDetailsLoading && !refreshing;
            UpdateOpenStep();
            StepsList.IsEnabled = StepSearch.IsEnabled = ClearSearchButton.IsEnabled = !busy;
            CommandEditor.IsReadOnly = selectedDraft == null || busy;
            FormatButton.IsEnabled = !busy && !refreshing && selectedDraft?.Original.IsSql == true && !selectedDraft.IsRemoved;
            FindButton.IsEnabled = selectedDraft != null;
            // Child buttons bind to StepDraft.CanSave/IsDirty. Do not overwrite those bindings.
            EditorActions.IsEnabled = canAct;
            int dirtyCount = drafts.Count(d => d.IsDirty);
            DirtyMarker.Visibility = dirtyCount == 0 ? Visibility.Collapsed : Visibility.Visible;
            DirtyMarker.ToolTip = dirtyCount + " unsaved step(s)";
            SetCaption((dirtyCount == 0 ? string.Empty : "* ") + JobName + " - Quick Manage");
            Caret_PositionChanged(null, EventArgs.Empty);
        }

        private void Refresh_Click(object sender, RoutedEventArgs e) { RunUiTask(RefreshAsync); }

        private ContextMenu NewActionMenu(Button button)
        {
            var menu = new ContextMenu
            {
                PlacementTarget = button,
                Placement = PlacementMode.Bottom,
                MaxHeight = Math.Max(190, ActualHeight * 0.65),
                Style = (Style)FindResource("JobMenu"),
                ItemContainerStyle = (Style)FindResource(typeof(MenuItem))
            };
            // The popup is a separate visual tree. Share the current host palette.
            foreach (string key in Resources.Keys.OfType<string>().Where(k => k.StartsWith("AxialTheme", StringComparison.Ordinal)))
                menu.Resources[key] = Resources[key];
            return menu;
        }

        private void EnabledMenu_Click(object sender, RoutedEventArgs e)
        {
            if (snapshot == null || !EnabledButton.IsEnabled) return;
            var menu = NewActionMenu(EnabledButton);
            var action = new MenuItem { Header = snapshot.IsEnabled ? "Disable job" : "Enable job", Tag = !snapshot.IsEnabled };
            action.Click += Enabled_Click;
            menu.Items.Add(action);
            menu.IsOpen = true;
        }

        private void Enabled_Click(object sender, RoutedEventArgs e)
        {
            bool enabled = (bool)((MenuItem)sender).Tag;
            if (closed || !EnabledButton.IsEnabled || snapshot.IsEnabled == enabled) return;
            string action = enabled ? "Enable" : "Disable";
            if (!Confirm(action + " '" + JobName + "' on " + serverName + "?" +
                (enabled ? string.Empty : " Scheduled starts will be disabled. This does not stop an active execution."), action + " job")) return;
            if (!EnabledButton.IsEnabled || snapshot.IsEnabled == enabled) return;
            RunUiTask(() => RunActionAsync(() => service.SetEnabledAsync(snapshot.JobId, enabled, token), enabled ? "Job enabled." : "Job disabled."));
        }

        private void StartMenu_Click(object sender, RoutedEventArgs e)
        {
            if (!CanStartJob) return;
            var menu = NewActionMenu(StartMenuButton);
            menu.Items.Add(new MenuItem { Header = "Start from a saved step", IsEnabled = false });
            foreach (var step in snapshot.Steps.Where(s => s.StepUid != Guid.Empty))
            {
                var item = new MenuItem
                {
                    Header = new TextBlock { Text = step.StepId + ".  " + step.Name, MaxWidth = 420, TextTrimming = TextTrimming.CharacterEllipsis },
                    ToolTip = step.Name,
                    Tag = step
                };
                item.Click += StartStep_Click;
                menu.Items.Add(item);
            }
            menu.IsOpen = true;
        }

        private void Start_Click(object sender, RoutedEventArgs e)
        {
            if (!CanStartJob) return;
            if (drafts.Any(d => d.IsDirty) && !Confirm(
                "There are unsaved step changes. Start the job using its currently saved commands?",
                "Start job")) return;
            if (!CanStartJob) return;
            RunUiTask(() => RunActionAsync(() => service.StartAsync(snapshot.JobId, token), "Start requested. SQL Server Agent will update the running status."));
        }

        private void StartStep_Click(object sender, RoutedEventArgs e)
        {
            if (!CanStartJob) return;
            var step = sender is MenuItem item ? item.Tag as JobQuickViewStep :
                selectedDraft?.IsRemoved == false ? selectedDraft.Latest : null;
            if (step == null || step.StepUid == Guid.Empty || !snapshot.Steps.Contains(step)) return;
            string stepLabel = "step " + step.StepId + " ('" + step.Name + "')";
            string edits = drafts.Any(d => d.IsDirty) ? " Unsaved edits will not run." : string.Empty;
            if (!Confirm("Start '" + JobName + "' on " + serverName + " from " + stepLabel +
                "? This execution uses saved commands and follows the configured success and failure actions." + edits,
                "Start job from selected step")) return;
            if (!CanStartJob || !snapshot.Steps.Contains(step)) return;
            RunUiTask(() => RunActionAsync(() => service.StartFromStepAsync(snapshot.JobId, step.StepUid, token),
                "Start requested from " + stepLabel + ". SQL Server Agent will update the running status."));
        }

        private void Stop_Click(object sender, RoutedEventArgs e)
        {
            var active = executionHistory.ActiveRun;
            if (active == null || !StopButton.IsEnabled) return;
            if (!Confirm("Stop the current execution of '" + JobName + "' on " + serverName + "?", "Stop job", warning: true)) return;
            if (closed || !StopButton.IsEnabled || active != executionHistory.ActiveRun) return;
            RunUiTask(() => RunActionAsync(() => service.StopAsync(snapshot.JobId, token), "Stop requested. SQL Server Agent may need time to finish stopping the job."));
        }

        private async Task RunActionAsync(Func<Task> action, string successMessage)
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
            if (closed || busy || refreshing || snapshot == null) return;
            CancelExecutionRefresh();
            busy = true;
            mutating = true;
            UpdateActions();
            bool succeeded = false;
            try
            {
                await action();
                succeeded = !closed;
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { }
            catch (Exception ex) { if (!closed) ShowMessage(ex.Message, true); }
            finally
            {
                busy = false;
                mutating = false;
                if (!closed) UpdateActions();
            }
            if (succeeded)
            {
                bool refreshed = await RefreshAsync();
                if (closed) return;
                string warning = !refreshed ? lastMessage : snapshot.ActivityWarning;
                ShowMessage(successMessage + (string.IsNullOrWhiteSpace(warning) ? string.Empty : "\r\n" + warning), !refreshed);
            }
        }

        private void Save_Click(object sender, RoutedEventArgs e) { RunUiTask(SaveSelectedAsync); }

        private async Task SaveSelectedAsync()
        {
            if (closed || busy || refreshing || snapshot == null || selectedDraft == null || !selectedDraft.IsDirty || selectedDraft.IsRemoved) return;
            var draft = selectedDraft;
            string command = draft.Document.Text;
            saving = true;
            try
            {
                await RunActionAsync(async () =>
                {
                    await service.SaveStepCommandAsync(snapshot.JobId, draft.Original, command, token);
                    if (!closed) draft.AcceptSaved(command);
                }, "Step " + draft.Original.StepId + " command saved.");
            }
            finally { saving = false; }
        }

        private void Discard_Click(object sender, RoutedEventArgs e)
        {
            if (busy || selectedDraft == null || !selectedDraft.IsDirty) return;
            var draft = selectedDraft;
            if (!Confirm("Discard unsaved changes to step '" + draft.Latest.Name + "'?", "Discard step changes")) return;
            if (draft.IsRemoved)
            {
                draft.PropertyChanged -= Draft_Changed;
                drafts.Remove(draft);
                SelectVisibleStep(null);
            }
            else draft.Discard();
            SelectDraft(StepsList.SelectedItem as StepDraft);
        }

        private void Format_Click(object sender, RoutedEventArgs e) { RunUiTask(FormatSelectedAsync); }

        private async Task FormatSelectedAsync()
        {
            await ThreadHelper.JoinableTaskFactory.SwitchToMainThreadAsync();
            if (closed || busy || refreshing || selectedDraft?.Original.IsSql != true || selectedDraft.IsRemoved) return;
            var draft = selectedDraft;
            int start = CommandEditor.SelectionLength == 0 ? 0 : CommandEditor.SelectionStart;
            int length = CommandEditor.SelectionLength == 0 ? draft.Document.TextLength : CommandEditor.SelectionLength;
            string source = draft.Document.GetText(start, length);
            if (string.IsNullOrWhiteSpace(source)) return;
            busy = true;
            UpdateActions();
            try
            {
                var settings = SettingsManager.GetTSqlCodeFormatSettings();
                // Operational comments must survive a command-only edit. This settings copy is not persisted.
                settings.preserveComments = true;
                // Global settings work even when no ordinary SSMS query tab is open.
                var formatter = await SsmsFormatterHost.CreateAsync(null, token, settings.disregardSsmsFormatterSettings);
                string formatted = await Task.Run(() => TSqlFormatter.FormatCode(source, settings, formatter.Parser, formatter.Generator), token);
                token.ThrowIfCancellationRequested();
                if (!string.Equals(source, formatted, StringComparison.Ordinal))
                {
                    using (draft.Document.RunUpdate()) draft.Document.Replace(start, length, formatted);
                    CommandEditor.Select(start, formatted.Length);
                }
                draft.NotifyStateChanged();
            }
            catch (OperationCanceledException) when (token.IsCancellationRequested) { }
            catch (Exception ex)
            {
                if (!closed) ShowMessage("SQL could not be formatted; the command is unchanged. SQL Server Agent tokens or unsupported syntax may prevent formatting. " + ex.Message, true);
            }
            finally
            {
                busy = false;
                if (!closed) UpdateActions();
            }
        }

        private void Find_Click(object sender, RoutedEventArgs e)
        {
            if (selectedDraft == null) return;
            MainTabs.SelectedItem = StepsTab;
            searchPanel.Open();
            searchPanel.Reactivate();
        }

        private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.F5 && Keyboard.Modifiers == ModifierKeys.None)
            {
                e.Handled = true;
                RunUiTask(RefreshAsync);
            }
            else if (e.Key == Key.F && Keyboard.Modifiers == ModifierKeys.Control)
            {
                e.Handled = true;
                Find_Click(sender, e);
            }
            else if (e.Key == Key.S && Keyboard.Modifiers == ModifierKeys.Control)
            {
                e.Handled = true;
                MainTabs.SelectedItem = StepsTab;
                RunUiTask(SaveSelectedAsync);
            }
            else if (e.Key == Key.F && Keyboard.Modifiers == (ModifierKeys.Control | ModifierKeys.Shift))
            {
                e.Handled = true;
                MainTabs.SelectedItem = StepsTab;
                RunUiTask(FormatSelectedAsync);
            }
        }

        private void Editor_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            if (Keyboard.Modifiers != ModifierKeys.Control) return;
            CommandEditor.FontSize = Math.Max(9, Math.Min(28, CommandEditor.FontSize + (e.Delta > 0 ? 1 : -1)));
            e.Handled = true;
        }

        private void Caret_PositionChanged(object sender, EventArgs e)
        {
            if (CaretText == null) return;
            CaretText.Text = selectedDraft == null ? string.Empty :
                "Ln " + CommandEditor.TextArea.Caret.Line + ", Col " + CommandEditor.TextArea.Caret.Column;
        }

        private void ApplyTheme()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            ApplySemanticColors();
            ApplyStatusBadges();
            ApplyEditorTheme();
        }

        private void ApplySemanticColors()
        {
            var background = VsThemeBrushResolver.GetBrushColor(Background, SystemColors.WindowColor);
            var foreground = VsThemeBrushResolver.GetBrushColor(Foreground, SystemColors.WindowTextColor);
            bool light = VsThemeBrushResolver.GetRelativeLuminance(background) > 0.6;
            Color accent = light ? Color.FromRgb(0x00, 0x67, 0xBA) : Color.FromRgb(0x7D, 0xBC, 0xFF);
            Color green = light ? Color.FromRgb(0x08, 0x76, 0x4D) : Color.FromRgb(0x67, 0xD8, 0xAE);
            Color selection = VsThemeBrushResolver.BlendColors(background, accent, light ? 0.09 : 0.15);

            void BrushResource(string key, Color value, bool text = false, bool surface = false)
            {
                if (text)
                {
                    value = VsThemeBrushResolver.EnsureTextContrast(value, selection, foreground);
                    value = VsThemeBrushResolver.EnsureTextContrast(value, background, foreground);
                }
                Resources["QuickManage" + key + "Brush"] = SystemParameters.HighContrast
                    ? (surface ? SystemColors.WindowBrush : SystemColors.WindowTextBrush) : new SolidColorBrush(value);
            }

            BrushResource("GreenForeground", green, true);
            BrushResource("BlueForeground", accent, true);
            BrushResource("AmberForeground", light ? Color.FromRgb(0x96, 0x57, 0x08) : Color.FromRgb(0xFF, 0xD0, 0x76), true);
            BrushResource("RedForeground", light ? Color.FromRgb(0xBD, 0x30, 0x2C) : Color.FromRgb(0xFF, 0x99, 0x91), true);
            BrushResource("GoodBar", light ? Color.FromRgb(0x48, 0xAE, 0x88) : green);
            BrushResource("Duration", VsThemeBrushResolver.BlendColors(background, accent, 0.62));
            BrushResource("Muted", VsThemeBrushResolver.BlendColors(background, foreground, 0.64), true);
            BrushResource("Selection", selection, surface: true);
            BrushResource("Line", VsThemeBrushResolver.BlendColors(background, foreground, light ? 0.15 : 0.19));
            BrushResource("Hover", VsThemeBrushResolver.BlendColors(background, accent, light ? 0.05 : 0.09), surface: true);
            BrushResource("Surface", VsThemeBrushResolver.BlendColors(background, accent, light ? 0.035 : 0.045), surface: true);
        }

        private void ApplyStatusBadges()
        {
            EnabledText.SetResourceReference(TextBlock.ForegroundProperty, snapshot?.IsEnabled == true
                ? "QuickManageGreenForegroundBrush" : "QuickManageAmberForegroundBrush");
            RunningText.SetResourceReference(TextBlock.ForegroundProperty, activityStale || snapshot?.IsRunning == null
                ? "QuickManageAmberForegroundBrush" : snapshot.IsRunning == true ? "QuickManageBlueForegroundBrush" : "QuickManageMutedBrush");
        }

        private void ApplyEditorTheme()
        {
            JobCommandEditorSupport.ApplyTheme(CommandEditor, this, selectedDraft?.Latest.Subsystem);
        }

        private void ShowMessage(string message, bool error)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            lastMessage = message;
            try
            {
                var statusBar = ServiceProvider.GlobalProvider.GetService(typeof(SVsStatusbar)) as IVsStatusbar;
                // The shared host status bar is a single line; retain all message text.
                string text = ("Quick Manage - " + JobName + ": " + (error ? "Error: " : string.Empty) + message)
                    .Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' ');
                statusBar?.SetText(text);
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                // A host notification failure must not turn a completed job action into a failure.
                System.Diagnostics.Debug.WriteLine("Quick Manage status bar: " + ex.Message);
            }
        }

        private static bool Confirm(string message, string title, bool warning = false)
        {
            // The pane is hosted by SSMS, not by a standalone WPF Window.
            return VsShellUtilities.ShowMessageBox(ServiceProvider.GlobalProvider, message, title,
                warning ? OLEMSGICON.OLEMSGICON_WARNING : OLEMSGICON.OLEMSGICON_QUERY,
                OLEMSGBUTTON.OLEMSGBUTTON_YESNO, OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_SECOND) == (int)System.Windows.Forms.DialogResult.Yes;
        }

        private void Layout_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            bool compact = e.NewSize.Height < 650;
            RecentCaption.Visibility = e.NewSize.Width < 1020 ? Visibility.Collapsed : Visibility.Visible;
            HistoryEntriesGrid.RowHeight = compact ? 30 : 37;
            HistoryEntriesGrid.MaxHeight = Math.Max(124, (e.NewSize.Height - 310) * 0.56);
        }

        internal bool CanClose()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (closed) return true;
            if (saving || mutating)
            {
                ShowMessage("A job action is in progress. Wait for it to finish before closing this tab.", false);
                return false;
            }
            int count = drafts.Count(d => d.IsDirty);
            return count == 0 || Confirm("There are unsaved commands in " + count + " step(s). Close and discard those changes?",
                "Unsaved step changes", warning: true);
        }

        public void Dispose()
        {
            if (closed) return;
            closed = true;
            activityTimer.Stop();
            activityTimer.Tick -= ActivityTimer_Tick;
            RunningSpinner.Tag = false;
            executionHistory.MarkActivityStale();
            CancelExecutionRefresh();
            CancelHistoryDetails();
            lifetime.Cancel();
            lifetime.Dispose();
            theme.Dispose();
            searchPanel.Uninstall();
            CommandEditor.TextArea.Caret.PositionChanged -= Caret_PositionChanged;
            foreach (var draft in drafts) draft.PropertyChanged -= Draft_Changed;
        }

        private static string ServerDate(DateTime? value, string fallback = "Not available")
            => value.HasValue ? value.Value.ToString("g", CultureInfo.CurrentCulture) : fallback;

        private static string EmptyValue(string value, string fallback = "Not available")
            => string.IsNullOrWhiteSpace(value) ? fallback : value;

        private sealed class ScheduleRow
        {
            public string Name { get; set; }
            public string Status { get; set; }
            public string Description { get; set; }
            public string NextRun { get; set; }
        }

        private sealed class StepDraft : INotifyPropertyChanged
        {
            private string baseline;
            public JobQuickViewStep Original { get; private set; }
            public JobQuickViewStep Latest { get; private set; }
            public TextDocument Document { get; }
            public int CaretOffset { get; set; }
            public double VerticalOffset { get; set; }
            public bool IsRemoved { get; private set; }
            public bool IsStartingStep { get; private set; }
            public bool IsDirty => !string.Equals(baseline, Document.Text, StringComparison.Ordinal);
            public bool CanSave => IsDirty && !IsRemoved;
            public bool HasWarning => IsRemoved || HasRemoteChanges;
            public string EditorStatus => IsRemoved ? "This step was removed on the server. Copy your draft before discarding it." :
                HasRemoteChanges ? "The command or execution context changed on the server. Your draft is preserved; discard it to load that version." :
                IsDirty ? "Unsaved changes" : "Saved";
            public bool HasRemoteChanges => IsDirty &&
                (!string.Equals(baseline, Latest.Command ?? string.Empty, StringComparison.Ordinal) || Original.StepId != Latest.StepId ||
                 !string.Equals(Original.Subsystem, Latest.Subsystem, StringComparison.Ordinal) ||
                 !string.Equals(Original.DatabaseName, Latest.DatabaseName, StringComparison.Ordinal) ||
                 !string.Equals(Original.DatabaseUserName, Latest.DatabaseUserName, StringComparison.Ordinal) || Original.ProxyId != Latest.ProxyId);
            public string DisplayName => Latest.StepId + ". " + Latest.Name;
            public string Details => (Latest.IsSql ? "T-SQL" : Latest.Subsystem) + (string.IsNullOrWhiteSpace(Latest.DatabaseName) ? string.Empty : "  ·  " + Latest.DatabaseName);
            public string EditState => IsRemoved ? "Removed on server - draft retained" : HasRemoteChanges ? "Changed on server - draft retained" : IsDirty ? "Unsaved changes" : string.Empty;
            public event PropertyChangedEventHandler PropertyChanged;

            public StepDraft(JobQuickViewStep step)
            {
                Original = Latest = step;
                baseline = step.Command ?? string.Empty;
                Document = new TextDocument(baseline);
                Document.TextChanged += (sender, args) => Notify();
            }

            public void Merge(JobQuickViewStep step)
            {
                bool dirty = IsDirty;
                Latest = step;
                IsRemoved = false;
                if (!dirty) ResetToLatest();
                Notify();
            }

            public void AcceptSaved(string command)
            {
                Original.Command = command;
                Latest = Original;
                baseline = command;
                Notify();
            }

            public void Discard()
            {
                ResetToLatest();
                Notify();
            }

            public void SetStartingStep(int startStepId)
            {
                bool isStartingStep = !IsRemoved && Latest.StepId == startStepId;
                if (IsStartingStep == isStartingStep) return;
                IsStartingStep = isStartingStep;
                Notify();
            }

            public void MarkRemoved() { IsRemoved = true; IsStartingStep = false; Notify(); }
            public void NotifyStateChanged() { Notify(); }

            private void ResetToLatest()
            {
                Original = Latest;
                baseline = Latest.Command ?? string.Empty;
                if (!string.Equals(Document.Text, baseline, StringComparison.Ordinal))
                {
                    Document.Text = baseline;
                    Document.UndoStack.ClearAll();
                }
            }

            private void Notify() { PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(string.Empty)); }
        }
    }
}
