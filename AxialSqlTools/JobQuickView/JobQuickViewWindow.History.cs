using Microsoft.VisualStudio.Shell;
using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace AxialSqlTools.JobQuickView
{
    public partial class JobQuickViewWindow
    {
        private readonly JobQuickViewExecutionHistory executionHistory = new JobQuickViewExecutionHistory();
        private readonly ListCollectionView completedView;
        private JobQuickViewExecutionRow[] recentRows = Array.Empty<JobQuickViewExecutionRow>();
        private JobQuickViewExecutionRow selectedHistory;
        private JobQuickViewExecutionRow backToRun;
        private JobQuickViewHistoryRun loadedHistory;
        private CancellationTokenSource historyDetailsCancellation;
        private long historyDetailsVersion;
        private bool historyDetailsLoading;
        private bool applyingHistory;
        private int? outcomeFilter;

        private bool ShowCompleted(object item)
            => item is JobQuickViewExecutionRow row && !row.IsActive &&
               (!outcomeFilter.HasValue || row.Item.RunStatus == outcomeFilter.Value);

        private void UpdateHistoryStatus(JobQuickViewSnapshot result)
        {
            HistoryStatusText.Text = completedView.Count.ToString(CultureInfo.CurrentCulture);
            HistoryStatusText.ToolTip = "Completed executions matching the filter. " + result.HistoryNote;
            HistoryNoteText.Text = !result.HistoryLoaded ? "History refresh failed. Previously loaded runs may be out of date."
                : activityStale ? EmptyValue(activityRefreshError, "Current execution status unavailable.") : string.Empty;
            HistoryNoteText.Visibility = string.IsNullOrEmpty(HistoryNoteText.Text) ? Visibility.Collapsed : Visibility.Visible;
            HistoryEmptyText.Text = outcomeFilter.HasValue ? "No matching executions."
                : result.HistoryLoaded ? "No retained executions. The job may be new or its history was purged."
                : "Execution history unavailable. Use Refresh to retry.";
            HistoryEmptyText.Visibility = completedView.IsEmpty ? Visibility.Visible : Visibility.Collapsed;
        }

        private bool ApplyHistory(JobQuickViewSnapshot result)
        {
            var previous = selectedHistory;
            applyingHistory = true;
            try
            {
                var selection = executionHistory.Apply(result, previous, serverName);
                // A selected live run should remain visible when its summary arrives, even if
                // its outcome does not match the previous filter.
                if (selection != null && !selection.IsActive && !ShowCompleted(selection)) ClearOutcomeFilter();
                SetHistorySelection(selection);
                var active = executionHistory.ActiveRun;
                ActiveRunButton.DataContext = active;
                ActiveRunButton.Visibility = active == null ? Visibility.Collapsed : Visibility.Visible;
                RunningTime.DataContext = active;
                RunningTime.Visibility = active?.IsAnimating == true ? Visibility.Visible : Visibility.Collapsed;
                var recent = JobQuickViewPresentation.RecentRuns(executionHistory.Rows);
                if (!recent.SequenceEqual(recentRows))
                {
                    recentRows = recent;
                    RecentRuns.ItemsSource = recentRows;
                    RecentCaption.Text = recent.Length > 0 ? "Last " + recent.Length + (recent.Length == 1 ? " run" : " runs") : string.Empty;
                }
                LastRunButton.ToolTip = recentRows.LastOrDefault()?.RunToolTip ?? "No completed execution available.";
            }
            finally { applyingHistory = false; }

            bool changed = previous != selectedHistory;
            if (changed)
            {
                CancelHistoryDetails();
                ResetHistoryDetails(selectedHistory);
            }
            else if (selectedHistory?.IsActive == true) UpdateActiveHistoryDetails();
            UpdateHistoryStatus(result);
            UpdateActions();
            return changed && selectedHistory != null && !selectedHistory.IsActive;
        }

        private void SetHistorySelection(JobQuickViewExecutionRow selection)
        {
            if (selectedHistory != selection)
            {
                if (selectedHistory != null) selectedHistory.IsSelected = false;
                selectedHistory = selection;
                if (selection != null) selection.IsSelected = true;
                backToRun = null;
                BackToRunButton.Visibility = Visibility.Collapsed;
            }
            HistoryList.SelectedItem = selection?.IsActive == false ? selection : null;
        }

        private void ClearOutcomeFilter()
        {
            if (!outcomeFilter.HasValue) return;
            outcomeFilter = null;
            OutcomeFilter.SelectedIndex = 0;
            completedView.Refresh();
        }

        private void OutcomeFilter_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (closed || applyingHistory || completedView == null) return;
            int status;
            outcomeFilter = int.TryParse((OutcomeFilter.SelectedItem as ComboBoxItem)?.Tag as string, out status)
                ? status : (int?)null;
            var previous = selectedHistory;
            applyingHistory = true;
            try
            {
                completedView.Refresh();
                // Filtering an unselected list must not fetch step messages.
                var selection = previous;
                if (previous?.IsActive == false && !ShowCompleted(previous))
                    selection = completedView.Cast<JobQuickViewExecutionRow>().FirstOrDefault();
                SetHistorySelection(selection);
                if (snapshot != null) UpdateHistoryStatus(snapshot);
            }
            finally { applyingHistory = false; }
            if (previous != selectedHistory) RunUiTask(LoadSelectedHistoryAsync);
        }

        private void History_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (closed || applyingHistory || !(HistoryList.SelectedItem is JobQuickViewExecutionRow row)) return;
            SetHistorySelection(row);
            RunUiTask(LoadSelectedHistoryAsync);
        }

        private void LastRun_Click(object sender, RoutedEventArgs e)
            => ShowRun(recentRows.LastOrDefault());

        private void RecentRun_Click(object sender, RoutedEventArgs e)
            => ShowRun((sender as FrameworkElement)?.DataContext as JobQuickViewExecutionRow);

        private void ShowRun(JobQuickViewExecutionRow row)
        {
            if (closed || refreshing || row == null || !executionHistory.Rows.Contains(row)) return;
            MainTabs.SelectedItem = HistoryTab;
            var previous = selectedHistory;
            applyingHistory = true;
            try
            {
                if (!row.IsActive && !ShowCompleted(row)) ClearOutcomeFilter();
                SetHistorySelection(row);
                UpdateHistoryStatus(snapshot);
            }
            finally { applyingHistory = false; }
            if (!row.IsActive) HistoryList.ScrollIntoView(row);
            if (previous != row || (loadedHistory == null && !historyDetailsLoading)) RunUiTask(LoadSelectedHistoryAsync);
        }

        private void HistoryDetailsRetry_Click(object sender, RoutedEventArgs e)
            => RunUiTask(LoadSelectedHistoryAsync);

        private async Task LoadSelectedHistoryAsync()
        {
            if (closed) return;
            CancelHistoryDetails();
            var selection = selectedHistory;
            bool sameRun = loadedHistory != null && selection?.IsActive == false && loadedHistory.InstanceId == selection.Item.InstanceId;
            int? previousAttempt = sameRun ? (HistoryEntriesGrid.SelectedItem as JobQuickViewExecutionRow)?.Item.InstanceId : null;
            bool keepOutcome = sameRun && JobOutcomeTab.IsChecked == true;
            ResetHistoryDetails(selection);
            UpdateActions();
            if (snapshot == null || selection == null || selection.IsActive) return;
            var cancellation = CancellationTokenSource.CreateLinkedTokenSource(token);
            historyDetailsCancellation = cancellation;
            long version = historyDetailsVersion;
            historyDetailsLoading = true;
            HistorySelectionNoteText.Text = "Loading steps and messages...";
            HistorySelectionNoteText.Visibility = Visibility.Visible;
            try
            {
                var run = await service.LoadHistoryDetailsAsync(snapshot.JobId, selection.Item.InstanceId, cancellation.Token);
                if (closed || cancellation.IsCancellationRequested || version != historyDetailsVersion || selectedHistory != selection) return;
                loadedHistory = run;
                HistoryTitleText.Text = JobQuickViewPresentation.RunTitle(run);
                HistorySelectionNoteText.Text = run.Note ?? string.Empty;
                HistorySelectionNoteText.Visibility = string.IsNullOrWhiteSpace(run.Note) ? Visibility.Collapsed : Visibility.Visible;
                var attempts = run.Steps.Select(step => new JobQuickViewExecutionRow(step, run.Duration)).ToArray();
                var initial = JobQuickViewPresentation.SelectAttempt(run, previousAttempt);
                var current = attempts.FirstOrDefault(row => row.Item == initial) ?? attempts.LastOrDefault();
                HistoryEntriesGrid.ItemsSource = attempts;
                HistoryEntriesGrid.Visibility = attempts.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
                HistoryEntriesGrid.SelectedItem = current;
                if (current != null) HistoryEntriesGrid.ScrollIntoView(current);
                StepOutputTab.Visibility = current == null ? Visibility.Collapsed : Visibility.Visible;
                MessageTabs.Visibility = Visibility.Visible;
                ShowOutput(keepOutcome || initial == null);
            }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { }
            catch (Exception ex)
            {
                if (!closed && !cancellation.IsCancellationRequested && version == historyDetailsVersion)
                {
                    ResetHistoryDetails(selection);
                    HistorySelectionNoteText.Text = "Could not load execution details. " + ex.Message;
                    HistorySelectionNoteText.Visibility = Visibility.Visible;
                    HistoryDetailsRetryButton.Visibility = Visibility.Visible;
                }
            }
            finally
            {
                if (ReferenceEquals(historyDetailsCancellation, cancellation))
                {
                    historyDetailsCancellation = null;
                    historyDetailsLoading = false;
                    if (!closed) UpdateActions();
                }
                cancellation.Dispose();
            }
        }

        private void CancelHistoryDetails()
        {
            historyDetailsVersion++;
            historyDetailsCancellation?.Cancel();
            historyDetailsCancellation = null;
            historyDetailsLoading = false;
        }

        private void ResetHistoryDetails(JobQuickViewExecutionRow selection)
        {
            loadedHistory = null;
            HistoryEntriesGrid.ItemsSource = null;
            HistoryEntriesGrid.Visibility = MessageTabs.Visibility = HistoryDetailsRetryButton.Visibility =
                HistoryContextText.Visibility = OpenStepButton.Visibility = HistorySelectionNoteText.Visibility = Visibility.Collapsed;
            RunSymbol.DataContext = selection;
            RunSymbol.Visibility = selection == null ? Visibility.Collapsed : Visibility.Visible;
            HistoryTitleText.Text = selection == null ? "Select an execution" : selection.OutcomeText;
            HistoryDetailText.Text = selection == null ? string.Empty
                : selection.DayLabel + "    |    " + JobQuickViewPresentation.RunTimeRange(selection.Item) + "    |    " + selection.TimeText + "    |    " +
                    EmptyValue(selection.Item.Server, serverName);
            HistoryMessageText.Text = selection == null ? "Select a run to load its steps and messages." : string.Empty;
            if (selection?.IsActive == true) UpdateActiveHistoryDetails();
        }

        private void UpdateActiveHistoryDetails()
        {
            if (selectedHistory?.IsActive != true) return;
            HistoryTitleText.Text = selectedHistory.Title;
            HistoryDetailText.Text = selectedHistory.Summary + "    |    " + EmptyValue(selectedHistory.Item.Server, serverName);
            HistoryMessageText.Text = selectedHistory.IsStale
                ? "Status could not be confirmed. Elapsed time is frozen at the last successful check. Automatic checks will retry."
                : "Steps and output will appear when SQL Server Agent records the completed execution.";
        }

        private void HistoryEntry_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (HistoryEntriesGrid.SelectedItem != null) ShowOutput(false);
        }

        private void MessageTab_Click(object sender, RoutedEventArgs e) => ShowOutput(sender == JobOutcomeTab);

        private void ShowOutput(bool jobOutcome)
        {
            if (loadedHistory == null) return;
            var selected = HistoryEntriesGrid.SelectedItem as JobQuickViewExecutionRow;
            bool showStep = !jobOutcome && selected != null;
            StepOutputTab.IsChecked = showStep;
            JobOutcomeTab.IsChecked = !showStep;
            var entry = showStep ? selected.Item : loadedHistory;
            HistoryContextText.Text = JobQuickViewPresentation.MessageDetails(entry);
            HistoryContextText.Visibility = HistoryContextText.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            HistoryContextText.SetResourceReference(TextBlock.ForegroundProperty,
                entry.RunStatus == 0 ? "AxialThemeStatusErrorBrush" : "AxialThemeMutedForegroundBrush");
            HistoryMessageText.Text = EmptyValue(entry.Message, "No output message was recorded for this entry.");
            HistoryMessageText.ScrollToHome();

            OpenStepButton.Visibility = selected == null ? Visibility.Collapsed : Visibility.Visible;
            OpenStepText.Text = "Open step " + selected?.Item.StepId;
            UpdateOpenStep();
        }

        private JobQuickViewStep SelectedDefinition()
            => JobQuickViewPresentation.FindDefinition(snapshot.Steps, (HistoryEntriesGrid.SelectedItem as JobQuickViewExecutionRow)?.Item);

        private void UpdateOpenStep()
        {
            bool available = loadedHistory != null && SelectedDefinition() != null;
            OpenStepButton.IsEnabled = available && !busy && !refreshing;
            OpenStepButton.ToolTip = available ? "Open the current job step. Its command may have changed since this execution."
                : "No current step matches both the recorded number and name. Refresh to check for changes.";
        }

        private void OpenStep_Click(object sender, RoutedEventArgs e)
        {
            if (closed || busy || refreshing || loadedHistory == null) return;
            var definition = SelectedDefinition();
            if (definition == null) return;
            var draft = drafts.FirstOrDefault(d => !d.IsRemoved && d.Latest.StepUid == definition.StepUid);
            if (draft == null) return;
            StepSearch.Clear();
            StepsList.SelectedItem = draft;
            backToRun = selectedHistory;
            BackToRunButton.Visibility = Visibility.Visible;
            BackToRunButton.ToolTip = backToRun.RunToolTip;
            MainTabs.SelectedItem = StepsTab;
            StepsList.ScrollIntoView(draft);
        }

        private void BackToRun_Click(object sender, RoutedEventArgs e)
        {
            if (backToRun == null || backToRun != selectedHistory) return;
            MainTabs.SelectedItem = HistoryTab;
            HistoryList.ScrollIntoView(backToRun);
        }

        private void CopyMessage_Click(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            string prefix = HistoryContextText.Visibility == Visibility.Visible ? HistoryContextText.Text + Environment.NewLine : string.Empty;
            CopyText(prefix + HistoryMessageText.Text, "Message");
        }

        private void CopyId_Click(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            CopyText(JobIdText.Text, "Job ID");
        }

        private void CopyText(string value, string label)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (string.IsNullOrEmpty(value)) return;
            try
            {
                Clipboard.SetText(value);
                ShowMessage(label + " copied.", false);
            }
            catch (System.Runtime.InteropServices.ExternalException ex)
            {
                ShowMessage("Clipboard unavailable. " + ex.Message, true);
            }
        }
    }
}
