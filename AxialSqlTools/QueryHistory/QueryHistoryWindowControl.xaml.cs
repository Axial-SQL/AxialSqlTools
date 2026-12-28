using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace AxialSqlTools
{
    public partial class QueryHistoryWindowControl : UserControl
    {
        private readonly ToolWindowThemeController theme;
        private readonly List<QueryHistoryRecord> boundaries = new List<QueryHistoryRecord>();
        private QueryHistoryViewModel filters;
        private QueryHistoryViewModel.Page current;
        private CancellationTokenSource loading;
        private bool unapplied;

        public QueryHistoryWindowControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () =>
            {
                ToolWindowThemeResources.ApplySharedTheme(this);
                SqlEditorSupport.ApplyTheme(QueryTextPreview, this, true);
            });
            Query.TextChanged += InputsChanged;
            MinMs.TextChanged += InputsChanged;
            Failed.Checked += InputsChanged;
            Failed.Unchecked += InputsChanged;
            Server.TextChanged += InputsChanged;
            Database.TextChanged += InputsChanged;
            From.SelectedDateChanged += InputsChanged;
            To.SelectedDateChanged += InputsChanged;
            Loaded += (s, e) => { if (current == null && loading == null) Refresh(s, e); };
            Unloaded += (s, e) => loading?.Cancel();
        }

        private void RangeChanged(object sender, SelectionChangedEventArgs e)
        {
            if (Dates == null) return;
            Dates.Visibility = Range.SelectedIndex == 4 ? Visibility.Visible : Visibility.Collapsed;
            InputsChanged(sender, e);
        }

        private void InputsChanged(object sender, RoutedEventArgs e)
        {
            if (current == null || loading != null) return;
            unapplied = true;
            Previous.IsEnabled = Next.IsEnabled = false;
            Status.Text = "Filters changed. Press Enter or Refresh to apply.";
        }

        private void Help(object sender, System.Windows.Navigation.RequestNavigateEventArgs e) =>
            ToolWindowNavigation.HandleRequestNavigate(e);

        private void Clear(object sender, RoutedEventArgs e)
        {
            Query.Clear();
            MinMs.Clear();
            Failed.IsChecked = false;
            Server.Clear();
            Database.Clear();
            Range.SelectedIndex = 0;
            From.SelectedDate = To.SelectedDate = null;
            Refresh(sender, e);
        }

        private void FilterKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            Refresh(sender, e);
        }

        private async void Refresh(object sender, RoutedEventArgs e)
        {
            var request = new QueryHistoryViewModel { Query = Query.Text.Trim(), Server = Server.Text.Trim(), Database = Database.Text.Trim() };
            request.FailuresOnly = Failed.IsChecked == true;
            if (!string.IsNullOrWhiteSpace(MinMs.Text) &&
                (!int.TryParse(MinMs.Text, out request.MinimumMilliseconds) || request.MinimumMilliseconds < 0))
            {
                Status.Text = "Enter a nonnegative whole number of milliseconds.";
                return;
            }
            if (Range.SelectedIndex == 4)
            {
                request.From = From.SelectedDate;
                if (To.SelectedDate < DateTime.MaxValue.Date) request.Until = To.SelectedDate?.AddDays(1);
                if (request.From >= request.Until)
                {
                    Status.Text = "Choose an end date on or after the start date.";
                    return;
                }
            }
            else if (Range.SelectedIndex > 0)
            {
                request.From = DateTime.Today.AddDays(Range.SelectedIndex == 1 ? 0 : Range.SelectedIndex == 2 ? -6 : -29);
                request.Until = DateTime.Today.AddDays(1);
            }
            await LoadPage(request, 0, null);
        }

        private async void PageBack(object sender, RoutedEventArgs e)
        {
            int index = boundaries.Count - 2;
            if (index >= 0) await LoadPage(filters, index, boundaries[index]);
        }

        private async void PageForward(object sender, RoutedEventArgs e)
        {
            if (current?.More != true) return;
            var last = current.Rows.Last();
            // The navigation stack needs only the key. Never retain the SQL from earlier pages.
            var key = new QueryHistoryRecord { Date = last.Date, Id = last.Id, File = last.File };
            await LoadPage(filters, boundaries.Count, key);
        }

        private void Cancel(object sender, RoutedEventArgs e) => loading?.Cancel();

        private async Task LoadPage(QueryHistoryViewModel request, int index, QueryHistoryRecord after)
        {
            if (loading != null) return;
            loading = new CancellationTokenSource();
            var token = loading.Token;
            Status.Text = "Loading query history...";
            Filters.IsEnabled = Previous.IsEnabled = Next.IsEnabled = false;
            Stop.Visibility = Visibility.Visible;
            try
            {
                var page = await Task.Run(() => request.LoadAsync(after, token), token);
                token.ThrowIfCancellationRequested();
                if (index > 0 && page.Rows.Count == 0)
                {
                    current.More = false;
                    Status.Text = "No more records. Refresh to reload history.";
                    return;
                }
                unapplied = false;
                filters = request;
                current = page;
                boundaries.RemoveRange(index, boundaries.Count - index);
                boundaries.Add(after);
                History.ItemsSource = page.Rows;
                if (page.Rows.Count > 0)
                {
                    History.SelectedIndex = 0;
                    History.ScrollIntoView(page.Rows[0]);
                }
                Status.Text = page.Status;
                PageNumber.Text = $"Page {index + 1}";
            }
            catch (Exception ex)
            {
                Status.Text = (token.IsCancellationRequested ? "Canceled." : "Load failed. " + ex.Message)
                    + (current == null ? "" : " Previous results retained.");
            }
            finally
            {
                loading.Dispose();
                loading = null;
                Stop.Visibility = Visibility.Collapsed;
                Filters.IsEnabled = true;
                Previous.IsEnabled = !unapplied && boundaries.Count > 1;
                Next.IsEnabled = !unapplied && current?.More == true;
            }
        }

        private void SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var row = History.SelectedItem as QueryHistoryRecord;
            Copy.IsEnabled = Open.IsEnabled = !string.IsNullOrEmpty(row?.QueryText);
            Details.Text = row == null ? "" : $"{row.DataSource} / {row.DatabaseName}  ·  {row.LoginName} @ {row.WorkstationId}  ·  Finished {row.FinishTime:G}"
                + (row.File == null ? $"  ·  ID {row.Id}" : "");
        }

        private void SelectRow(object sender, MouseButtonEventArgs e)
        {
            if (e.OriginalSource is DependencyObject source)
                History.SelectedItem = (ItemsControl.ContainerFromElement(History, source) as DataGridRow)?.Item;
        }

        private void HistoryMenuOpened(object sender, RoutedEventArgs e)
        {
            OpenItem.IsEnabled = CopyItem.IsEnabled = Open.IsEnabled;
        }

        private void HistoryKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter || !Open.IsEnabled) return;
            e.Handled = true;
            OpenQuery(sender, e);
        }

        private void OpenRow(object sender, MouseButtonEventArgs e)
        {
            if (Open.IsEnabled && e.OriginalSource is DependencyObject source &&
                ItemsControl.ContainerFromElement(History, source) is DataGridRow) OpenQuery(sender, e);
        }

        private void CopyQuery(object sender, RoutedEventArgs e)
        {
            try { Clipboard.SetText(((QueryHistoryRecord)History.SelectedItem).QueryText); }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private void OpenQuery(object sender, RoutedEventArgs e)
        {
            try { NewQueryEditor.Open(((QueryHistoryRecord)History.SelectedItem).QueryText); }
            catch (Exception ex) { Status.Text = ex.Message; }
        }
    }
}
