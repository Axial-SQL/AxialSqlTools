using Microsoft.VisualStudio.PlatformUI;
using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

namespace AxialSqlTools.PivotGrid
{
    public partial class PivotDetailsWindow : DialogWindow, IDisposable
    {
        private readonly ToolWindowThemeController theme;
        private readonly PivotDetails details;
        private PivotDetails visible;
        private CancellationTokenSource search;
        private int pageIndex;
        private bool disposed;

        internal PivotDetailsWindow(PivotDetails details, PivotField[] fields)
        {
            InitializeComponent();
            this.details = visible = details;
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            DetailsTitle.Text = details.Description;
            GroupCount.Text = details.Count == 1 ? "1 source row" : string.Format("{0:N0} source rows", details.Count);
            SearchScope.ItemsSource = new[] { "All columns" }.Concat(fields.Select(f => f.Label)).ToArray();
            SearchScope.SelectedIndex = 0;
            SearchScope.SelectionChanged += SearchChanged;
            SearchText.TextChanged += SearchChanged;
            CreateColumns(fields);
            ShowPage(0);
        }

        private void CreateColumns(PivotField[] fields)
        {
            var textStyle = PivotGridWindowControl.CreateTextStyle(false);
            var numericStyle = PivotGridWindowControl.CreateTextStyle(true);
            foreach (var style in new[] { textStyle, numericStyle })
            {
                style.Setters.Add(new Setter(TextBlock.ToolTipProperty,
                    new Binding("Text") { RelativeSource = RelativeSource.Self }));
            }
            var cells = PivotGridWindowControl.CreateCellStyle(this, false);
            var sourceNumbers = PivotGridWindowControl.CreateCellStyle(this, true);
            for (int i = -1; i < fields.Length; i++)
            {
                bool sourceRow = i == -1;
                string key = sourceRow ? "sourceRow" : fields[i].Key;
                bool numeric = sourceRow || fields[i].IsNumeric;
                // Preserve the source digits for search and clipboard, including decimal scale.
                DetailsGrid.Columns.Add(new DataGridTextColumn
                {
                    Header = sourceRow ? "Source row" : fields[i].Label,
                    Binding = new Binding("[" + key + "]")
                    {
                        Mode = BindingMode.OneWay, Converter = PivotGridWindowControl.CellDisplay,
                        ConverterParameter = sourceRow, TargetNullValue = "(NULL)"
                    },
                    ElementStyle = numeric ? numericStyle : textStyle,
                    CellStyle = sourceRow ? sourceNumbers : cells,
                    Width = new DataGridLength(sourceRow ? 102 : numeric ? 138 : 190)
                });
            }
            DetailsGrid.FrozenColumnCount = 1;
        }

        private void ShowPage(int page)
        {
            if (disposed || page < 0 || page >= visible.PageCount) return;
            var rows = visible.GetPage(page).DefaultView;
            pageIndex = page;
            DetailsGrid.ItemsSource = rows;
            if (rows.Count != 0) DetailsGrid.ScrollIntoView(rows[0]);
            EmptyMessage.Text = rows.Count > 0 ? "" : details.Count == 0
                ? "This intersection has no source rows." : "No matches. Clear the search to see all rows in this group.";
            int first = visible.Count == 0 ? 0 : page * visible.PageSize + 1;
            int last = Math.Min(visible.Count, (page + 1) * visible.PageSize);
            DetailsPageInfo.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
            DetailsPageInfo.Text = string.Format(SearchText.Text.Length > 0 ? "Matches {0:N0}-{1:N0} of {2:N0}" : "Rows {0:N0}-{1:N0} of {2:N0}",
                first, last, visible.Count);
            PageNumber.Text = (page + 1).ToString(CultureInfo.InvariantCulture);
            PageTotal.Text = string.Format("of {0:N0}", visible.PageCount);
            Pager.IsEnabled = visible.PageCount > 1;
            PreviousPageButton.IsEnabled = page > 0;
            NextPageButton.IsEnabled = page + 1 < visible.PageCount;
        }

        private async void SearchChanged(object sender, RoutedEventArgs e)
        {
            if (disposed) return;
            string term = SearchText.Text;
            if (term.Length == 0 && sender == SearchScope) return;
            int field = SearchScope.SelectedIndex - 1;
            search?.Cancel();
            search = null;
            ClearSearchButton.IsEnabled = term.Length > 0;
            if (term.Length == 0)
            {
                visible = details;
                ShowPage(0);
                return;
            }

            // An older search must never replace the results of a newer term or field choice.
            using (var current = new CancellationTokenSource())
            {
                search = current;
                var token = current.Token;
                Pager.IsEnabled = false;
                DetailsGrid.ItemsSource = null;
                EmptyMessage.Text = "Searching all pages...";
                DetailsPageInfo.Text = "";
                try
                {
                    await Task.Delay(220, token);
                    var matches = await Task.Run(() => details.Search(term, field, token), token);
                    if (disposed || token.IsCancellationRequested) return;
                    visible = matches;
                    ShowPage(0);
                }
                catch (OperationCanceledException) when (token.IsCancellationRequested) { }
                catch (Exception ex)
                {
                    if (disposed || token.IsCancellationRequested) return;
                    EmptyMessage.Text = "Search failed. Clear the search to restore the source rows.";
                    DetailsPageInfo.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeStatusErrorBrush");
                    DetailsPageInfo.Text = ex.Message;
                }
                finally
                {
                    if (search == current) search = null;
                }
            }
        }

        private void ClearSearchClicked(object sender, RoutedEventArgs e)
        {
            SearchText.Clear();
            SearchText.Focus();
        }

        private void DetailsKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.F || Keyboard.Modifiers != ModifierKeys.Control) return;
            e.Handled = true;
            SearchText.Focus();
            SearchText.SelectAll();
        }

        private void PageNumberKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            GoToPageClicked(sender, e);
        }

        private void GoToPageClicked(object sender, RoutedEventArgs e)
        {
            if (int.TryParse(PageNumber.Text, NumberStyles.None, CultureInfo.InvariantCulture, out int page) &&
                page >= 1 && page <= visible.PageCount)
            {
                ShowPage(page - 1);
                return;
            }
            DetailsPageInfo.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeStatusErrorBrush");
            DetailsPageInfo.Text = string.Format("Enter a page from 1 to {0:N0}.", visible.PageCount);
            PageNumber.Focus();
            PageNumber.SelectAll();
        }

        private void PreviousPageClicked(object sender, RoutedEventArgs e) => ShowPage(pageIndex - 1);
        private void NextPageClicked(object sender, RoutedEventArgs e) => ShowPage(pageIndex + 1);

        protected override void OnClosed(EventArgs e)
        {
            Dispose();
            base.OnClosed(e);
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            search?.Cancel();
            SearchScope.SelectionChanged -= SearchChanged;
            SearchText.TextChanged -= SearchChanged;
            DetailsGrid.ItemsSource = null;
            DetailsGrid.Columns.Clear();
            theme.Dispose();
        }
    }
}
