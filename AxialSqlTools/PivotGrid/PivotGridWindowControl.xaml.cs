using IGridControl = Microsoft.SqlServer.Management.UI.Grid.IGridControl;
using Microsoft.VisualStudio.Shell;
using Microsoft.VisualStudio.Shell.Interop;
using Microsoft.Win32;
using System;
using System.Data;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace AxialSqlTools.PivotGrid
{
    public partial class PivotGridWindowControl : UserControl, IDisposable
    {
        private readonly ToolWindowThemeController theme;
        private PivotSnapshot snapshot;
        private PivotResult displayedResult;
        private PivotRequest appliedRequest;
        private int sortColumn = -1;
        private ListSortDirection? sortDirection;
        private string resultStatus = "";
        private PivotDetailsWindow detailsWindow;
        private DataGrid activeResultGrid;
        private bool syncingScroll;
        private CancellationTokenSource operation;
        private bool disposed;

        private sealed class CellDisplayConverter : IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
            {
                if (value == DBNull.Value) return "(NULL)";
                // Only format numeric columns; numeric-looking text remains a grouping label.
                if (!(parameter is bool numeric) || !numeric || value == null) return value;
                // Group the original digits without rounding high-precision SQL numeric labels.
                string text = System.Convert.ToString(value, CultureInfo.InvariantCulture);
                int integerEnd = text.IndexOf('.');
                if (integerEnd < 0) integerEnd = text.Length;
                int digitsStart = text.StartsWith("-", StringComparison.Ordinal) ||
                    text.StartsWith("+", StringComparison.Ordinal) ? 1 : 0;
                if (integerEnd <= digitsStart || text.IndexOfAny(new[] { 'e', 'E' }) >= 0 ||
                    !text.Substring(digitsStart, integerEnd - digitsStart).All(c => c >= '0' && c <= '9')) return value;
                var formatted = new StringBuilder(text);
                for (int i = integerEnd - 3; i > digitsStart; i -= 3) formatted.Insert(i, ',');
                return formatted.ToString();
            }
            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
        }

        internal static readonly IValueConverter CellDisplay = new CellDisplayConverter();

        private sealed class ColumnWidthConverter : IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
                value is double width && !double.IsNaN(width) && !double.IsInfinity(width)
                    ? new DataGridLength(Math.Max(0, width)) : DataGridLength.Auto;
            public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) =>
                Binding.DoNothing;
        }

        private static readonly IValueConverter ColumnWidth = new ColumnWidthConverter();

        public PivotGridWindowControl()
        {
            InitializeComponent();
            // The two context menus open in their own visual trees. Share the live
            // dictionary so highlighted and disabled items track the grid's theme.
            ResultGrid.ContextMenu.Resources.MergedDictionaries.Add(Resources);
            TotalGrid.ContextMenu.Resources.MergedDictionaries.Add(Resources);
            theme = new ToolWindowThemeController(this, ApplyTheme);
            Builder.ConfigurationChanged += BuilderChanged;
            foreach (PivotCalculation mode in Enum.GetValues(typeof(PivotCalculation)))
            {
                var item = new ComboBoxItem { Content = PivotView.Name(mode) };
                ToolTipService.SetShowOnDisabled(item, true);
                Calculation.Items.Add(item);
            }
            Calculation.SelectedIndex = 0;
        }

        private void ApplyTheme()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            // Update realized and recycled cells without rebuilding the columns or
            // losing the selection, scroll position or preferred emphasis mode.
            bool highContrast = SystemParameters.HighContrast;
            Resources["PivotEmphasisVisibility"] = highContrast ? Visibility.Collapsed : Visibility.Visible;
            Highlights.IsEnabled = !highContrast;
        }

        internal Task LoadGridAsync(IGridControl grid)
        {
            return RunAsync(async token =>
            {
                snapshot = await PivotGridSnapshot.CaptureAsync(grid, token,
                    (done, total) => Status.Text = string.Format("Copying grid: {0:N0} / {1:N0} rows...", done, total));
                if (disposed) return;
                SourceInfo.Text = string.Format("{0:N0} rows   /   {1:N0} fields   /   {2:t}   /   {3}",
                    snapshot.Rows.Length, snapshot.Fields.Length, DateTime.Now, snapshot.HasTypedValues ? "Typed snapshot" : "Display text");
                SourceInfo.ToolTip = SourceInfo.Text + Environment.NewLine +
                    (snapshot.HasTypedValues ? "SQL nulls are distinct. Text and binary display limits still apply."
                        : "This grid exposes display text only. Text truncation and NULL ambiguity apply.") +
                    " No SQL is re-executed.";
                Builder.Initialize(snapshot);
                var remembered = PivotLayoutStore.GetLast(snapshot);
                if (remembered != null) SetDraft(remembered);
                RefreshLayoutNames();
                await BuildAsync(token);
            });
        }

        private void ApplyClicked(object sender, RoutedEventArgs e) =>
            AxialSqlToolsPackage.PackageInstance.JoinableTaskFactory.RunAsync(() => RunAsync(BuildAsync))
                .FileAndForget("AxialSqlTools/PivotGrid/Apply");

        private double panelWidth = 329;
        private void ControlSizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (FieldsColumn != null) FieldsColumn.MaxWidth = Math.Max(295, ActualWidth - 315);
            if (e.HeightChanged) ScheduleBands();
        }

        private void FieldsClicked(object sender, RoutedEventArgs e) => ShowFields(!SidePanel.IsVisible);

        private void ShowFields(bool show)
        {
            if (!show && FieldsColumn.ActualWidth >= 295) panelWidth = FieldsColumn.ActualWidth;
            SidePanel.Visibility = Splitter.Visibility = show ? Visibility.Visible : Visibility.Collapsed;
            SplitterColumn.Width = new GridLength(show ? 5 : 0);
            FieldsColumn.MinWidth = show ? 295 : 0;
            FieldsColumn.Width = new GridLength(show ? panelWidth : 0);
            FieldsLabel.Text = show ? "Hide fields" : "Show fields";
        }

        private PivotRequest Draft()
        {
            var draft = Builder.GetRequest();
            draft.IncludeSubtotals = Subtotals.IsChecked == true;
            return draft;
        }

        private void SetDraft(PivotRequest request)
        {
            Subtotals.IsChecked = request.IncludeSubtotals;
            Builder.SetRequest(request);
        }

        private void SubtotalsChanged(object sender, RoutedEventArgs e) => BuilderChanged(sender, e);
        private void RevertClicked(object sender, RoutedEventArgs e)
        {
            if (appliedRequest != null) SetDraft(appliedRequest);
        }

        private void ControlKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter && Keyboard.Modifiers == ModifierKeys.Control && ApplyButton.IsEnabled)
            {
                e.Handled = true;
                ApplyClicked(sender, e);
            }
        }

        private async Task BuildAsync(CancellationToken token)
        {
            if (snapshot == null) return;
            var request = Draft();
            PivotEngine.Validate(snapshot, request);
            Builder.IsEnabled = false;
            var source = snapshot;
            Status.Text = "Calculating pivot...";
            var elapsed = Stopwatch.StartNew();
            var previous = view;
            var mode = previous?.Calculation ?? PivotCalculation.Values;
            var sheet = await Task.Run(() =>
            {
                var result = PivotEngine.Build(source, request, token);
                int sort = -1;
                if (previous != null && sortColumn >= 0 && previous.Tree == (request.IncludeSubtotals && request.Rows.Length > 1))
                {
                    string old = previous.Result.Table.Columns[sortColumn].Caption;
                    sort = result.Table.Columns.Cast<DataColumn>().Where(c => c.Caption == old)
                        .Select(c => c.Ordinal).DefaultIfEmpty(-1).First();
                }
                // A new layout can remove the column axis or introduce a non-additive measure.
                // Always show the valid underlying result even if the old comparison no longer fits.
                if (!PivotView.Supports(result, request, mode)) mode = PivotCalculation.Values;
                return new PivotView(result, source, request, mode, sort, sort < 0 ? null : sortDirection, token);
            }, token);
            token.ThrowIfCancellationRequested();
            if (disposed) return;
            DisplayResult(sheet, sheet.InitialSort, sheet.InitialSort < 0 ? null : sortDirection, true);
            resultStatus = string.Format("{0:N0} of {1:N0} rows   /   {2:N0} groups   /   {3:N2} s",
                displayedResult.MatchedRows, source.Rows.Length, sheet.TotalIndex, elapsed.Elapsed.TotalSeconds);
            if (previous != null && previous.Calculation != mode) resultStatus += "   /   Comparison reset for the new layout.";
            Status.Text = resultStatus;
            var warning = await Task.Run(() => PivotLayoutStore.SaveLast(source, request) ? null : PivotLayoutStore.LastError);
            if (!disposed && warning != null) Status.Text += " Layout could not be remembered. " + warning;
        }

        private string FieldName(int index)
        {
            var field = snapshot.Fields[index];
            return string.IsNullOrEmpty(field.Name) || snapshot.Fields.Count(f =>
                string.Equals(f.Name, field.Name, StringComparison.OrdinalIgnoreCase)) > 1 ? field.Label : field.Name;
        }

        private string DescribeRequest(PivotRequest request)
        {
            string Axis(int[] fields) => string.Join(" / ", fields.Select(FieldName));
            string rows = request.Rows.Length == 0 ? "All rows" : Axis(request.Rows);
            string columns = request.Columns.Length == 0 ? "" : "   by   " + Axis(request.Columns);
            string filters = request.Filters.Length == 0 ? "" : "   |   " + string.Join("  +  ",
                request.Filters.Select(f => PivotEngine.DescribeFilter(snapshot, f)));
            return rows + columns + filters;
        }

        private void BuilderChanged(object sender, EventArgs e)
        {
            if (disposed || snapshot == null) return;
            if (operation == null)
            {
                Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
                Status.Text = resultStatus;
            }
            UpdatePendingState();
        }

        private void UpdatePendingState()
        {
            if (disposed || snapshot == null) return;
            string validation = null;
            PivotRequest draft = null;
            try
            {
                draft = Draft();
                PivotEngine.Validate(snapshot, draft);
            }
            catch (Exception ex) { validation = ex.Message; }
            bool pending = !PivotPresentation.RequestsEqual(appliedRequest, draft);
            RevertButton.Visibility = pending && displayedResult != null && operation == null ? Visibility.Visible : Visibility.Collapsed;
            ApplyButton.IsEnabled = operation == null && validation == null && (pending || displayedResult == null);
            PendingState.SetResourceReference(TextBlock.ForegroundProperty,
                validation == null ? (pending ? "AxialThemeLinkBrush" : "AxialThemeForegroundBrush") : "AxialThemeStatusErrorBrush");
            PendingState.Text = validation != null
                ? validation
                : operation != null ? "Working..."
                : pending ? (displayedResult == null ? "Ready to apply." : "Unapplied changes")
                : "Applied";
        }

        private void RefreshLayoutNames()
        {
            string name = LayoutNames.Text;
            LayoutNames.ItemsSource = PivotLayoutStore.GetLayouts(snapshot).Select(l => l.Name).ToArray();
            LayoutNames.Text = name;
        }

        private void ShowLayoutError(string fallback)
        {
            Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeStatusErrorBrush");
            Status.Text = string.IsNullOrEmpty(PivotLayoutStore.LastError) ? fallback : PivotLayoutStore.LastError;
        }

        private void LoadLayoutClicked(object sender, RoutedEventArgs e)
        {
            var layouts = PivotLayoutStore.GetLayouts(snapshot);
            var layout = layouts.FirstOrDefault(l => string.Equals(l.Name, LayoutNames.Text.Trim(), StringComparison.OrdinalIgnoreCase));
            if (layout == null) { ShowLayoutError("Choose a saved layout for these result columns."); return; }
            SetDraft(layout.Request.Copy());
            ShowFields(true);
        }

        private static bool ConfirmLayoutChange(string question, OLEMSGDEFBUTTON defaultButton)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            return VsShellUtilities.ShowMessageBox(ServiceProvider.GlobalProvider, question, "Pivot Grid",
                OLEMSGICON.OLEMSGICON_QUERY, OLEMSGBUTTON.OLEMSGBUTTON_YESNO, defaultButton)
                == (int)System.Windows.Forms.DialogResult.Yes;
        }

        private void SaveLayoutClicked(object sender, RoutedEventArgs e)
        {
            try
            {
                var request = Draft();
                PivotEngine.Validate(snapshot, request);
                string name = LayoutNames.Text.Trim();
                var layouts = PivotLayoutStore.GetLayouts(snapshot);
                if (name.Length == 0) { Status.Text = "Enter a name for the layout."; LayoutNames.Focus(); return; }
                bool replace = layouts.Any(l => string.Equals(l.Name, name, StringComparison.OrdinalIgnoreCase));
                if (replace || request.Filters.Length > 0)
                {
                    string question = (replace ? "Replace saved layout '" : "Save layout '") + name + "'?";
                    if (request.Filters.Length > 0)
                        question += Environment.NewLine + "This will store the filter values in your local settings.";
                    if (!ConfirmLayoutChange(question, OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_SECOND)) return;
                }
                if (!PivotLayoutStore.SaveNamed(snapshot, name, request)) { ShowLayoutError("Could not save the layout."); return; }
                RefreshLayoutNames();
                LayoutNames.Text = name;
                Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
                Status.Text = ApplyButton.IsEnabled ? "Layout saved. Apply to update the grid." : "Layout saved.";
            }
            catch (Exception ex)
            {
                Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeStatusErrorBrush");
                Status.Text = ex.Message;
            }
        }

        private void DeleteLayoutClicked(object sender, RoutedEventArgs e)
        {
            string name = LayoutNames.Text.Trim();
            if (!PivotLayoutStore.GetLayouts(snapshot).Any(l => string.Equals(l.Name, name, StringComparison.OrdinalIgnoreCase)))
            { ShowLayoutError("Choose a saved layout to delete."); return; }
            if (!ConfirmLayoutChange("Delete saved layout '" + name + "'?", OLEMSGDEFBUTTON.OLEMSGDEFBUTTON_FIRST)) return;
            if (!PivotLayoutStore.DeleteNamed(snapshot, name)) { ShowLayoutError("Could not delete the layout."); return; }
            LayoutNames.Text = "";
            RefreshLayoutNames();
            Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
            Status.Text = "Saved layout deleted.";
        }

        private void SwapAxesClicked(object sender, RoutedEventArgs e)
        {
            var request = Draft();
            var rows = request.Rows;
            request.Rows = request.Columns;
            request.Columns = rows;
            Builder.SetRequest(request);
        }

        private void ResetClicked(object sender, RoutedEventArgs e)
        {
            SetDraft(new PivotRequest { IncludeSubtotals = true });
            LayoutNames.Text = "";
            ShowFields(true);
        }

        private static ScrollViewer GetScrollViewer(DataGrid grid)
        {
            grid.ApplyTemplate();
            return grid.Template?.FindName("DG_ScrollViewer", grid) as ScrollViewer;
        }

        private void ResultScrollChanged(object sender, ScrollChangedEventArgs e)
        {
            if (syncingScroll || disposed || ResultGrid == null || TotalGrid == null) return;
            var sourceGrid = sender as DataGrid;
            if (sourceGrid == null ||
                (e.HorizontalChange == 0 && e.ExtentWidthChange == 0 && e.ViewportWidthChange == 0)) return;
            var source = GetScrollViewer(sourceGrid);
            // Ignore scroll events from child controls.
            if (source == null || e.OriginalSource != source) return;
            if (e.ExtentWidthChange != 0 || e.ViewportWidthChange != 0) ScheduleBands();
            bandOffset.X = -source.HorizontalOffset;
            if (Totals.Visibility != Visibility.Visible) return;
            var target = GetScrollViewer(sourceGrid == ResultGrid ? TotalGrid : ResultGrid);
            if (target == null || Math.Abs(target.HorizontalOffset - source.HorizontalOffset) < 0.5) return;
            syncingScroll = true;
            try { target.ScrollToHorizontalOffset(source.HorizontalOffset); }
            finally { syncingScroll = false; }
        }

        private void StartAction(string name, Func<CancellationToken, Task> action)
        {
            AxialSqlToolsPackage.PackageInstance.JoinableTaskFactory.RunAsync(() => RunAsync(action))
                .FileAndForget("AxialSqlTools/PivotGrid/" + name);
        }

        private void ResultSorting(object sender, DataGridSortingEventArgs e)
        {
            e.Handled = true;
            if (view == null || operation != null) return;
            int column = ((Header)e.Column.Header).Index;
            ListSortDirection? direction = ListSortDirection.Ascending;
            if (sortColumn == column && sortDirection.HasValue)
                direction = sortDirection == ListSortDirection.Ascending ? (ListSortDirection?)ListSortDirection.Descending : null;
            var sheet = view;
            StartAction("Sort", async token =>
            {
                Status.Text = "Sorting groups...";
                var sorted = await Task.Run(() => sheet.Sort(column, direction, token), token);
                token.ThrowIfCancellationRequested();
                sortColumn = direction.HasValue ? column : -1;
                sortDirection = direction;
                order = sorted;
                ShowRows();
                Status.Text = resultStatus;
            });
        }

        private void CalculationChanged(object sender, SelectionChangedEventArgs e)
        {
            if (view == null || changingView || operation != null || Calculation.SelectedIndex < 0) return;
            var calculation = (PivotCalculation)Calculation.SelectedIndex;
            var current = view;
            if (calculation == current.Calculation) return;
            StartAction("Calculate", async token =>
            {
                Status.Text = "Updating values...";
                try
                {
                    var next = await Task.Run(() => new PivotView(current.Result, current.Source,
                        current.Request, calculation, sortColumn, sortDirection, token), token);
                    token.ThrowIfCancellationRequested();
                    DisplayResult(next, sortColumn, sortDirection, false);
                    Status.Text = resultStatus + (calculation == PivotCalculation.Values ? "" :
                        "   /   Drill-down shows the original cell's source rows.");
                }
                finally
                {
                    if (!disposed) Calculation.SelectedIndex = (int)view.Calculation;
                }
            });
        }

        private void AppearanceChanged(object sender, SelectionChangedEventArgs e)
        {
            if (view != null && operation == null && !disposed) BuildColumns(false);
        }

        private void ExportClicked(object sender, RoutedEventArgs e)
        {
            if (view == null || operation != null) return;
            var dialog = new SaveFileDialog
            {
                FileName = "Pivot", Title = "Export visible pivot rows", OverwritePrompt = true,
                AddExtension = true, Filter = "Excel workbook (*.xlsx)|*.xlsx|CSV (*.csv)|*.csv"
            };
            if (dialog.ShowDialog() != true || disposed) return;
            string file = dialog.FileName;
            var sheet = view;
            var indexes = visible;
            // Export the full grouping path even when the UI uses one compact tree column.
            var columns = Enumerable.Range(0, sheet.FirstMeasure).Concat(ResultGrid.Columns.OrderBy(c => c.DisplayIndex)
                .Select(c => ((Header)c.Header).Index).Where(i => i >= sheet.FirstMeasure)).ToArray();
            var captions = columns.Select(i => sheet.Captions[i]).ToArray();
            StartAction("Export", async token =>
            {
                Status.Text = "Writing " + file;
                await Task.Run(() => PivotExport.Save(file, captions, sheet.FirstMeasure,
                    sheet.ExportRows(indexes, columns, token), token, sheet.Percent), token);
                if (!disposed) Status.Text = "Saved " + file;
            });
        }

        internal static Style CreateTextStyle(bool numeric)
        {
            var style = new Style(typeof(TextBlock), DataGridTextColumn.DefaultElementStyle);
            style.Setters.Add(new Setter(TextBlock.ForegroundProperty, new Binding("Foreground")
                { RelativeSource = new RelativeSource(RelativeSourceMode.FindAncestor, typeof(DataGridCell), 1) }));
            style.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(8, 0, 7, 0)));
            style.Setters.Add(new Setter(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center));
            style.Setters.Add(new Setter(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis));
            if (numeric)
            {
                style.Setters.Add(new Setter(TextBlock.TextAlignmentProperty, TextAlignment.Right));
                style.Setters.Add(new Setter(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Stretch));
            }
            return style;
        }

        internal static Style CreateCellStyle(FrameworkElement owner, bool grouping)
        {
            var style = new Style(typeof(DataGridCell), (Style)owner.FindResource(typeof(DataGridCell)));
            style.Setters.Add(new Setter(Control.BackgroundProperty, new DynamicResourceExtension(grouping ? "AxialThemeGridHeaderBackgroundBrush" : "AxialThemeBackgroundBrush")));
            style.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension(grouping ? "AxialThemeGridHeaderForegroundBrush" : "AxialThemeForegroundBrush")));
            style.Setters.Add(new Setter(Control.BorderBrushProperty, new DynamicResourceExtension("AxialThemeBorderBrush")));
            // Keep selected cells distinguishable on data, grouping and total backgrounds.
            var selected = new Trigger { Property = DataGridCell.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BackgroundProperty, new DynamicResourceExtension("AxialThemeGridSelectionBrush")));
            selected.Setters.Add(new Setter(Control.ForegroundProperty, new DynamicResourceExtension("AxialThemeGridSelectionTextBrush")));
            style.Triggers.Add(selected);
            return style;
        }

        private bool TryGetCell(out int row, out int column)
        {
            row = column = -1;
            if (disposed || operation != null || view == null) return false;
            var cell = (activeResultGrid ?? ResultGrid).CurrentCell;
            if (!(cell.Item is ViewRow item) || item.View != view || !(cell.Column?.Header is Header header)) return false;
            row = item.Index;
            column = header.Index;
            return true;
        }

        private bool TryGetDrillCell(out int row, out int column) =>
            TryGetCell(out row, out column) && displayedResult.CanDrillDown(row, column);

        private int FilterField(int row, int column)
        {
            if (column >= view.FirstMeasure || row == view.TotalIndex) return -1;
            return appliedRequest.Rows[view.Tree ? displayedResult.RowDepth(row) - 1 : column];
        }

        private void FilterClicked(object sender, RoutedEventArgs e)
        {
            if (!TryGetCell(out int row, out int column)) return;
            int field = FilterField(row, column);
            if (field < 0) return;
            ShowFields(true);
            Builder.EditFilterFor(snapshot.Fields[field]);
        }

        private void KeepClicked(object sender, RoutedEventArgs e)
        {
            if (!TryGetCell(out int row, out int column)) return;
            var draft = Draft();
            if (!PivotPresentation.RequestsEqual(draft, appliedRequest)) return;
            var filters = view.SelectionFilters(row, column);
            if (filters.Length == 0) return;
            draft.Filters = draft.Filters.Concat(filters).ToArray();
            SetDraft(draft);
            ShowFields(true);
            Status.Text = "Group added to filters. Choose Apply to keep it or Revert to undo.";
        }

        private static T FindAncestor<T>(DependencyObject source) where T : DependencyObject
        {
            while (source != null)
            {
                if (source is T found) return found;
                source = source is Visual ? VisualTreeHelper.GetParent(source) : (source as FrameworkContentElement)?.Parent;
            }
            return null;
        }

        private bool SelectClickedCell(object originalSource)
        {
            var cell = FindAncestor<DataGridCell>(originalSource as DependencyObject);
            var grid = FindAncestor<DataGrid>(cell);
            if (cell == null || (grid != ResultGrid && grid != TotalGrid)) return false;
            activeResultGrid = grid;
            grid.CurrentCell = new DataGridCellInfo(cell.DataContext, cell.Column);
            return true;
        }

        private void ResultDoubleClicked(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left || FindAncestor<Button>(e.OriginalSource as DependencyObject) != null ||
                !SelectClickedCell(e.OriginalSource)) return;
            if (TryGetCell(out int row, out int col) && col < view.FirstMeasure && displayedResult.IsSubtotal(row))
            {
                SetExpanded(row, collapsed.Contains(row));
                e.Handled = true;
            }
            else if (StartDrillDown()) e.Handled = true;
        }

        private void ResultRightClicked(object sender, MouseButtonEventArgs e)
        {
            // Do not let a click on a header/empty space reuse a previously selected value.
            activeResultGrid = (DataGrid)sender;
            if (!SelectClickedCell(e.OriginalSource)) activeResultGrid.CurrentCell = new DataGridCellInfo();
        }

        private void ResultKeyDown(object sender, KeyEventArgs e)
        {
            activeResultGrid = (DataGrid)sender;
            if (Keyboard.Modifiers != ModifierKeys.None) return;
            if (TryGetCell(out int row, out int col) && col < view.FirstMeasure && displayedResult.IsSubtotal(row) &&
                (e.Key == Key.Enter || (e.Key == Key.Left && !collapsed.Contains(row)) ||
                    (e.Key == Key.Right && collapsed.Contains(row))))
            {
                SetExpanded(row, collapsed.Contains(row));
                e.Handled = true;
            }
            else if (e.Key == Key.Enter && StartDrillDown()) e.Handled = true;
        }

        // Returning to the same cell after visiting the other grid does not
        // necessarily raise CurrentCellChanged. Track focus and clicks as well.
        private void ResultCurrentCellChanged(object sender, EventArgs e)
        {
            activeResultGrid = (DataGrid)sender;
            if (DrillButton != null) DrillButton.IsEnabled = TryGetDrillCell(out _, out _);
        }

        private void ResultContextMenuOpening(object sender, ContextMenuEventArgs e)
        {
            activeResultGrid = (DataGrid)sender;
            DrillMenuItem.IsEnabled = TotalDrillMenuItem.IsEnabled = TryGetDrillCell(out _, out _);
            bool selected = TryGetCell(out int row, out int column);
            KeepMenuItem.IsEnabled = TotalKeepMenuItem.IsEnabled = selected &&
                PivotPresentation.RequestsEqual(Draft(), appliedRequest) && view.SelectionFilters(row, column).Length > 0;
            FilterMenuItem.IsEnabled = selected && FilterField(row, column) >= 0;
        }

        private void DrillClicked(object sender, RoutedEventArgs e) => StartDrillDown();

        private bool StartDrillDown()
        {
            if (!TryGetDrillCell(out int row, out int column)) return false;
            var result = displayedResult;
            AxialSqlToolsPackage.PackageInstance.JoinableTaskFactory.RunAsync(() => RunAsync(async token =>
            {
                Status.Text = "Finding underlying rows...";
                var found = await Task.Run(() => result.GetUnderlyingRows(row, column, token), token);
                token.ThrowIfCancellationRequested();
                if (disposed) return;
                using (var dialog = new PivotDetailsWindow(found, snapshot.Fields))
                {
                    detailsWindow = dialog;
                    try
                    {
                        // The shell API sets the SSMS owner and enters proper modal state.
                        dialog.ShowModal();
                    }
                    finally { detailsWindow = null; }
                }
                if (!disposed) Status.Text = resultStatus;
            })).FileAndForget("AxialSqlTools/PivotGrid/DrillDown");
            return true;
        }

        private async Task RunAsync(Func<CancellationToken, Task> action)
        {
            if (disposed || operation != null) return;
            var current = new CancellationTokenSource();
            operation = current;
            SetBusy(true);
            Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
            try { await action(current.Token); }
            catch (OperationCanceledException) { if (!disposed) Status.Text = displayedResult == null ? "Cancelled." : "Cancelled. The last applied result is still shown."; }
            catch (Exception ex)
            {
                if (!disposed)
                {
                    Status.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeStatusErrorBrush");
                    Status.Text = (ex is OverflowException ? "The total exceeds the decimal range. Cast or scale the values in SQL first." : ex.Message)
                        + (displayedResult == null ? "" : " The last applied result is still shown.");
                }
            }
            finally
            {
                operation = null;
                current.Dispose();
                if (!disposed)
                {
                    SetBusy(false);
                    if (snapshot == null) SourceInfo.Text = "No snapshot was captured. Open Pivot Grid again from a completed result grid.";
                }
            }
        }

        private void SetBusy(bool busy)
        {
            Builder.IsEnabled = BuilderActions.IsEnabled = Subtotals.IsEnabled = LayoutToolbar.IsEnabled = !busy && snapshot != null;
            TreeActions.IsEnabled = ViewTools.IsEnabled = ExportButton.IsEnabled = !busy && view != null;
            Progress.Visibility = CancelButton.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            Progress.IsIndeterminate = busy;
            ApplyButton.Visibility = busy ? Visibility.Collapsed : Visibility.Visible;
            DrillButton.IsEnabled = !busy && TryGetDrillCell(out _, out _);
            DrillMenuItem.IsEnabled = TotalDrillMenuItem.IsEnabled = DrillButton.IsEnabled;
            UpdatePendingState();
        }

        private void CancelClicked(object sender, RoutedEventArgs e) => operation?.Cancel();

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            operation?.Cancel();
            detailsWindow?.Close();
            snapshot = null;
            displayedResult = null;
            view = null;
            order = visible = null;
            BandCanvas.Children.Clear();
            collapsed.Clear();
            ResultGrid.ItemsSource = TotalGrid.ItemsSource = null;
            ResultGrid.Columns.Clear();
            TotalGrid.Columns.Clear();
            activeResultGrid = null;
            appliedRequest = null;
            Builder.ConfigurationChanged -= BuilderChanged;
            Builder.Dispose();
            LayoutNames.ItemsSource = null;
            theme.Dispose();
        }
    }
}
