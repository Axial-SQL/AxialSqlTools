using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Threading;

namespace AxialSqlTools.PivotGrid
{
    public partial class PivotGridWindowControl
    {
        private PivotView view;
        private int[] order;
        private int[] visible;
        private readonly HashSet<int> collapsed = new HashSet<int>();
        private bool changingView;
        private bool updatingHeaders;

        private sealed class Header
        {
            public int Index { get; set; }
            public string Title { get; set; }
            public string Full { get; set; }
            public object[] Group { get; set; }
            public override string ToString() => Full;
        }

        private sealed class ViewRow
        {
            public int Index { get; }
            public PivotView View { get; }
            public bool CanToggle => View.Result.IsSubtotal(Index);
            public bool Summary => CanToggle || Index == View.TotalIndex;
            public string Glyph { get; }
            public string ToggleLabel => (Glyph == "+" ? "Expand " : "Collapse ") + Label;
            // Reserve the toggle width on leaves so children line up one step beyond their parent.
            public Thickness Indent => new Thickness((Summary ? 7 : 31) + 16 * Math.Max(0, View.Result.RowDepth(Index) - 1), 0, 4, 0);
            public string Label => TextLabel(View.Value(Index, Math.Max(0, View.Result.RowDepth(Index) - 1)));
            public string PathLabel => Index == View.TotalIndex ? "Grand total" :
                string.Join(" / ", View.Result.GetRowKey(Index).Select(TextLabel));

            public ViewRow(PivotView view, int index, bool collapsed)
            {
                Index = index;
                View = view;
                Glyph = collapsed ? "+" : "−";
            }
        }

        private static string TextLabel(object value) => value == null || value == DBNull.Value
            ? "(NULL)" : string.IsNullOrEmpty(value.ToString()) ? "(empty)" : value.ToString();

        // Only realized cells get presentation objects. The column's immutable engine
        // ordinal survives reordering and the same binding is reused for the pinned row.
        private sealed class MeasureColumn : DataGridBoundColumn
        {
            internal DataTemplate Template { get; set; }
            protected override FrameworkElement GenerateElement(DataGridCell cell, object item)
            {
                var presenter = new ContentPresenter { ContentTemplate = Template };
                presenter.SetBinding(ContentPresenter.ContentProperty, Binding);
                return presenter;
            }
            protected override FrameworkElement GenerateEditingElement(DataGridCell cell, object item) => GenerateElement(cell, item);
        }

        private sealed class ValueConverter : IValueConverter
        {
            public int Column;
            public int Emphasis;
            public int Precision;
            public bool Clipboard;

            public object Convert(object value, Type target, object parameter, CultureInfo culture)
            {
                if (!(value is ViewRow row)) return null;
                var sheet = row.View;
                if (Column >= sheet.Width) return null;
                var raw = sheet.Value(row.Index, Column);
                if (Column < sheet.FirstMeasure)
                {
                    if (sheet.Tree) return row.PathLabel;
                    if (row.Index == sheet.TotalIndex) return raw;
                    if (raw == DBNull.Value || (raw as string) == "") return TextLabel(raw);
                    return CellDisplay.Convert(raw, typeof(string), sheet.Source.Fields[sheet.Request.Rows[Column]].IsNumeric, culture);
                }
                bool missing = raw == null || raw == DBNull.Value;
                var number = missing ? 0 : System.Convert.ToDecimal(raw, CultureInfo.InvariantCulture);
                string full = missing ? "" : number.ToString(CultureInfo.InvariantCulture);
                if (Clipboard) return missing ? "" : sheet.Percent ? number.ToString("0.############################%", CultureInfo.InvariantCulture) : full;
                string format = Precision == 1 ? "0" : Precision == 2 ? "0.00" : Precision == 3 ? "0.0000" :
                    Precision == 4 ? "0.############################" : sheet.Percent ? "0.00" : "0.####";
                string formatted = missing ? "" : number.ToString("#,##" + format + (sheet.Percent ? "%" : ""), CultureInfo.InvariantCulture);
                // Auto precision must not turn a small, non-zero value into a visible zero.
                if (!missing && Precision == 0 && number != 0 && formatted.Trim('-', '0', '.', '%').Length == 0)
                    formatted = number.ToString("0.###E+0" + (sheet.Percent ? "%" : ""), CultureInfo.InvariantCulture);
                double scale = missing || Emphasis == 0 ? 0 : sheet.Scale(row.Index, Column);
                string hint = sheet.Captions[Column] + Environment.NewLine + (missing ? "No value" :
                    (sheet.Percent ? number.ToString("0.############################%", CultureInfo.InvariantCulture) : full));
                if (sheet.Calculation != PivotCalculation.Values)
                    hint += Environment.NewLine + "Source group: " + System.Convert.ToString(sheet.Result.Table.Rows[row.Index][Column], CultureInfo.InvariantCulture);
                return new
                {
                    Text = formatted, Hint = hint, Negative = number < 0,
                    Weight = row.Summary || sheet.Result.IsTotalColumn(Column) ? FontWeights.SemiBold : FontWeights.Normal,
                    Fraction = Emphasis == 1 ? Math.Abs(scale) : 1.0,
                    Opacity = Math.Abs(scale) == 0 ? 0 : Emphasis == 1 ? 0.19 : Math.Abs(scale) * 0.34
                };
            }

            public object ConvertBack(object value, Type target, object parameter, CultureInfo culture) => Binding.DoNothing;
        }

        private DataGridColumn CreateColumn(Header header)
        {
            Binding Cell(bool copying) => new Binding
            {
                Mode = BindingMode.OneWay,
                Converter = new ValueConverter
                {
                    Column = header.Index, Emphasis = Highlights.SelectedIndex,
                    Precision = Decimals.SelectedIndex, Clipboard = copying
                }
            };
            DataGridColumn column;
            if (header.Index < view.FirstMeasure)
                column = view.Tree
                    ? (DataGridColumn)new DataGridTemplateColumn { CellTemplate = (DataTemplate)FindResource("TreeCell") }
                    : new DataGridTextColumn { Binding = Cell(false), ElementStyle = CreateTextStyle(false) };
            else
                column = new MeasureColumn { Binding = Cell(false), Template = (DataTemplate)FindResource("MeasureCell") };

            column.Header = header;
            column.SortMemberPath = "c" + header.Index;
            column.ClipboardContentBinding = Cell(true);
            return column;
        }

        private void DisplayResult(PivotView sheet, int sort, ListSortDirection? direction, bool newResult)
        {
            if (newResult) collapsed.Clear();
            displayedResult = sheet.Result;
            view = sheet;
            order = sheet.Order;
            appliedRequest = sheet.Request;
            sortColumn = sort;
            sortDirection = direction;
            changingView = true;
            try
            {
                Calculation.SelectedIndex = (int)sheet.Calculation;
                for (int i = 0; i < Calculation.Items.Count; i++)
                {
                    var item = (ComboBoxItem)Calculation.Items[i];
                    var mode = (PivotCalculation)i;
                    item.IsEnabled = PivotView.Supports(sheet.Result, sheet.Request, mode);
                    item.ToolTip = item.IsEnabled ? null : PivotView.Requirements(mode);
                }
            }
            finally { changingView = false; }
            TreeActions.Visibility = view.Tree && view.TotalIndex > 0 ? Visibility.Visible : Visibility.Collapsed;
            AppliedSummary.Text = DescribeRequest(appliedRequest);
            Guidance.Visibility = sheet.TotalIndex == 0 ? Visibility.Visible : Visibility.Collapsed;
            GuidanceTitle.Text = sheet.Result.MatchedRows == 0 ? "No matching rows" : "Explore the total by group";
            GuidanceBody.Text = sheet.Result.MatchedRows == 0 ? "Adjust your filters and apply again." :
                "Add a field to Rows and choose Apply. Double-click a value to see its source rows.";
            Totals.Visibility = sheet.TotalIndex == 0 ? Visibility.Collapsed : Visibility.Visible;
            BuildColumns(newResult);
        }

        private void BuildColumns(bool resetOrder)
        {
            var previous = ResultGrid.Columns.ToDictionary(c => ((Header)c.Header).Index, c => new { c.DisplayIndex, c.Width });
            var widths = ResultGrid.Columns.GroupBy(c => c.Header.ToString()).ToDictionary(g => g.Key, g => g.First().Width);
            ResultGrid.ItemsSource = TotalGrid.ItemsSource = null;
            ResultGrid.FrozenColumnCount = TotalGrid.FrozenColumnCount = 0;
            ResultGrid.Columns.Clear();
            TotalGrid.Columns.Clear();
            activeResultGrid = null;

            bool canReorder = view.Calculation < PivotCalculation.Running;
            var labels = appliedRequest.Measures.Select(m => m.GetLabel(snapshot)).ToArray();
            for (int i = 0; i < view.Width; i++)
            {
                if (view.Tree && i > 0 && i < view.FirstMeasure) continue;
                bool grouping = i < view.FirstMeasure;
                string caption = view.Captions[i];
                string title = grouping ? caption : labels[(i - view.FirstMeasure) % labels.Length];
                if (view.Tree && grouping) title = caption = string.Join(" / ", appliedRequest.Rows.Select(FieldName));
                else if (grouping && i < appliedRequest.Rows.Length) title = FieldName(appliedRequest.Rows[i]);
                var header = new Header { Index = i, Full = caption, Title = title, Group = displayedResult.GetColumnKey(i) };
                var column = CreateColumn(header);
                column.Width = !resetOrder && previous.ContainsKey(i) ? previous[i].Width :
                    widths.TryGetValue(caption, out var width) ? width : new DataGridLength(grouping && view.Tree ? 210 : Math.Min(230, Math.Max(120, 26 + title.Length * 7)));
                // The original order defines 'previous' and 'running'. Keep it visible in these modes.
                column.CanUserReorder = !grouping && canReorder;
                ResultGrid.Columns.Add(column);
                var total = CreateColumn(header);
                BindingOperations.SetBinding(total, DataGridColumn.WidthProperty, new Binding(nameof(DataGridColumn.ActualWidth))
                    { Source = column, Mode = BindingMode.OneWay, Converter = ColumnWidth });
                TotalGrid.Columns.Add(total);
            }
            if (!resetOrder && canReorder)
            {
                foreach (var item in ResultGrid.Columns.OrderBy(c => previous[((Header)c.Header).Index].DisplayIndex).ToArray())
                    item.DisplayIndex = previous[((Header)item.Header).Index].DisplayIndex;
            }
            SyncColumnOrder();
            UpdateFrozenColumns();
            ShowRows();
            UpdateBands();
        }

        private void ShowRows()
        {
            visible = view.Visible(order, collapsed).ToArray();
            var grandTotal = new ViewRow(view, view.TotalIndex, false);
            ResultGrid.ItemsSource = view.TotalIndex == 0 ? new[] { grandTotal } :
                visible.Select(i => new ViewRow(view, i, collapsed.Contains(i))).ToArray();
            TotalGrid.ItemsSource = view.TotalIndex == 0 ? null : new[] { grandTotal };
            foreach (var column in ResultGrid.Columns)
                column.SortDirection = ((Header)column.Header).Index == sortColumn ? sortDirection : null;
            activeResultGrid = null;
            DrillButton.IsEnabled = false;
        }

        private void UpdateFrozenColumns()
        {
            if (view == null || ResultGrid.Columns.Count == 0) return;
            // A wide flat layout must always leave space for at least one measure.
            int freeze = 0;
            double available = ResultGrid.ActualWidth - SystemParameters.VerticalScrollBarWidth - 112;
            foreach (var column in ResultGrid.Columns.OrderBy(c => c.DisplayIndex).Take(view.LabelCount))
            {
                available -= column.ActualWidth;
                if (available < 0) break;
                freeze++;
            }
            ResultGrid.FrozenColumnCount = TotalGrid.FrozenColumnCount = freeze;
            ResultGrid.CanUserReorderColumns = freeze == view.LabelCount;
        }

        private void SetExpanded(int row, bool expand)
        {
            if (operation != null || view == null || !displayedResult.IsSubtotal(row)) return;
            int position = Array.IndexOf(visible, row);
            if (position < 0 || collapsed.Contains(row) != expand) return;
            if (expand) collapsed.Remove(row);
            else collapsed.Add(row);
            var scroll = GetScrollViewer(ResultGrid);
            double top = scroll?.VerticalOffset ?? 0;
            double left = scroll?.HorizontalOffset ?? 0;
            ShowRows();
            // A toggle changes only the rows after its parent.
            var cell = new DataGridCellInfo(ResultGrid.Items[position], ResultGrid.Columns[0]);
            ResultGrid.CurrentCell = cell;
            if (!ResultGrid.SelectedCells.Contains(cell)) ResultGrid.SelectedCells.Add(cell);
            scroll?.ScrollToVerticalOffset(top);
            scroll?.ScrollToHorizontalOffset(left);
        }

        private void ToggleGroup(object sender, RoutedEventArgs e)
        {
            if ((sender as Button)?.DataContext is ViewRow row && row.View == view)
                SetExpanded(row.Index, collapsed.Contains(row.Index));
        }

        private void ExpandAll(object sender, RoutedEventArgs e)
        {
            collapsed.Clear();
            ShowRows();
        }

        private void CollapseAll(object sender, RoutedEventArgs e)
        {
            collapsed.UnionWith(order.Where(displayedResult.IsSubtotal));
            ShowRows();
        }

        private void ResultSizeChanged(object sender, SizeChangedEventArgs e) => ScheduleBands();

        private void ScheduleBands()
        {
            if (updatingHeaders || disposed || view == null) return;
            updatingHeaders = true;
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                updatingHeaders = false;
                if (disposed || view == null) return;
                UpdateFrozenColumns();
                UpdateBands();
            }));
        }

        private void SyncColumnOrder()
        {
            if (TotalGrid.Columns.Count != ResultGrid.Columns.Count) return;
            foreach (var column in ResultGrid.Columns.OrderBy(c => c.DisplayIndex))
                TotalGrid.Columns[ResultGrid.Columns.IndexOf(column)].DisplayIndex = column.DisplayIndex;
        }

        private void ResultColumnReordered(object sender, DataGridColumnEventArgs e)
        {
            SyncColumnOrder();
            ScheduleBands();
        }

        // Consecutive columns with the same dimension prefix share a header band.
        // Scroll the band content under the fixed label area, including after resize.
        private readonly TranslateTransform bandOffset = new TranslateTransform();
        private void UpdateBands()
        {
            int levels = appliedRequest.Columns.Length;
            Bands.Visibility = levels > 0 ? Visibility.Visible : Visibility.Collapsed;
            BandCanvas.Children.Clear();
            if (levels == 0) return;
            const double height = 23;
            // Leave room for data and the pinned row when the window is docked short.
            bool compact = levels > 1 && ActualHeight < 352 + levels * height;
            if (compact) levels = 1;
            BandCanvas.Height = levels * height;
            var columns = ResultGrid.Columns.OrderBy(c => c.DisplayIndex).ToArray();
            double labels = columns.Take(view.LabelCount).Sum(c => c.ActualWidth);
            double frozen = columns.Take(ResultGrid.FrozenColumnCount).Sum(c => c.ActualWidth);
            var scrolling = new Canvas
            {
                Width = columns.Sum(c => c.ActualWidth), Height = BandCanvas.Height, RenderTransform = bandOffset
            };
            BandCanvas.Children.Add(scrolling);
            bandOffset.X = -(GetScrollViewer(ResultGrid)?.HorizontalOffset ?? 0);
            for (int level = 0; level < levels; level++)
            {
                double left = labels;
                int prefix = compact ? appliedRequest.Columns.Length - 1 : level;
                string title = compact ? string.Join(" / ", appliedRequest.Columns.Select(FieldName))
                    : FieldName(appliedRequest.Columns[level]);
                for (int i = view.LabelCount; i < columns.Length;)
                {
                    var key = ((Header)columns[i].Header).Group;
                    int end = i + 1;
                    while (end < columns.Length && SamePrefix(key, ((Header)columns[end].Header).Group, prefix)) end++;
                    double width = 0;
                    for (int j = i; j < end; j++) width += columns[j].ActualWidth;
                    AddBand(scrolling, left, level * height, width, height, key == null
                        ? (level == 0 ? "Grand total" : "")
                        : compact ? string.Join(" / ", key.Select(TextLabel)) : TextLabel(key[level]), false);
                    left += width;
                    i = end;
                }
                if (labels > frozen) AddBand(scrolling, 0, level * height, labels, height,
                    frozen == 0 ? title : "", true);
                if (frozen > 0) AddBand(BandCanvas, 0, level * height, frozen, height, title, true);
            }
        }

        private static bool SamePrefix(object[] a, object[] b, int level)
        {
            if (a == null || b == null) return a == b;
            for (int i = 0; i <= level; i++)
                if (!Equals(a[i], b[i])) return false;
            return true;
        }

        private static void AddBand(Canvas panel, double left, double top, double width, double height, string title, bool label)
        {
            var text = new TextBlock
            {
                Text = title, ToolTip = title, TextTrimming = TextTrimming.CharacterEllipsis,
                FontWeight = label ? FontWeights.Normal : FontWeights.SemiBold,
                TextAlignment = label ? TextAlignment.Left : TextAlignment.Center, VerticalAlignment = VerticalAlignment.Center
            };
            text.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeGridHeaderForegroundBrush");
            var border = new Border { Width = width, Height = height, BorderThickness = new Thickness(0, 0, 1, 1),
                Padding = new Thickness(9, 0, 9, 0), Child = text };
            border.SetResourceReference(Border.BorderBrushProperty, "AxialThemeSubtleBorderBrush");
            border.SetResourceReference(Border.BackgroundProperty, "AxialThemeGridHeaderBackgroundBrush");
            Canvas.SetLeft(border, left);
            Canvas.SetTop(border, top);
            panel.Children.Add(border);
        }
    }
}
