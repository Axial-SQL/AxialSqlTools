using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace AxialSqlTools.PivotGrid
{
    public partial class PivotBuilderControl : UserControl, IDisposable
    {
        private readonly ToolWindowThemeController theme;
        private PivotSnapshot snapshot;
        private PivotFilterWindow filterWindow;
        private readonly ObservableCollection<PivotField> rowFields = new ObservableCollection<PivotField>();
        private readonly ObservableCollection<PivotField> columnFields = new ObservableCollection<PivotField>();
        private readonly List<PivotMeasure> measures = new List<PivotMeasure>();
        private readonly List<PivotFilter> filters = new List<PivotFilter>();
        private bool updating;
        private bool disposed;
        private Point dragStart;
        private ListBox dragSource;
        private PivotField dragField;

        internal event EventHandler ConfigurationChanged;

        private CatalogField[] catalog;
        private ListCollectionView fieldView;
        private const string DragFormat = "AxialSqlTools.PivotField";
        private readonly Stopwatch scrollTimer = new Stopwatch();
        private PivotField dragging;
        private Border highlightedZone;

        private sealed class CatalogField : INotifyPropertyChanged
        {
            public PivotField Field { get; }
            public string Label { get; }
            public string Symbol { get; }
            public string Description => Field.Label + " (" + Field.DataType.Name + ")";
            public string Uses { get; private set; }
            public event PropertyChangedEventHandler PropertyChanged;

            public CatalogField(PivotField field, bool unique)
            {
                Field = field;
                Label = unique && !string.IsNullOrWhiteSpace(field.Name) ? field.Name : field.Label;
                Type type = field.DataType;
                Symbol = field.IsNumeric ? "123" : type == typeof(bool) ? "0/1" :
                    type == typeof(DateTime) || type == typeof(DateTimeOffset) ? "YMD" :
                    type == typeof(TimeSpan) ? "h:m" : type == typeof(Guid) ? "ID" :
                    type == typeof(byte[]) ? "0x" : "Aa";
            }

            public void SetUses(string uses)
            {
                if (Uses == uses) return;
                Uses = uses;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Uses)));
            }
        }

        private sealed class AggregationChoice
        {
            public PivotAggregation Value { get; set; }
            public string Label { get; set; }
        }

        private static readonly AggregationChoice[] Aggregations =
        {
            new AggregationChoice { Value = PivotAggregation.CountValues, Label = "Count" },
            new AggregationChoice { Value = PivotAggregation.DistinctCount, Label = "Distinct" },
            new AggregationChoice { Value = PivotAggregation.Sum, Label = "Sum" },
            new AggregationChoice { Value = PivotAggregation.Average, Label = "Average" },
            new AggregationChoice { Value = PivotAggregation.Minimum, Label = "Minimum" },
            new AggregationChoice { Value = PivotAggregation.Maximum, Label = "Maximum" }
        };

        public PivotBuilderControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            RowAxis.ItemsSource = rowFields;
            ColumnAxis.ItemsSource = columnFields;
            IsEnabled = false;
        }

        internal void Initialize(PivotSnapshot source)
        {
            if (disposed) throw new ObjectDisposedException(nameof(PivotBuilderControl));
            snapshot = source ?? throw new ArgumentNullException(nameof(source));
            var names = snapshot.Fields.GroupBy(field => field.Name, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Count(), StringComparer.OrdinalIgnoreCase);
            catalog = snapshot.Fields.Select(field => new CatalogField(field, names[field.Name] == 1)).ToArray();
            fieldView = new ListCollectionView(catalog);
            FieldCatalog.ItemsSource = fieldView;
            FieldSearch.Text = "";
            FieldCatalog.SelectedIndex = 0;
            NullTextIsNull.Visibility = snapshot.HasTypedValues ? Visibility.Collapsed : Visibility.Visible;
            IsEnabled = true;
            SetRequest(new PivotRequest());
        }

        internal PivotRequest GetRequest()
        {
            return new PivotRequest
            {
                Rows = rowFields.Select(f => f.Index).ToArray(),
                Columns = columnFields.Select(f => f.Index).ToArray(),
                Measures = measures.Select(m => m.Copy()).ToArray(),
                Filters = filters.Select(f => f.Copy()).ToArray(),
                NullTextIsNull = NullTextIsNull.IsChecked == true
            };
        }

        internal void SetRequest(PivotRequest request)
        {
            if (disposed) throw new ObjectDisposedException(nameof(PivotBuilderControl));
            if (snapshot == null) throw new InvalidOperationException("Initialize the builder before restoring a layout.");
            if (request == null) throw new ArgumentNullException(nameof(request));
            updating = true;
            try
            {
                var known = snapshot.Fields.ToDictionary(f => f.Index);
                var assigned = new HashSet<int>();
                rowFields.Clear();
                columnFields.Clear();
                foreach (int index in request.Rows ?? new int[0])
                    if (known.TryGetValue(index, out var field) && assigned.Add(index)) rowFields.Add(field);
                foreach (int index in request.Columns ?? new int[0])
                    if (known.TryGetValue(index, out var field) && assigned.Add(index)) columnFields.Add(field);
                measures.Clear();
                foreach (var source in request.Measures ?? new PivotMeasure[0])
                {
                    if (source == null || !Enum.IsDefined(typeof(PivotAggregation), source.Aggregation)) continue;
                    if (source.Aggregation == PivotAggregation.CountRows)
                        measures.Add(new PivotMeasure { Aggregation = PivotAggregation.CountRows, Value = -1 });
                    else if (known.TryGetValue(source.Value, out var field) &&
                             (!PivotEngine.RequiresNumber(source.Aggregation) || field.IsNumeric)) measures.Add(source.Copy());
                }
                if (measures.Count == 0) measures.Add(new PivotMeasure { Aggregation = PivotAggregation.CountRows, Value = -1 });
                filters.Clear();
                foreach (var filter in request.Filters ?? new PivotFilter[0])
                    if (filter != null && known.ContainsKey(filter.Field) && Enum.IsDefined(typeof(PivotFilterOperator), filter.Operator))
                        filters.Add(filter.Copy());
                NullTextIsNull.IsChecked = !snapshot.HasTypedValues && request.NullTextIsNull;
                BuilderMessage.Text = "Drag a field below or choose a destination.";
                RenderMeasures();
                RenderFilters();
                RefreshCatalog();
                UpdateAxisButtons();
            }
            finally { updating = false; }
            ConfigurationChanged?.Invoke(this, EventArgs.Empty);
        }

        private void Changed(string message = null)
        {
            if (disposed || updating || snapshot == null) return;
            if (message != null) BuilderMessage.Text = message;
            RefreshCatalog();
            UpdateAxisButtons();
            ConfigurationChanged?.Invoke(this, EventArgs.Empty);
        }

        private void RefreshCatalog()
        {
            if (catalog == null) return;
            var values = new HashSet<int>(measures.Select(m => m.Value));
            var filtered = new HashSet<int>(filters.Select(f => f.Field));
            foreach (var item in catalog)
            {
                var uses = new List<string>();
                if (rowFields.Contains(item.Field)) uses.Add("Rows");
                if (columnFields.Contains(item.Field)) uses.Add("Cols");
                if (values.Contains(item.Field.Index)) uses.Add("Values");
                if (filtered.Contains(item.Field.Index)) uses.Add("Filter");
                item.SetUses(string.Join(" · ", uses));
            }
            UpdateCatalogButtons();
        }

        private void FieldSearchChanged(object sender, TextChangedEventArgs e)
        {
            if (fieldView == null || disposed) return;
            string text = FieldSearch.Text.Trim();
            var selected = FieldCatalog.SelectedItem;
            fieldView.Filter = item =>
            {
                var field = (CatalogField)item;
                return field.Field.Label.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    field.Field.DataType.Name.IndexOf(text, StringComparison.OrdinalIgnoreCase) >= 0;
            };
            FieldCatalog.SelectedItem = selected != null && fieldView.Contains(selected)
                ? selected : fieldView.IsEmpty ? null : fieldView.GetItemAt(0);
            if (FieldCatalog.SelectedItem != null) FieldCatalog.ScrollIntoView(FieldCatalog.SelectedItem);
            SearchHint.Visibility = FieldSearch.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            ClearSearch.Visibility = FieldSearch.Text.Length == 0 ? Visibility.Collapsed : Visibility.Visible;
            EmptySearch.Visibility = fieldView.IsEmpty ? Visibility.Visible : Visibility.Collapsed;
            UpdateCatalogButtons();
        }

        private void ClearSearchClicked(object sender, RoutedEventArgs e)
        {
            FieldSearch.Clear();
            FieldSearch.Focus();
        }

        private void CatalogSelectionChanged(object sender, SelectionChangedEventArgs e) => UpdateCatalogButtons();

        private void UpdateCatalogButtons()
        {
            if (AddRowsButton == null) return;
            bool selected = FieldCatalog.SelectedItem is CatalogField;
            AddRowsButton.IsEnabled = AddColumnsButton.IsEnabled = AddValuesButton.IsEnabled = AddFilterButton.IsEnabled = selected;
        }

        private void AddRowsClicked(object sender, RoutedEventArgs e) => AssignSelected(RowAxis);
        private void AddColumnsClicked(object sender, RoutedEventArgs e) => AssignSelected(ColumnAxis);
        private void AddValuesClicked(object sender, RoutedEventArgs e)
        {
            if (FieldCatalog.SelectedItem is CatalogField field) AddMeasure(field.Field);
        }

        private void CatalogDoubleClicked(object sender, MouseButtonEventArgs e)
        {
            if (FindParent<ListBoxItem>(e.OriginalSource as DependencyObject) == null) return;
            AssignSelected(RowAxis);
            e.Handled = true;
        }

        private void CatalogKeyDown(object sender, KeyEventArgs e)
        {
            Key key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (sender == FieldSearch && key == Key.Down && Keyboard.Modifiers == ModifierKeys.None && FieldCatalog.SelectedIndex >= 0)
            {
                FieldCatalog.ScrollIntoView(FieldCatalog.SelectedItem);
                FieldCatalog.Focus();
                (FieldCatalog.ItemContainerGenerator.ContainerFromIndex(FieldCatalog.SelectedIndex) as ListBoxItem)?.Focus();
                e.Handled = true;
            }
            else if (Keyboard.Modifiers == ModifierKeys.Alt && (key == Key.R || key == Key.C || key == Key.V || key == Key.F))
            {
                if (key == Key.V) AddValuesClicked(sender, e);
                else if (key == Key.F) AddFilterClicked(sender, e);
                else AssignSelected(key == Key.R ? RowAxis : ColumnAxis);
                e.Handled = true;
            }
            else if (key == Key.Enter && Keyboard.Modifiers == ModifierKeys.None)
            {
                AssignSelected(RowAxis);
                e.Handled = true;
            }
        }

        private void AssignSelected(ListBox target)
        {
            if (FieldCatalog.SelectedItem is CatalogField field) AssignField(target, field.Field, -1);
        }

        private ObservableCollection<PivotField> FieldsFor(ListBox axis) => axis == RowAxis ? rowFields : columnFields;
        private string AxisName(ListBox axis) => axis == RowAxis ? "Rows" : "Columns";

        private void AssignField(ListBox target, PivotField field, int insertionIndex)
        {
            var fields = FieldsFor(target);
            var other = target == RowAxis ? columnFields : rowFields;
            int previous = fields.IndexOf(field);
            if (previous >= 0 && insertionIndex < 0)
            {
                target.SelectedItem = field;
                BuilderMessage.Text = field.Name + " is already in " + AxisName(target) + ".";
                return;
            }
            if (previous < 0 && !other.Contains(field) && rowFields.Count + columnFields.Count >= 6)
            {
                BuilderMessage.Text = "Rows and Columns can hold six fields total.";
                return;
            }
            bool moved = other.Remove(field);
            if (previous >= 0)
            {
                fields.RemoveAt(previous);
                if (insertionIndex > previous) insertionIndex--;
            }
            int index = insertionIndex < 0 ? fields.Count : Math.Min(insertionIndex, fields.Count);
            fields.Insert(index, field);
            target.SelectedItem = field;
            target.ScrollIntoView(field);
            Changed(moved ? "Moved " + field.Name + " to " + AxisName(target) + "."
                : (previous >= 0 ? "Reordered " : "Added ") + field.Name + " in " + AxisName(target) + ".");
        }

        private void AxisSelectionChanged(object sender, SelectionChangedEventArgs e) => UpdateAxisButtons();

        private void UpdateAxisButtons()
        {
            if (RowUpButton == null || ColumnUpButton == null) return;
            RowUpButton.IsEnabled = RowAxis.SelectedIndex > 0;
            RowDownButton.IsEnabled = RowAxis.SelectedIndex >= 0 && RowAxis.SelectedIndex < rowFields.Count - 1;
            RowActions.Visibility = rowFields.Count > 1 ? Visibility.Visible : Visibility.Collapsed;
            ColumnUpButton.IsEnabled = ColumnAxis.SelectedIndex > 0;
            ColumnDownButton.IsEnabled = ColumnAxis.SelectedIndex >= 0 && ColumnAxis.SelectedIndex < columnFields.Count - 1;
            ColumnActions.Visibility = columnFields.Count > 1 ? Visibility.Visible : Visibility.Collapsed;
            EmptyRows.Visibility = rowFields.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            EmptyColumns.Visibility = columnFields.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        private ListBox TaggedAxis(object sender) => (sender as FrameworkElement)?.Tag as string == "Rows" ? RowAxis : ColumnAxis;
        private void MoveUpClicked(object sender, RoutedEventArgs e) => MoveAxis(TaggedAxis(sender), -1);
        private void MoveDownClicked(object sender, RoutedEventArgs e) => MoveAxis(TaggedAxis(sender), 1);

        private void MoveAxis(ListBox axis, int offset)
        {
            var fields = FieldsFor(axis);
            int current = axis.SelectedIndex;
            int next = current + offset;
            if (current < 0 || next < 0 || next >= fields.Count) return;
            var field = fields[current];
            fields.Move(current, next);
            axis.SelectedItem = field;
            axis.ScrollIntoView(field);
            Changed("Reordered " + field.Name + " in " + AxisName(axis) + ".");
        }

        private void RemoveAxis(ListBox axis)
        {
            if (!(axis.SelectedItem is PivotField field)) return;
            RemoveAxisField(axis, field);
        }

        private void RemoveAxisField(ListBox axis, PivotField field)
        {
            var fields = FieldsFor(axis);
            int index = fields.IndexOf(field);
            if (!fields.Remove(field)) return;
            axis.SelectedIndex = fields.Count == 0 ? -1 : Math.Min(index, fields.Count - 1);
            Changed("Removed " + field.Name + " from " + AxisName(axis) + ".");
        }

        private void AxisItemRemoveClicked(object sender, RoutedEventArgs e)
        {
            var button = (Button)sender;
            var axis = FindParent<ListBox>(button);
            if (axis != null && button.Tag is PivotField field) RemoveAxisField(axis, field);
            e.Handled = true;
        }

        private void AxisKeyDown(object sender, KeyEventArgs e)
        {
            var axis = (ListBox)sender;
            Key key = e.Key == Key.System ? e.SystemKey : e.Key;
            if (key == Key.Delete && Keyboard.Modifiers == ModifierKeys.None)
            {
                RemoveAxis(axis);
                e.Handled = true;
            }
            else if (Keyboard.Modifiers == ModifierKeys.Alt && (key == Key.Up || key == Key.Down))
            {
                MoveAxis(axis, key == Key.Up ? -1 : 1);
                e.Handled = true;
            }
        }

        private static T FindParent<T>(DependencyObject value) where T : DependencyObject
        {
            while (value != null)
            {
                if (value is T found) return found;
                value = value is Visual ? VisualTreeHelper.GetParent(value) : (value as FrameworkContentElement)?.Parent;
            }
            return null;
        }

        private void FieldMouseDown(object sender, MouseButtonEventArgs e)
        {
            dragSource = null;
            dragField = null;
            if (FindParent<ButtonBase>(e.OriginalSource as DependencyObject) != null) return;
            var item = FindParent<ListBoxItem>(e.OriginalSource as DependencyObject);
            if (item == null) return;
            dragField = item.DataContext is CatalogField catalog ? catalog.Field : item.DataContext as PivotField;
            dragSource = sender as ListBox;
            dragStart = e.GetPosition(this);
        }

        private void EndFieldGesture(object sender, MouseButtonEventArgs e)
        {
            if (dragging != null) return;
            dragField = null;
            dragSource = null;
        }

        private void FieldMouseMove(object sender, MouseEventArgs e)
        {
            if (dragSource == null || dragField == null || e.LeftButton != MouseButtonState.Pressed) return;
            var point = e.GetPosition(this);
            if (Math.Abs(point.X - dragStart.X) < SystemParameters.MinimumHorizontalDragDistance &&
                Math.Abs(point.Y - dragStart.Y) < SystemParameters.MinimumVerticalDragDistance) return;
            // Keep field data within this control, even if a drag leaves the SSMS document.
            dragging = dragField;
            dragField = null;
            try
            {
                DragDrop.DoDragDrop(dragSource, new DataObject(DragFormat, ""), DragDropEffects.Copy | DragDropEffects.Move);
            }
            finally
            {
                HighlightZone(null);
                scrollTimer.Reset();
                dragging = null;
                dragSource = null;
            }
            e.Handled = true;
        }

        private void HighlightZone(Border zone)
        {
            if (highlightedZone == zone) return;
            highlightedZone?.ClearValue(Border.BorderBrushProperty);
            highlightedZone = zone;
            highlightedZone?.SetResourceReference(Border.BorderBrushProperty, "AxialThemeAccentBrush");
        }

        private void ScrollAssignments(object sender, MouseWheelEventArgs e)
        {
            // Axis lists have no scrollbar and should not consume the wheel. Avoid
            // changing a focused measure while scrolling through the assignment panel.
            if (Assignments.ScrollableHeight <= 0 || e.Delta == 0) return;
            var combo = FindParent<ComboBox>(e.OriginalSource as DependencyObject);
            if (combo?.IsDropDownOpen == true) return;
            if (e.Delta < 0) Assignments.ScrollToVerticalOffset(Assignments.VerticalOffset + 48);
            else Assignments.ScrollToVerticalOffset(Assignments.VerticalOffset - 48);
            e.Handled = true;
        }

        private void ScrollWhileDragging(object sender, DragEventArgs e)
        {
            if (dragging == null || (scrollTimer.IsRunning && scrollTimer.ElapsedMilliseconds < 90)) return;
            double y = e.GetPosition(Assignments).Y;
            if (y < 15) Assignments.LineUp();
            else if (y > Assignments.ActualHeight - 15) Assignments.LineDown();
            scrollTimer.Restart();
        }

        private void ZoneDragOver(object sender, DragEventArgs e)
        {
            var zone = (Border)sender;
            bool valid = dragging != null && !disposed && e.Data.GetDataPresent(DragFormat, false);
            HighlightZone(valid ? zone : null);
            bool copy = dragSource == FieldCatalog || zone == FilterZone || zone == ValueZone;
            e.Effects = !valid ? DragDropEffects.None : copy ? DragDropEffects.Copy : DragDropEffects.Move;
            e.Handled = true;
        }

        private void ZoneLeave(object sender, DragEventArgs e)
        {
            if (highlightedZone == sender) HighlightZone(null);
        }

        private void ZoneDrop(object sender, DragEventArgs e)
        {
            if (dragging == null || disposed || !e.Data.GetDataPresent(DragFormat, false)) return;
            var field = dragging;
            HighlightZone(null);
            e.Handled = true;
            if (sender == FilterZone)
            {
                // Do not enter the shell's modal loop inside the OLE drop callback.
                Dispatcher.BeginInvoke(new Action(() => EditFilterFor(field)));
                return;
            }
            if (sender == ValueZone) { AddMeasure(field); return; }
            var axis = sender == RowZone ? RowAxis : ColumnAxis;
            var targetItem = FindParent<ListBoxItem>(e.OriginalSource as DependencyObject);
            int index = FieldsFor(axis).Count;
            if (targetItem?.DataContext is PivotField targetField)
            {
                index = FieldsFor(axis).IndexOf(targetField);
                if (e.GetPosition(targetItem).Y > targetItem.ActualHeight / 2) index++;
            }
            AssignField(axis, field, index);
        }

        private void AddCountClicked(object sender, RoutedEventArgs e)
        {
            if (measures.Count >= PivotEngine.MaxColumns - 1 || measures.Any(m => m.Aggregation == PivotAggregation.CountRows)) return;
            measures.Add(new PivotMeasure { Value = -1, Aggregation = PivotAggregation.CountRows });
            RenderMeasures();
            RevealLast(MeasureRows);
            Changed("Added Count rows.");
        }

        private void AddMeasure(PivotField field)
        {
            if (field == null) return;
            if (measures.Count >= PivotEngine.MaxColumns - 1)
            {
                BuilderMessage.Text = "Remove a measure before adding another.";
                return;
            }
            var choices = field.IsNumeric
                ? new[] { PivotAggregation.Sum, PivotAggregation.Average, PivotAggregation.Minimum, PivotAggregation.Maximum, PivotAggregation.CountValues, PivotAggregation.DistinctCount }
                : new[] { PivotAggregation.CountValues, PivotAggregation.DistinctCount };
            // The same field can have different aggregations, but identical measures add no information.
            var available = choices.Where(a => !measures.Any(m => m.Value == field.Index && m.Aggregation == a)).ToArray();
            if (available.Length == 0)
            {
                BuilderMessage.Text = field.Name + " is already in Values. Change an existing aggregation to compare another statistic.";
                return;
            }
            measures.Add(new PivotMeasure { Value = field.Index, Aggregation = available[0] });
            RenderMeasures();
            RevealLast(MeasureRows);
            Changed("Added " + measures.Last().GetLabel(snapshot) + ".");
        }

        private Button RemoveButton(string label, RoutedEventHandler handler)
        {
            var remove = new Button { Style = (Style)FindResource("Remove"), ToolTip = label };
            AutomationProperties.SetName(remove, label);
            remove.Click += handler;
            return remove;
        }

        private static void RevealLast(StackPanel panel)
        {
            if (panel.Children.Count == 0) return;
            var last = (FrameworkElement)panel.Children[panel.Children.Count - 1];
            last.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded,
                new Action(() => { if (last.IsLoaded) last.BringIntoView(); }));
        }

        private void RenderMeasures()
        {
            MeasureRows.Children.Clear();
            AddCountButton.Visibility = measures.Count >= PivotEngine.MaxColumns - 1 || measures.Any(m => m.Aggregation == PivotAggregation.CountRows)
                ? Visibility.Collapsed : Visibility.Visible;
            foreach (var measure in measures)
            {
                var row = new DockPanel { Margin = new Thickness(0, 2, 0, 2) };
                bool count = measure.Aggregation == PivotAggregation.CountRows;
                if (measures.Count > 1 || !count)
                {
                    var remove = RemoveButton(measures.Count == 1 ? "Replace with Count rows" : "Remove measure", (s, e) =>
                    {
                        measures.Remove(measure);
                        if (measures.Count == 0) measures.Add(new PivotMeasure());
                        RenderMeasures();
                        Changed("Updated values.");
                    });
                    DockPanel.SetDock(remove, Dock.Right);
                    row.Children.Add(remove);
                }
                if (count)
                {
                    row.Children.Add(new TextBlock
                    {
                        Text = "Count rows", VerticalAlignment = VerticalAlignment.Center,
                        Margin = new Thickness(6, 2, 0, 2), ToolTip = "Counts all rows matching the filters, including NULL values."
                    });
                }
                else
                {
                    var aggregation = new ComboBox
                    {
                        DisplayMemberPath = "Label", Width = 96, MinHeight = 25, Margin = new Thickness(4, 0, 2, 0),
                        ToolTip = "Count skips NULL values. Distinct counts unique values."
                    };
                    DockPanel.SetDock(aggregation, Dock.Right);
                    row.Children.Add(aggregation);
                    var value = new ComboBox
                    {
                        DisplayMemberPath = "Label", MinHeight = 25, ItemsSource = catalog,
                        IsSynchronizedWithCurrentItem = false, SelectedItem = catalog[measure.Value]
                    };
                    AutomationProperties.SetName(value, "Measure field");
                    row.Children.Add(value);
                    void UpdateAggregation()
                    {
                        // Never silently switch to a different column to satisfy an aggregation.
                        var item = catalog[measure.Value];
                        value.ToolTip = item.Description;
                        AutomationProperties.SetName(aggregation, "Aggregation for " + item.Label);
                        var choices = Aggregations.Where(a => item.Field.IsNumeric || !PivotEngine.RequiresNumber(a.Value)).ToArray();
                        aggregation.ItemsSource = choices;
                        aggregation.SelectedItem = choices.FirstOrDefault(a => a.Value == measure.Aggregation) ?? choices[0];
                    }
                    UpdateAggregation();
                    aggregation.SelectionChanged += (s, e) =>
                    {
                        if (!(aggregation.SelectedItem is AggregationChoice choice) || choice.Value == measure.Aggregation) return;
                        measure.Aggregation = choice.Value;
                        Changed("Changed aggregate to " + choice.Label + ".");
                    };
                    value.SelectionChanged += (s, e) =>
                    {
                        if (!(value.SelectedItem is CatalogField item)) return;
                        measure.Value = item.Field.Index;
                        UpdateAggregation();
                        Changed("Using " + measure.GetLabel(snapshot) + ".");
                    };
                }
                MeasureRows.Children.Add(row);
            }
        }

        private void AddFilterClicked(object sender, RoutedEventArgs e)
        {
            if (FieldCatalog.SelectedItem is CatalogField item) EditFilterFor(item.Field);
        }

        internal void EditFilterFor(PivotField field)
        {
            if (!disposed && snapshot != null && IsEnabled && field != null)
                EditFilter(null, field);
        }

        private void EditFilter(PivotFilter current, PivotField initialField = null)
        {
            if (snapshot == null || filterWindow != null) return;
            using (var dialog = new PivotFilterWindow(snapshot, NullTextIsNull.IsChecked == true, current, initialField))
            {
                filterWindow = dialog;
                bool? accepted;
                try { accepted = dialog.ShowModal(); }
                finally { filterWindow = null; }
                if (disposed || accepted != true || dialog.Filter == null) return;
                int index = current == null ? -1 : filters.IndexOf(current);
                if (index < 0) filters.Add(dialog.Filter.Copy());
                else filters[index] = dialog.Filter.Copy();
                RenderFilters();
                if (index < 0) RevealLast(FilterChips);
                Changed("Filters changed. All filters must match.");
            }
        }

        private void ClearFiltersClicked(object sender, RoutedEventArgs e)
        {
            if (filters.Count == 0) return;
            filters.Clear();
            RenderFilters();
            Changed("All filters cleared.");
        }

        private void RenderFilters()
        {
            FilterChips.Children.Clear();
            ClearFiltersButton.Visibility = filters.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            FilterHeading.Text = filters.Count > 1 ? "Filters · match all" : "Filters";
            if (filters.Count == 0)
            {
                FilterChips.Children.Add(new TextBlock
                {
                    Text = "Drop a field to filter", Style = (Style)FindResource("Hint")
                });
                return;
            }
            foreach (var filter in filters)
            {
                var chip = new DockPanel { Margin = new Thickness(0, 1, 0, 1) };
                string label = FilterLabel(filter).Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
                var remove = RemoveButton("Remove filter: " + label, (s, e) =>
                {
                    filters.Remove(filter);
                    RenderFilters();
                    Changed("Filter removed.");
                });
                DockPanel.SetDock(remove, Dock.Right);
                chip.Children.Add(remove);
                var edit = new Button
                {
                    Content = new TextBlock { Text = label, TextTrimming = TextTrimming.CharacterEllipsis },
                    Style = (Style)FindResource("Quiet"), ToolTip = label + "\nClick to edit"
                };
                AutomationProperties.SetName(edit, "Edit filter: " + label);
                edit.Click += (s, e) => EditFilter(filter);
                chip.Children.Add(edit);
                FilterChips.Children.Add(chip);
            }
        }

        private string FilterLabel(PivotFilter filter)
        {
            string name = catalog[filter.Field].Label;
            switch (filter.Operator)
            {
                case PivotFilterOperator.In:
                    if (filter.Values?.Length == 1) return name + " = " + PivotEngine.Label(filter.Values[0]);
                    return name + " in " + (filter.Values?.Length ?? 0).ToString(CultureInfo.InvariantCulture) + " values";
                case PivotFilterOperator.IsNull: return name + " is null";
                case PivotFilterOperator.IsNotNull: return name + " is not null";
                case PivotFilterOperator.Equals: return name + " = " + filter.Text;
                case PivotFilterOperator.NotEquals: return name + " != " + filter.Text;
                case PivotFilterOperator.GreaterThan: return name + " > " + filter.Text;
                case PivotFilterOperator.GreaterThanOrEqual: return name + " >= " + filter.Text;
                case PivotFilterOperator.LessThan: return name + " < " + filter.Text;
                case PivotFilterOperator.LessThanOrEqual: return name + " <= " + filter.Text;
                default: return name + " contains " + filter.Text;
            }
        }

        private void NullHandlingChanged(object sender, RoutedEventArgs e)
        {
            if (NullTextIsNull != null) Changed("NULL handling changed. Apply to update the result.");
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            updating = true;
            filterWindow?.Close();
            filterWindow = null;
            snapshot = null;
            rowFields.Clear();
            columnFields.Clear();
            measures.Clear();
            filters.Clear();
            MeasureRows.Children.Clear();
            FilterChips.Children.Clear();
            FieldCatalog.ItemsSource = null;
            fieldView = null;
            catalog = null;
            dragging = null;
            HighlightZone(null);
            RowAxis.ItemsSource = ColumnAxis.ItemsSource = null;
            dragSource = null;
            dragField = null;
            ConfigurationChanged = null;
            theme.Dispose();
        }
    }
}
