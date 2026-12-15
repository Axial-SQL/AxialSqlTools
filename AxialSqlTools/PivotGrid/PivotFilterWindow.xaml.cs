using Microsoft.VisualStudio.PlatformUI;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;

namespace AxialSqlTools.PivotGrid
{
    public partial class PivotFilterWindow : DialogWindow, IDisposable
    {
        private readonly PivotSnapshot snapshot;
        private readonly bool nullTextIsNull;
        private readonly ToolWindowThemeController theme;
        private readonly DispatcherTimer searchTimer;
        private readonly HashSet<string> selectedValues = new HashSet<string>(StringComparer.Ordinal);
        private readonly PivotFilter existing;
        private CancellationTokenSource valueCancellation;
        private const int PageSize = 500;
        private KeyValuePair<string, int>[] values;
        private KeyValuePair<string, int>[] matches;
        private ValueChoice[] page;
        private int pageIndex;
        private int loadedField = -1;
        private bool updating;
        private bool initialized;
        private bool changingSelection;
        private bool disposed;
        private double valuesHeight = 570;

        internal PivotFilter Filter { get; private set; }

        internal PivotFilterWindow(PivotSnapshot snapshot, bool nullTextIsNull, PivotFilter existing = null, PivotField initialField = null)
        {
            this.snapshot = snapshot ?? throw new ArgumentNullException(nameof(snapshot));
            this.nullTextIsNull = nullTextIsNull;
            this.existing = existing;
            InitializeComponent();
            if (existing != null)
            {
                Title = "Edit filter";
                ApplyButton.Content = "Update filter";
            }
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            searchTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(180)
            };
            searchTimer.Tick += SearchTimerTick;
            FieldPicker.ItemsSource = snapshot.Fields;
            FieldPicker.SelectedItem = snapshot.Fields.FirstOrDefault(f => f.Index == existing?.Field)
                ?? initialField ?? snapshot.Fields.FirstOrDefault();
            TextValue.Text = existing?.Text ?? "";
            SetOperators(existing?.Operator ?? PivotFilterOperator.In);
            initialized = true;
            UpdateEditor();
            Loaded += FocusEditor;
        }

        private void FocusEditor(object sender, RoutedEventArgs e)
        {
            if (ValuesPanel.Visibility == Visibility.Visible) ValueSearch.Focus();
            else if (TextPanel.Visibility == Visibility.Visible) { TextValue.Focus(); TextValue.SelectAll(); }
            else OperatorPicker.Focus();
        }

        private PivotField SelectedField => FieldPicker.SelectedItem as PivotField;
        private PivotFilterOperator SelectedOperator => OperatorPicker.SelectedValue is PivotFilterOperator value
            ? value : PivotFilterOperator.In;

        private void SetOperators(PivotFilterOperator preferred)
        {
            updating = true;
            var operators = new List<OperatorChoice>
            {
                new OperatorChoice(PivotFilterOperator.In, "Selected values"),
                new OperatorChoice(PivotFilterOperator.Contains, "Contains"),
                new OperatorChoice(PivotFilterOperator.Equals, "Equals"),
                new OperatorChoice(PivotFilterOperator.NotEquals, "Does not equal"),
                new OperatorChoice(PivotFilterOperator.IsNull, "Is NULL"),
                new OperatorChoice(PivotFilterOperator.IsNotNull, "Is not NULL")
            };
            if (SelectedField?.IsNumeric == true)
            {
                operators.Add(new OperatorChoice(PivotFilterOperator.GreaterThan, "Greater than"));
                operators.Add(new OperatorChoice(PivotFilterOperator.GreaterThanOrEqual, "Greater than or equal"));
                operators.Add(new OperatorChoice(PivotFilterOperator.LessThan, "Less than"));
                operators.Add(new OperatorChoice(PivotFilterOperator.LessThanOrEqual, "Less than or equal"));
            }
            OperatorPicker.ItemsSource = operators;
            OperatorPicker.SelectedValue = operators.Any(o => o.Value == preferred) ? preferred : PivotFilterOperator.In;
            updating = false;
        }

        private void FieldChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!initialized || updating || disposed) return;
            CancelLoading();
            updating = true;
            loadedField = -1;
            values = matches = null;
            selectedValues.Clear();
            ValueSearch.Clear();
            TextValue.Clear();
            SetOperators(SelectedOperator);
            UpdateEditor();
        }

        private void OperatorChanged(object sender, SelectionChangedEventArgs e)
        {
            if (initialized && !updating && !disposed) UpdateEditor();
        }

        private void UpdateEditor()
        {
            ClearValidation();
            bool selectValues = SelectedOperator == PivotFilterOperator.In;
            bool isNull = SelectedOperator == PivotFilterOperator.IsNull || SelectedOperator == PivotFilterOperator.IsNotNull;
            bool wasValues = ValuesPanel.Visibility == Visibility.Visible;
            if (wasValues && !selectValues) valuesHeight = Height;
            ValuesPanel.Visibility = selectValues ? Visibility.Visible : Visibility.Collapsed;
            TextPanel.Visibility = !selectValues && !isNull ? Visibility.Visible : Visibility.Collapsed;
            NullHint.Visibility = isNull ? Visibility.Visible : Visibility.Collapsed;
            MinHeight = selectValues ? 440 : 305;
            if (wasValues != selectValues) Height = selectValues ? Math.Max(440, valuesHeight) : 320;
            TextHint.Text = RequiresNumber(SelectedField, SelectedOperator)
                ? "Enter a number using a period for decimals. Scientific notation is supported."
                : SelectedOperator == PivotFilterOperator.Contains
                    ? "Match text anywhere in the value. Matching is case-insensitive."
                    : "Compare the complete value, ignoring case. Use 'Selected values' to pick exact source values, including blanks.";
            NullHint.Text = SelectedOperator == PivotFilterOperator.IsNull
                ? "Include rows where this field is NULL."
                : "Include rows where this field has a non-NULL value.";
            CancelLoading();
            ApplyButton.IsEnabled = SelectedField != null;
            if (selectValues && SelectedField != null) RefreshValuesAsync();
        }

        private void CancelLoading()
        {
            searchTimer.Stop();
            valueCancellation?.Cancel();
            valueCancellation = null;
        }

        private void ShowListMessage(string message)
        {
            ListMessage.Text = message;
            ListMessage.Visibility = Visibility.Visible;
            SelectVisibleButton.IsEnabled = ClearVisibleButton.IsEnabled = false;
            ApplyButton.IsEnabled = false;
            Pager.Visibility = Visibility.Collapsed;
            SelectionInfo.Text = "";
            ValueList.ItemsSource = null;
            page = null;
        }

        private async void RefreshValuesAsync()
        {
            if (disposed || SelectedOperator != PivotFilterOperator.In || SelectedField == null) return;
            CancelLoading();
            var field = SelectedField;
            var cancellation = new CancellationTokenSource();
            valueCancellation = cancellation;
            var token = cancellation.Token;
            try
            {
                if (field.Index != loadedField)
                {
                    ShowListMessage("Counting distinct values...");
                    var saved = existing != null && existing.Field == field.Index && existing.Operator == PivotFilterOperator.In
                        ? existing.Values ?? new string[0] : new string[0];
                    var index = await Task.Run(() => PivotFilterIndex.CountValues(snapshot, field, nullTextIsNull, saved, token), token);
                    token.ThrowIfCancellationRequested();
                    values = index;
                    loadedField = field.Index;
                    selectedValues.Clear();
                    foreach (string value in saved) selectedValues.Add(PivotEngine.NormalizeNull(snapshot, field, nullTextIsNull, value));
                }
                // Pick up text entered during indexing. Searches after that point can
                // cancel the background scan without rebuilding the frequency index.
                string search = ValueSearch.Text;
                var source = values;
                var result = search.Length == 0 ? source :
                    await Task.Run(() => PivotFilterIndex.Search(source, search, token), token);
                token.ThrowIfCancellationRequested();
                matches = result;
                ShowPage(0);
            }
            catch (OperationCanceledException) { }
            catch (Exception ex)
            {
                if (!disposed && !token.IsCancellationRequested)
                {
                    ShowListMessage("Could not load the checklist.");
                    ShowValidation(ex.Message);
                }
            }
            finally
            {
                if (ReferenceEquals(valueCancellation, cancellation)) valueCancellation = null;
                cancellation.Dispose();
            }
        }

        private static bool IsNumericComparison(PivotFilterOperator operation) =>
            operation == PivotFilterOperator.GreaterThan || operation == PivotFilterOperator.GreaterThanOrEqual ||
            operation == PivotFilterOperator.LessThan || operation == PivotFilterOperator.LessThanOrEqual;

        private static bool RequiresNumber(PivotField field, PivotFilterOperator operation) => field?.IsNumeric == true &&
            (IsNumericComparison(operation) || operation == PivotFilterOperator.Equals || operation == PivotFilterOperator.NotEquals);

        private void SearchChanged(object sender, TextChangedEventArgs e)
        {
            if (!initialized || disposed) return;
            SearchHint.Visibility = ValueSearch.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            if (updating || SelectedOperator != PivotFilterOperator.In) return;
            ClearValidation();
            if (loadedField < 0 && valueCancellation != null) return;
            CancelLoading();
            ShowListMessage("Searching...");
            searchTimer.Start();
        }

        private void SearchTimerTick(object sender, EventArgs e) => RefreshValuesAsync();

        private void PreviousClicked(object sender, RoutedEventArgs e) => ShowPage(pageIndex - 1);
        private void NextClicked(object sender, RoutedEventArgs e) => ShowPage(pageIndex + 1);

        private void ShowPage(int index)
        {
            int pages = Math.Max(1, (matches.Length + PageSize - 1) / PageSize);
            if (index < 0 || index >= pages) return;
            pageIndex = index;
            // Even a million distinct values create at most one page of WPF
            // bindings, checkboxes, escaped labels and notification delegates.
            int offset = index * PageSize;
            page = new ValueChoice[Math.Min(PageSize, matches.Length - offset)];
            for (int i = 0; i < page.Length; i++)
            {
                var pair = matches[offset + i];
                page[i] = new ValueChoice(pair.Key, pair.Value, selectedValues.Contains(pair.Key), SelectionChanged);
            }
            ValueList.ItemsSource = page;
            if (page.Length > 0) ValueList.ScrollIntoView(page[0]);
            Pager.Visibility = pages > 1 ? Visibility.Visible : Visibility.Collapsed;
            PreviousPage.IsEnabled = index > 0;
            NextPage.IsEnabled = index < pages - 1;
            PageInfo.Text = string.Format("{0:N0} / {1:N0}", index + 1, pages);
            ListMessage.Text = "No matching values";
            ListMessage.Visibility = page.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
            SelectVisibleButton.IsEnabled = ClearVisibleButton.IsEnabled = page.Length != 0;
            ApplyButton.IsEnabled = true;
            UpdateSelectionInfo();
        }

        private void SelectionChanged(ValueChoice choice)
        {
            if (disposed || page == null) return;
            if (choice.IsSelected) selectedValues.Add(choice.Value);
            else selectedValues.Remove(choice.Value);
            if (!changingSelection)
            {
                ClearValidation();
                UpdateSelectionInfo();
            }
        }

        private void UpdateSelectionInfo()
        {
            SelectionInfo.Text = string.Format(CultureInfo.CurrentCulture, "{0:N0} selected  ·  {1:N0} shown of {2:N0} matching",
                selectedValues.Count, page.Length, matches.Length);
        }

        private void SelectVisibleClicked(object sender, RoutedEventArgs e) => SelectVisible(true);
        private void ClearVisibleClicked(object sender, RoutedEventArgs e) => SelectVisible(false);

        private void SelectVisible(bool select)
        {
            if (page == null) return;
            changingSelection = true;
            try
            {
                foreach (var choice in page) choice.IsSelected = select;
            }
            finally { changingSelection = false; }
            ClearValidation();
            UpdateSelectionInfo();
        }

        private void ValueListKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Space || Keyboard.Modifiers != ModifierKeys.None) return;
            // The checkbox's own Space handling remains available when it holds focus.
            if (e.OriginalSource is CheckBox) return;
            if (ValueList.SelectedItem is ValueChoice choice)
            {
                choice.IsSelected = !choice.IsSelected;
                e.Handled = true;
            }
        }

        private void TextValueChanged(object sender, TextChangedEventArgs e)
        {
            if (initialized) ClearValidation();
        }

        private void ApplyClicked(object sender, RoutedEventArgs e)
        {
            var field = SelectedField;
            if (field == null) { ShowValidation("Choose a field."); return; }
            var operation = SelectedOperator;
            if (operation == PivotFilterOperator.In && (page == null || loadedField != field.Index)) return;
            if (operation == PivotFilterOperator.In && selectedValues.Count == 0)
            {
                ShowValidation("Select at least one value, or cancel to leave this filter unchanged.");
                ValueList.Focus();
                return;
            }
            string comparison = TextPanel.Visibility == Visibility.Visible ? TextValue.Text : "";
            if (operation == PivotFilterOperator.Contains && comparison.Length == 0)
            {
                ShowValidation("Enter the text to find, or choose Is not NULL for every non-NULL value.");
                TextValue.Focus();
                return;
            }
            if (RequiresNumber(field, operation) && (comparison != "NULL" || snapshot.HasTypedValues || IsNumericComparison(operation)))
            {
                decimal number;
                // Use the engine's precision check so high-precision SQL decimals cannot silently round here.
                comparison = comparison.Trim();
                if (!PivotEngine.TryParseDecimalExact(comparison, out number))
                {
                    ShowValidation("Enter a decimal within range, or cast higher-precision values in SQL first.");
                    TextValue.Focus();
                    TextValue.SelectAll();
                    return;
                }
            }
            Filter = new PivotFilter
            {
                Field = field.Index,
                Operator = operation,
                Text = comparison,
                Values = operation == PivotFilterOperator.In
                    ? selectedValues.OrderBy(v => v, StringComparer.Ordinal).ToArray() : new string[0]
            };
            DialogResult = true;
        }

        private void ShowValidation(string message)
        {
            ValidationMessage.Text = message;
            ValidationMessage.Visibility = Visibility.Visible;
        }

        private void ClearValidation()
        {
            ValidationMessage.Text = "";
            ValidationMessage.Visibility = Visibility.Collapsed;
        }

        protected override void OnClosed(EventArgs e)
        {
            Dispose();
            base.OnClosed(e);
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            CancelLoading();
            Loaded -= FocusEditor;
            searchTimer.Tick -= SearchTimerTick;
            ValueList.ItemsSource = null;
            values = matches = null;
            page = null;
            selectedValues.Clear();
            theme.Dispose();
        }

        private sealed class OperatorChoice
        {
            public PivotFilterOperator Value { get; }
            public string Label { get; }
            public OperatorChoice(PivotFilterOperator value, string label) { Value = value; Label = label; }
        }

        private sealed class ValueChoice : INotifyPropertyChanged
        {
            private readonly Action<ValueChoice> selectionChanged;
            private bool isSelected;
            public string Value { get; }
            public string Display { get; }
            public string Frequency { get; }
            public bool IsSelected
            {
                get => isSelected;
                set
                {
                    if (isSelected == value) return;
                    isSelected = value;
                    PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsSelected)));
                    selectionChanged(this);
                }
            }
            public event PropertyChangedEventHandler PropertyChanged;
            public ValueChoice(string value, int count, bool selected, Action<ValueChoice> selectionChanged)
            {
                Value = value;
                Frequency = count == 1 ? "1 row" : count.ToString("N0", CultureInfo.CurrentCulture) + " rows";
                Display = value == null ? "(NULL)" : value.Length == 0 ? "(Empty string)" :
                    value == "(NULL)" || value == "(Empty string)" ? value + " (text)" :
                    value.Replace("\\", "\\\\").Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t");
                isSelected = selected;
                this.selectionChanged = selectionChanged;
            }
        }
    }
}
