using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

namespace AxialSqlTools.DataCompare
{
    public partial class DataCompareWindowControl : UserControl, IDisposable
    {
        private const int PageSize = 200;
        private const int PreviewCharacters = 500000;
        private readonly ToolWindowThemeController theme;
        private readonly ObservableCollection<ColumnMapping> mappings = new ObservableCollection<ColumnMapping>();
        public ObservableCollection<TableColumn> TargetColumns { get; } = new ObservableCollection<TableColumn>();
        private TableSchema sourceSchema, targetSchema;
        private ComparisonResult result;
        private CancellationTokenSource operation;
        private long page;
        private bool initialized, settingKey, changingMappings, disposed;
        public DataCompareWindowControl()
        {
            InitializeComponent();
            DataContext = this;
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            MappingGrid.ItemsSource = mappings;
            SourceEndpoint.EndpointChanged += EndpointChanged;
            TargetEndpoint.EndpointChanged += EndpointChanged;
            initialized = true;
            CollectionViewSource.GetDefaultView(mappings).Filter = MatchesColumnFilter;
            UpdateSetupState();
        }

        private async void EndpointChanged(object sender, EventArgs e)
        {
            if (!initialized || disposed || operation != null) return;
            InvalidateResult();
            foreach (var mapping in mappings) mapping.PropertyChanged -= MappingChanged;
            mappings.Clear(); TargetColumns.Clear(); KeyBox.ItemsSource = null;
            sourceSchema = targetSchema = null; CompareButton.IsEnabled = false;
            UpdateSetupState();
            if (SourceEndpoint.IsBusy || TargetEndpoint.IsBusy || SourceEndpoint.SelectedTable == null || TargetEndpoint.SelectedTable == null) return;
            var source = SourceEndpoint.SelectedTable; var target = TargetEndpoint.SelectedTable;
            string sourceConnection = SourceEndpoint.ConnectionString, targetConnection = TargetEndpoint.ConnectionString;
            await RunAsync(async token =>
            {
                var schemas = await Task.WhenAll(
                    Task.Run(() => SqlTableReader.LoadSchema(sourceConnection, source.Schema, source.Name, token), token),
                    Task.Run(() => SqlTableReader.LoadSchema(targetConnection, target.Schema, target.Name, token), token));
                if (disposed) return;
                sourceSchema = schemas[0]; targetSchema = schemas[1];
                foreach (var column in targetSchema.Columns) TargetColumns.Add(column);
                foreach (var mapping in ComparisonPlan.AutoMap(sourceSchema, targetSchema))
                { mappings.Add(mapping); mapping.PropertyChanged += MappingChanged; }
                var keys = new List<KeyChoice> { new KeyChoice { Label = "Custom key - select columns below" } };
                keys.AddRange(sourceSchema.Keys.Select(k => new KeyChoice { Key = k, Label = k.Name + " (" + string.Join(", ", k.Columns) + ")" }));
                settingKey = true;
                KeyBox.ItemsSource = keys;
                KeyBox.SelectedItem = keys.FirstOrDefault(k => k.Key != null && k.Key.Columns.Count == mappings.Count(m => m.IsKey) &&
                    k.Key.Columns.All(n => mappings.Any(m => m.IsKey && m.Source.Name == n))) ?? keys[0];
                settingKey = false;
                StatusText.Text = "Review the mappings and comparison key, then select Compare.";
            }, "Loading table metadata...");
        }

        private void ReloadMappingClick(object sender, RoutedEventArgs e) => EndpointChanged(sender, e);

        private void MappingChanged(object sender, PropertyChangedEventArgs e)
        {
            if (changingMappings || (e.PropertyName != nameof(ColumnMapping.Include) &&
                e.PropertyName != nameof(ColumnMapping.IsKey) && e.PropertyName != nameof(ColumnMapping.Target))) return;
            InvalidateResult();
            if (!settingKey && KeyBox.Items.Count > 0 && KeyBox.SelectedItem is KeyChoice choice && choice.Key != null &&
                !choice.Key.Columns.OrderBy(n => n, StringComparer.Ordinal).SequenceEqual(
                    mappings.Where(m => m.IsKey).Select(m => m.Source.Name).OrderBy(n => n, StringComparer.Ordinal)))
            { settingKey = true; KeyBox.SelectedIndex = 0; settingKey = false; }
            UpdateSetupState();
        }

        private void KeyChanged(object sender, SelectionChangedEventArgs e)
        {
            if (settingKey || !(KeyBox.SelectedItem is KeyChoice choice) || choice.Key == null) return;
            changingMappings = settingKey = true;
            try { foreach (var mapping in mappings) mapping.IsKey = choice.Key.Columns.Contains(mapping.Source.Name); }
            finally { changingMappings = settingKey = false; }
            InvalidateResult();
            UpdateSetupState();
        }

        private void IncludeCompatibleClick(object sender, RoutedEventArgs e)
        {
            changingMappings = true;
            try
            {
                foreach (var mapping in mappings.Where(m => m.Target != null && m.Source.Supported && m.Target.Supported &&
                    m.Source.Writable && m.Target.Writable && m.Source.HasMatchingType(m.Target))) mapping.Include = true;
            }
            finally { changingMappings = false; }
            InvalidateResult(); UpdateSetupState();
        }

        private void KeysOnlyClick(object sender, RoutedEventArgs e)
        {
            changingMappings = true;
            try { foreach (var mapping in mappings.Where(m => !m.IsKey)) mapping.Include = false; }
            finally { changingMappings = false; }
            InvalidateResult(); UpdateSetupState();
        }

        private bool MatchesColumnFilter(object value)
        {
            var mapping = (ColumnMapping)value;
            if (IssuesOnlyBox.IsChecked == true && !mapping.HasIssue) return false;
            string search = ColumnSearchBox.Text.Trim();
            return search.Length == 0 || mapping.Source.Name.IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0 ||
                (mapping.Target != null && mapping.Target.Name.IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        private void ColumnFilterChanged(object sender, RoutedEventArgs e)
        {
            if (initialized) RefreshMappingFilter();
        }

        private void RefreshMappingFilter()
        {
            CollectionViewSource.GetDefaultView(mappings).Refresh();
            MappingEmptyText.Text = mappings.Count == 0 ? "Choose both tables to see their columns." : "No columns match this filter.";
            MappingEmptyText.Visibility = MappingGrid.Items.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        private void OptionsChanged(object sender, RoutedEventArgs e)
        {
            if (!initialized) return;
            InvalidateResult(); UpdateSetupState();
        }

        private void UpdateSetupState()
        {
            if (!initialized || disposed) return;
            var duplicateTargets = new HashSet<string>(mappings.Where(m => m.Include && m.Target != null)
                .GroupBy(m => m.Target.Name, StringComparer.Ordinal).Where(group => group.Count() > 1).Select(group => group.Key), StringComparer.Ordinal);
            foreach (var mapping in mappings)
                mapping.HasDuplicateTarget = mapping.Include && mapping.Target != null && duplicateTargets.Contains(mapping.Target.Name);
            bool endpointsReady = !SourceEndpoint.IsBusy && !TargetEndpoint.IsBusy &&
                SourceEndpoint.SelectedTable != null && TargetEndpoint.SelectedTable != null;
            bool schemasReady = sourceSchema != null && targetSchema != null;
            ReloadMappingButton.IsEnabled = operation == null && endpointsReady;
            MappingActions.IsEnabled = KeyBox.IsEnabled = schemasReady && operation == null;
            MappingStatus.Text = schemasReady ? mappings.Count.ToString("N0") + " columns | " +
                mappings.Count(m => m.Include).ToString("N0") + " included | " + mappings.Count(m => m.IsKey) + " key columns | " +
                mappings.Count(m => m.Target == null) + " unmapped. Computed and rowversion columns are excluded by default." :
                "Select a source and target table to load their columns.";
            string message;
            bool valid = false;
            if (SourceEndpoint.IsBusy || TargetEndpoint.IsBusy) message = "Loading tables...";
            else if (!endpointsReady) message = "Choose a source table and a target table to begin.";
            else if (!schemasReady) message = operation != null ? "Loading table columns..." : "Columns are not loaded. Select Reload columns to retry.";
            else
            {
                try { BuildPlan(false); valid = true; message = "Ready to compare. Comparison reads both tables; it does not change data."; }
                catch (InvalidOperationException ex) { message = ex.Message; }
            }
            ValidationText.Text = message;
            ValidationText.SetResourceReference(TextBlock.ForegroundProperty,
                schemasReady && !valid ? "AxialThemeStatusErrorBrush" : "AxialThemeForegroundBrush");
            CompareButton.IsEnabled = valid && operation == null;
            CompareButton.ToolTip = valid ? "Compare the selected columns using the chosen row key." : message;
            RefreshMappingFilter();
        }

        private ComparisonPlan BuildPlan(bool commitEdits = true)
        {
            if (commitEdits)
            {
                MappingGrid.CommitEdit(DataGridEditingUnit.Cell, true);
                MappingGrid.CommitEdit(DataGridEditingUnit.Row, true);
            }
            if (!int.TryParse(TimeoutBox.Text, out int timeout) || timeout < 1 || timeout > 86400)
                throw new InvalidOperationException("In Advanced options, enter a query timeout between 1 and 86400 seconds.");
            if (!int.TryParse(DiskLimitBox.Text, out int disk) || disk < 1 || disk > 1024)
                throw new InvalidOperationException("In Advanced options, enter a temporary storage limit between 1 and 1024 GiB.");
            var plan = new ComparisonPlan { Source = sourceSchema, Target = targetSchema,
                Columns = mappings.Where(m => m.Include).Select(m => m.Copy()).ToList(),
                Options = new ComparisonOptions { CommandTimeoutSeconds = timeout, MaxTemporaryBytes = disk * 1024L * 1024 * 1024,
                    UseSnapshotIsolation = SnapshotBox.IsChecked == true, IgnoreCase = IgnoreCaseBox.IsChecked == true, IgnoreTrailingSpaces = IgnoreSpacesBox.IsChecked == true } };
            plan.Validate();
            return plan;
        }

        private async void CompareClick(object sender, RoutedEventArgs e)
        {
            await RunAsync(async token =>
            {
                var plan = BuildPlan();
                InvalidateResult();
                string sourceConnection = SourceEndpoint.ConnectionString, targetConnection = TargetEndpoint.ConnectionString;
                var progress = Progress();
                var comparison = await Task.Run(() => ComparisonEngine.Compare(plan,
                    SqlTableReader.ReadRows(sourceConnection, plan, true, token), SqlTableReader.ReadRows(targetConnection, plan, false, token), token, progress), token);
                if (disposed) { comparison.Dispose(); return; }
                result = comparison; ResultsTab.IsEnabled = true;
                ComparisonContextText.Text = "Source: " + EndpointLabel(result.Plan.Source) + "   ->   Target: " + EndpointLabel(result.Plan.Target);
                KindBox.ItemsSource = Enum.GetValues(typeof(DifferenceKind)).Cast<DifferenceKind>().Select(k => new KindChoice { Kind = k, Label = KindLabel(k) + " (" + result.Count(k).ToString("N0") + ")" }).ToList();
                KindBox.SelectedIndex = Array.FindIndex(Enum.GetValues(typeof(DifferenceKind)).Cast<DifferenceKind>().ToArray(), k => result.Count(k) > 0);
                if (KindBox.SelectedIndex < 0) KindBox.SelectedIndex = 0;
                MainTabs.SelectedItem = ResultsTab;
                ShowPage();
                StatusText.Text = "Comparison complete. Values represent the rows read during this run.";
            }, "Starting comparison...");
        }

        private IProgress<ComparisonProgress> Progress()
        {
            var currentOperation = operation;
            return new Progress<ComparisonProgress>(value => { if (!disposed && operation == currentOperation) StatusText.Text = value.ToString(); });
        }

        private async Task RunAsync(Func<CancellationToken, Task> action, string status)
        {
            if (disposed || operation != null) return;
            var cancellation = new CancellationTokenSource(); operation = cancellation;
            SetBusy(true); StatusText.Text = status;
            try { await action(cancellation.Token); }
            catch (Exception ex)
            {
                if (!disposed)
                {
                    StatusText.Text = cancellation.IsCancellationRequested ? "Operation cancelled. Compare again before synchronizing." : ex.Message;
                    if (!cancellation.IsCancellationRequested) MessageBox.Show(Window.GetWindow(this), ex.Message, "Table Data Compare", MessageBoxButton.OK, MessageBoxImage.Error);
                }
            }
            finally
            {
                operation = null; cancellation.Dispose();
                if (disposed) { result?.Dispose(); result = null; }
                else SetBusy(false);
            }
        }

        private void SetBusy(bool busy)
        {
            SetupPanel.IsEnabled = !busy; ResultActions.IsEnabled = !busy; RowsGrid.IsEnabled = !busy;
            SyncActions.IsEnabled = !busy; CancelButton.IsEnabled = busy;
            CancelButton.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            UpdateSetupState();
            BusyProgress.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            if (!busy) UpdateSummary();
        }

        private void CancelClick(object sender, RoutedEventArgs e) { operation?.Cancel(); CancelButton.IsEnabled = false; StatusText.Text = "Cancelling..."; }

        private void InvalidateScript()
        {
            ScriptBox.Clear(); ScriptNote.Text = ""; ScriptTab.IsEnabled = false;
            if (MainTabs.SelectedItem == ScriptTab) MainTabs.SelectedIndex = result == null ? 0 : 1;
        }
        private void InvalidateResult()
        {
            if (result != null) { result.Dispose(); result = null; StatusText.Text = "Setup changed. Run the comparison again."; }
            if (MainTabs != null) MainTabs.SelectedIndex = 0;
            if (SummaryText != null) SummaryText.Text = "";
            if (SelectionSummaryText != null) SelectionSummaryText.Text = "";
            if (RowsGrid != null) RowsGrid.ItemsSource = null;
            if (DetailsGrid != null) DetailsGrid.ItemsSource = null;
            if (ResultsTab != null) ResultsTab.IsEnabled = false;
            if (ScriptBox != null) InvalidateScript();
        }

        private DifferenceKind CurrentKind => (KindBox.SelectedItem as KindChoice)?.Kind ?? DifferenceKind.Different;
        private void KindChanged(object sender, SelectionChangedEventArgs e) { page = 0; ShowPage(); }
        private void PreviousClick(object sender, RoutedEventArgs e) { if (page > 0) page--; ShowPage(); }
        private void NextClick(object sender, RoutedEventArgs e) { page++; ShowPage(); }

        private void PageNumberKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            GoClick(sender, e);
        }

        private void GoClick(object sender, RoutedEventArgs e)
        {
            if (result == null || operation != null) return;
            long last = PageTotal();
            if (!long.TryParse(PageNumber.Text, NumberStyles.Integer | NumberStyles.AllowThousands,
                CultureInfo.CurrentCulture, out var number) || number < 1 || number > last)
            {
                PageLabel.Text = "Enter a page from 1 to " + last.ToString("N0") + ".";
                PageNumber.Focus();
                PageNumber.SelectAll();
                return;
            }
            page = number - 1;
            ShowPage();
        }

        private long PageTotal() => Math.Max(1, (result.Count(CurrentKind) + PageSize - 1) / PageSize);

        private void ShowPage()
        {
            if (result == null) return;
            long pages = PageTotal();
            page = Math.Max(0, Math.Min(page, pages - 1));
            RowsGrid.ItemsSource = result.Read(CurrentKind, page * PageSize, PageSize).Select(r => new RowView(result, r, () => { InvalidateScript(); UpdateSummary(); })).ToList();
            long count = result.Count(CurrentKind);
            PageNumber.Text = (page + 1).ToString();
            PageCount.Text = "of " + pages.ToString("N0");
            PageNumber.IsEnabled = GoButton.IsEnabled = pages > 1;
            PageLabel.Text = count == 0 ? "0 rows" : "Rows " + (page * PageSize + 1).ToString("N0") + "-" +
                Math.Min((page + 1) * PageSize, count).ToString("N0") + " of " + count.ToString("N0");
            ResultsEmptyText.Visibility = count == 0 ? Visibility.Visible : Visibility.Collapsed;
            SelectCategoryButton.IsEnabled = ClearCategoryButton.IsEnabled = count > 0 && CurrentKind != DifferenceKind.Identical;
            ChangedOnlyBox.IsEnabled = CurrentKind == DifferenceKind.Different;
            CategoryHintText.Text = CurrentKind == DifferenceKind.OnlyTarget ?
                "Selected target-only rows will be DELETED from the target. These rows are excluded by default. Selection applies across all pages." :
                CurrentKind == DifferenceKind.OnlySource ? "Selected source-only rows will be INSERTED into the target. Selection applies across all pages." :
                CurrentKind == DifferenceKind.Identical ? "These rows match using the selected comparison options and need no synchronization." :
                "Selected rows will UPDATE target values. Double-click a column below to inspect its full source and target values.";
            PreviousButton.IsEnabled = page > 0; NextButton.IsEnabled = page + 1 < pages;
            if (RowsGrid.Items.Count > 0)
            {
                RowsGrid.SelectedIndex = 0;
                RowsGrid.ScrollIntoView(RowsGrid.SelectedItem);
            }
            else DetailsGrid.ItemsSource = null;
            UpdateSummary();
        }

        private void RowChanged(object sender, SelectionChangedEventArgs e) => ShowDetails();
        private void DetailFilterChanged(object sender, RoutedEventArgs e) => ShowDetails();

        private void ShowDetails()
        {
            if (!(RowsGrid.SelectedItem is RowView row) || result == null) { DetailsGrid.ItemsSource = null; return; }
            var difference = result.Read(row.Kind, row.Index, 1).Single();
            DetailsGrid.ItemsSource = result.Plan.Columns.Select((m, i) => new ColumnView {
                Name = m.Source.Name + (m.Source.Name == m.Target.Name ? "" : " -> " + m.Target.Name) + (m.IsKey ? " (key)" : ""),
                Source = CellDisplay(difference.Source, i), Target = CellDisplay(difference.Target, i), Changed = difference.Changed[i],
                SourceValue = difference.Source?[i], TargetValue = difference.Target?[i], HasSource = difference.Source != null, HasTarget = difference.Target != null })
                .Where(c => CurrentKind != DifferenceKind.Different || ChangedOnlyBox.IsChecked != true || c.Changed).ToList();
        }

        private void DetailDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (!(DetailsGrid.SelectedItem is ColumnView column)) return;
            var layout = new DockPanel { Margin = new Thickness(10) };
            var linked = new CheckBox { Content = "Scroll both values together", IsChecked = true, Margin = new Thickness(5) };
            DockPanel.SetDock(linked, Dock.Top);
            layout.Children.Add(linked);
            var panel = new Grid();
            layout.Children.Add(panel);
            var editors = new TextBox[2];
            panel.ColumnDefinitions.Add(new ColumnDefinition()); panel.ColumnDefinitions.Add(new ColumnDefinition());
            for (int i = 0; i < 2; i++)
            {
                var group = new GroupBox { Header = i == 0 ? "Source" : "Target", Margin = new Thickness(4) };
                bool exists = i == 0 ? column.HasSource : column.HasTarget;
                object value = i == 0 ? column.SourceValue : column.TargetValue;
                group.Content = editors[i] = new TextBox { Text = exists ? ValueCodec.Display(value, int.MaxValue) : "<no row>", IsReadOnly = true,
                    FontFamily = new System.Windows.Media.FontFamily("Consolas"), AcceptsReturn = true,
                    HorizontalScrollBarVisibility = ScrollBarVisibility.Auto, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
                Grid.SetColumn(group, i); panel.Children.Add(group);
            }
            foreach (var editor in editors)
            {
                var other = editor == editors[0] ? editors[1] : editors[0];
                // Ignore the programmatic scroll on the other side, including clamping of shorter text.
                editor.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler((s, args) =>
                {
                    if (linked.IsChecked != true || !(editor.IsKeyboardFocusWithin || editor.IsMouseOver)) return;
                    if (args.VerticalChange != 0) other.ScrollToVerticalOffset(args.VerticalOffset);
                    if (args.HorizontalChange != 0) other.ScrollToHorizontalOffset(args.HorizontalOffset);
                }));
            }
            var window = new Microsoft.VisualStudio.PlatformUI.DialogWindow { Title = column.Name, Owner = Window.GetWindow(this), Width = 1000, Height = 600, Content = layout,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            window.SetResourceReference(Control.BackgroundProperty, "AxialThemeBackgroundBrush");
            window.SetResourceReference(Control.ForegroundProperty, "AxialThemeForegroundBrush");
            window.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("/AxialSqlTools;component/Themes/SharedToolWindowTheme.xaml", UriKind.Relative) });
            using (var controller = new ToolWindowThemeController(window, () => ToolWindowThemeResources.ApplySharedTheme(window))) window.ShowDialog();
        }

        private void SelectCategoryClick(object sender, RoutedEventArgs e) { if (result != null) { result.Selection.SetAll(CurrentKind, true); InvalidateScript(); ShowPage(); } }
        private void ClearCategoryClick(object sender, RoutedEventArgs e) { if (result != null) { result.Selection.SetAll(CurrentKind, false); InvalidateScript(); ShowPage(); } }

        private void UpdateSummary()
        {
            if (result == null) return;
            SummaryText.Text = string.Join("   |   ", Enum.GetValues(typeof(DifferenceKind)).Cast<DifferenceKind>().Select(k => KindLabel(k) + ": " + result.Count(k).ToString("N0")));
            SelectionSummaryText.Text = "Selected for target: " +
                result.Selection.Count(DifferenceKind.OnlySource, result.Count(DifferenceKind.OnlySource)).ToString("N0") + " inserts, " +
                result.Selection.Count(DifferenceKind.Different, result.Count(DifferenceKind.Different)).ToString("N0") + " updates, " +
                result.Selection.Count(DifferenceKind.OnlyTarget, result.Count(DifferenceKind.OnlyTarget)).ToString("N0") + " deletes.";
            GenerateButton.IsEnabled = ExportScriptButton.IsEnabled = ApplyButton.IsEnabled = result.SelectedCount > 0;
        }

        private async void GenerateClick(object sender, RoutedEventArgs e)
        {
            await RunAsync(async token =>
            {
                var writer = new PreviewWriter(PreviewCharacters); var progress = Progress();
                await Task.Run(() => SynchronizationScript.Write(result, writer, token, progress), token);
                if (disposed) return;
                ScriptBox.Text = writer.ToString();
                ScriptNote.Text = writer.Truncated ? "Preview is limited to 500,000 characters. Use Save SQL for the complete script. Do not execute this truncated preview." :
                    "Complete script for " + result.Plan.Target.Server + " / " + result.Plan.Target.Database + " / " + result.Plan.Target.QualifiedName + ". Select and copy, or use Save SQL.";
                if (writer.Truncated) ScriptBox.Text = "-- INCOMPLETE PREVIEW - USE SAVE SQL FOR THE EXECUTABLE SCRIPT\nTHROW 51010, 'This is an incomplete preview. Export the full script.', 1;\n" + ScriptBox.Text;
                ScriptTab.IsEnabled = true; MainTabs.SelectedItem = ScriptTab; StatusText.Text = "Synchronization script generated.";
            }, "Generating synchronization script...");
        }

        private async void ExportScriptClick(object sender, RoutedEventArgs e)
        {
            var dialog = new SaveFileDialog { Filter = "SQL script (*.sql)|*.sql", FileName = "AxialDataCompare.sql" };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
            await RunAsync(async token =>
            {
                var progress = Progress();
                await Task.Run(() => WriteFile(dialog.FileName, writer => SynchronizationScript.Write(result, writer, token, progress), token), token);
                StatusText.Text = "Synchronization script saved.";
            }, "Saving synchronization script...");
        }

        private async void ExportCsvClick(object sender, RoutedEventArgs e)
        {
            var dialog = new SaveFileDialog { Filter = "CSV file (*.csv)|*.csv", FileName = "AxialDataCompare.csv" };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
            await RunAsync(async token =>
            {
                var progress = Progress();
                await Task.Run(() => WriteFile(dialog.FileName, writer => ComparisonCsv.Write(result, writer, token, progress), token), token);
                StatusText.Text = "Comparison exported. CSV contains every category and full values.";
            }, "Exporting comparison...");
        }

        private async void ApplyClick(object sender, RoutedEventArgs e)
        {
            if (result == null) return;
            var plan = result.Plan;
            string message = "Apply source values to this target?\n\n" + plan.Target.Server + " / " + plan.Target.Database + " / " + plan.Target.QualifiedName +
                "\n\nInserts: " + result.Selection.Count(DifferenceKind.OnlySource, result.Count(DifferenceKind.OnlySource)).ToString("N0") +
                "\nUpdates: " + result.Selection.Count(DifferenceKind.Different, result.Count(DifferenceKind.Different)).ToString("N0") +
                "\nDeletes: " + result.Selection.Count(DifferenceKind.OnlyTarget, result.Count(DifferenceKind.OnlyTarget)).ToString("N0") +
                "\n\nChanges run in one transaction. Constraints and triggers stay enabled. A conflict stops the operation. Use Preview script first if you need to review the SQL.";
            if (MessageBox.Show(Window.GetWindow(this), message, "Apply selected rows", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            await RunAsync(async token =>
            {
                var progress = Progress(); string connection = TargetEndpoint.ConnectionString;
                try
                {
                    long count = await Task.Run(() => SqlSynchronizer.Apply(connection, result, token, progress), token);
                    if (!disposed) StatusText.Text = count.ToString("N0") + " changes committed. Run Compare again to verify the target.";
                }
                finally
                {
                    // A cancellation or connection loss may leave the outcome uncertain. Never reuse the old snapshot.
                    string status = StatusText.Text; InvalidateResult();
                    if (!disposed) { MainTabs.SelectedIndex = 0; StatusText.Text = status; }
                }
            }, "Applying selected rows...");
        }

        private static void WriteFile(string path, Action<TextWriter> write, CancellationToken token)
        {
            string temporary = Path.Combine(Path.GetDirectoryName(path), ".axial-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var writer = new StreamWriter(temporary, false, new UTF8Encoding(true))) write(writer);
                token.ThrowIfCancellationRequested();
                if (File.Exists(path)) File.Replace(temporary, path, null); else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        private static string CellDisplay(object[] row, int ordinal) => row == null ? "<no row>" : row[ordinal] is string text && text.Length == 0 ? "<empty string>" : ValueCodec.Display(row[ordinal]);
        private static string EndpointLabel(TableSchema table) => table.Server + " / " + table.Database + " / " + table.QualifiedName;
        private static string KindLabel(DifferenceKind kind) => kind == DifferenceKind.OnlySource ? "Source only (insert)" :
            kind == DifferenceKind.OnlyTarget ? "Target only (delete)" : kind == DifferenceKind.Different ? "Different (update)" : "Identical";

        public void Dispose()
        {
            if (disposed) return;
            disposed = true; operation?.Cancel();
            SourceEndpoint.EndpointChanged -= EndpointChanged; TargetEndpoint.EndpointChanged -= EndpointChanged;
            SourceEndpoint.Dispose(); TargetEndpoint.Dispose();
            foreach (var mapping in mappings) mapping.PropertyChanged -= MappingChanged;
            theme.Dispose();
            if (operation == null) { result?.Dispose(); result = null; }
        }

        public sealed class KeyChoice { public string Label { get; set; } public TableKey Key { get; set; } }
        public sealed class KindChoice { public string Label { get; set; } public DifferenceKind Kind { get; set; } }
        public sealed class ColumnView
        {
            public string Name { get; set; } public string Source { get; set; } public string Target { get; set; } public bool Changed { get; set; }
            public object SourceValue { get; set; } public object TargetValue { get; set; } public bool HasSource { get; set; } public bool HasTarget { get; set; }
        }
        public sealed class RowView : INotifyPropertyChanged
        {
            private readonly ComparisonResult result;
            private readonly Action selectionChanged;
            public DifferenceKind Kind { get; }
            public long Index { get; }
            public RowView(ComparisonResult result, DifferenceRow row, Action selectionChanged)
            {
                this.result = result; this.selectionChanged = selectionChanged; Kind = row.Kind; Index = row.Index;
                Key = string.Join("; ", result.Plan.KeyOrdinals.Select(i => result.Plan.Columns[i].Source.Name + "=" + ValueCodec.Display((row.Source ?? row.Target)[i], 200)));
                Changes = row.Kind == DifferenceKind.Different ? string.Join(", ", result.Plan.Columns.Where((m, i) => row.Changed[i]).Select(m => m.Source.Name)) : KindLabel(row.Kind);
                SourceSummary = Summary(row.Source); TargetSummary = Summary(row.Target);
                // Retain only display strings for this page; full row values are loaded on selection.
            }
            public bool CanSelect => Kind != DifferenceKind.Identical;
            public bool IsSelected
            {
                get => result.Selection.IsSelected(Kind, Index);
                set { result.Selection.Set(Kind, Index, value); PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsSelected))); selectionChanged(); }
            }
            public string Key { get; }
            public string Changes { get; }
            public string SourceSummary { get; }
            public string TargetSummary { get; }
            private string Summary(object[] values) => values == null ? "<no row>" : string.Join(" | ", values.Take(3).Select(v => ValueCodec.Display(v, 120)));
            public event PropertyChangedEventHandler PropertyChanged;
        }
        private sealed class PreviewWriter : TextWriter
        {
            private readonly StringBuilder text = new StringBuilder(); private readonly int limit;
            public bool Truncated { get; private set; }
            public override Encoding Encoding => Encoding.UTF8;
            public PreviewWriter(int limit) { this.limit = limit; }
            public override void Write(char value) { if (text.Length < limit) text.Append(value); else Truncated = true; }
            public override void Write(string value)
            {
                if (value == null) return;
                int count = Math.Min(value.Length, limit - text.Length);
                text.Append(value, 0, count); if (count < value.Length) Truncated = true;
            }
            public override string ToString() => text.ToString();
        }
    }
}
