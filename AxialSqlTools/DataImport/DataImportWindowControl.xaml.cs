using DocumentFormat.OpenXml.Packaging;
using Microsoft.Data.SqlClient;
using Microsoft.Win32;
using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;

namespace AxialSqlTools
{
    public partial class DataImportWindowControl : UserControl, IDisposable
    {
        private readonly ToolWindowThemeController theme;
        private ScriptFactoryAccess.ConnectionInfo target;
        private ExcelImport.WorksheetData snapshot;
        private TransferPreview preview;
        private CancellationTokenSource operation;
        private bool disposed;

        public DataImportWindowControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            UpdateState();
        }

        private void UpdateState()
        {
            if (!IsInitialized || disposed) return;
            bool busy = operation != null;
            bool schema = Mode.SelectedIndex == (int)TransferMode.SchemaOnly;
            bool replace = Mode.SelectedIndex == (int)TransferMode.Replace;
            TargetSummary.Text = (Mode.SelectedItem as ComboBoxItem)?.Content + "   |   " +
                (target?.DisplayName ?? "Choose a SQL Server database") + "   /   " +
                (string.IsNullOrWhiteSpace(TableName.Text) ? "Choose a table" : TableName.Text.Trim());
            TargetSummary.SetResourceReference(ForegroundProperty, replace ? "AxialThemeStatusWarningBrush" : "AxialThemeForegroundBrush");
            Setup.IsEnabled = !busy;
            PreviewButton.Visibility = ImportButton.Visibility = busy ? Visibility.Collapsed : Visibility.Visible;
            Busy.Visibility = CancelButton.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            CancelButton.IsEnabled = busy;
            PreviewButton.IsEnabled = Sheet.SelectedItem != null;
            ImportButton.IsEnabled = snapshot != null && target != null && !string.IsNullOrWhiteSpace(TableName.Text) &&
                (schema || snapshot.Table.Rows.Count > 0);
            ImportButton.Content = replace ? "Replace rows..." : schema ? "Create table" : "Import";
            ImportButton.SetResourceReference(StyleProperty, replace ? "AxialDangerButtonStyle" : "AxialPrimaryButtonStyle");
            CreateMissing.Visibility = schema ? Visibility.Collapsed : Visibility.Visible;
            Hint.SetResourceReference(ForegroundProperty, replace ? "AxialThemeStatusWarningBrush" : "AxialThemeForegroundBrush");
            Hint.Text = replace ? "Replace every destination row in a transaction. The worksheet must contain data." :
                schema ? "Create a new table with the inferred types. Existing tables are never modified." :
                "Append rows to the selected table. Existing rows are preserved.";
        }

        private void ClearPreview()
        {
            Tabs.SelectedIndex = 0;
            SampleTab.IsEnabled = MapTab.IsEnabled = false;
            Sample.ItemsSource = Mappings.ItemsSource = null;
            preview = null;
            snapshot?.Table.Dispose();
            snapshot = null;
            UpdateState();
        }

        private void InputChanged(object sender, RoutedEventArgs e)
        {
            if (!IsInitialized) return;
            ClearPreview();
            Status.Text = "Preview the selected worksheet before importing.";
        }

        private void SampleColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            if (preview?.Sample.Columns.Contains(e.PropertyName) == true)
                e.Column.Header = preview.Sample.Columns[e.PropertyName].Caption;
        }

        private void TableChanged(object sender, RoutedEventArgs e)
        {
            if (!IsInitialized) return;
            if (Mode.SelectedIndex == (int)TransferMode.Replace) Mode.SelectedIndex = 0;
            UpdateState();
        }
        private void ModeChanged(object sender, RoutedEventArgs e) => UpdateState();

        private async Task RunAsync(Func<CancellationToken, IProgress<string>, Task> work)
        {
            if (disposed || operation != null) return;
            using (var running = new CancellationTokenSource())
            {
                operation = running;
                UpdateState();
                IProgress<string> progress = new Progress<string>(message =>
                {
                    if (!disposed && operation == running && !running.IsCancellationRequested) Status.Text = message;
                });
                try { await work(running.Token, progress); }
                catch (OperationCanceledException) { Status.Text = "Operation cancelled."; }
                catch (Exception ex) { Status.Text = ex.Message; }
                finally
                {
                    operation = null;
                    if (disposed) snapshot?.Table.Dispose();
                    else UpdateState();
                }
            }
        }

        private async void BrowseClick(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog { Filter = "Excel workbook (*.xlsx)|*.xlsx|All files (*.*)|*.*", CheckFileExists = true };
            if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
            string path = dialog.FileName;
            await RunAsync(async (token, progress) =>
            {
                ClearPreview();
                Sheet.ItemsSource = null;
                Workbook.Text = path;
                TableName.Text = "dbo.[" + Path.GetFileNameWithoutExtension(path).Replace("]", "]]") + "]";
                Mode.SelectedIndex = 0;
                Status.Text = "Reading worksheets...";
                string[] sheets = await Task.Run(() =>
                {
                    using (var file = SpreadsheetDocument.Open(path, false))
                    {
                        var part = file.WorkbookPart;
                        var all = part?.Workbook?.Sheets;
                        if (all == null) throw new InvalidOperationException("The workbook has no worksheets.");
                        return all.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>()
                            .Where(s => s.Id != null && part.GetPartById(s.Id.Value) is WorksheetPart)
                            .Select(s => s.Name.Value).ToArray();
                    }
                }, token);
                token.ThrowIfCancellationRequested();
                if (sheets.Length == 0) throw new InvalidOperationException("The workbook has no worksheets.");
                Sheet.ItemsSource = sheets;
                Sheet.SelectedIndex = 0;
                Status.Text = "Choose a worksheet and select Preview.";
            });
        }

        private async void PreviewClick(object sender, RoutedEventArgs e)
        {
            string path = Workbook.Text;
            string sheet = Sheet.SelectedItem as string;
            bool headers = Headers.IsChecked == true;
            await RunAsync(async (token, progress) =>
            {
                ClearPreview();
                Status.Text = "Reading worksheet and inferring SQL types...";
                var data = await Task.Run(() => ExcelImport.ReadWorksheet(path, sheet, headers), token);
                try
                {
                    token.ThrowIfCancellationRequested();
                    using (var reader = data.Table.CreateDataReader())
                        preview = await TransferEngine.PreviewAsync(reader, TransferProvider.SqlServer, token);
                    for (int i = 0; i < data.Columns.Count; i++) preview.Columns[i].CreateType = data.Columns[i].SqlType;
                    snapshot = data;
                }
                catch { data.Table.Dispose(); throw; }
                Sample.ItemsSource = preview.Sample.DefaultView;
                Mappings.ItemsSource = preview.Columns;
                SampleTab.IsEnabled = MapTab.IsEnabled = true;
                Tabs.SelectedItem = SampleTab;
                Status.Text = $"{data.WorksheetName}  /  {data.Table.Rows.Count:N0} rows  /  {data.Columns.Count:N0} columns. Review mappings and select a target.";
            });
        }

        private void SelectClick(object sender, RoutedEventArgs e)
        {
            try
            {
                target = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer();
                Destination.Text = target?.DisplayName ?? "Choose a SQL Server database";
                Mode.SelectedIndex = 0;
                Status.Text = target == null ? "Select a database in Object Explorer." : "Target set to " + target.DisplayName;
            }
            catch (Exception ex) { target = null; Destination.Text = "Choose a SQL Server database"; Status.Text = ex.Message; }
            UpdateState();
        }

        private async void ImportClick(object sender, RoutedEventArgs e)
        {
            Mappings.CommitEdit(DataGridEditingUnit.Cell, true);
            Mappings.CommitEdit(DataGridEditingUnit.Row, true);
            await RunAsync(async (token, progress) =>
            {
                var destination = new TransferTarget
                {
                    Provider = TransferProvider.SqlServer, ConnectionString = target.FullConnectionString, Label = target.DisplayName,
                    Mode = (TransferMode)Mode.SelectedIndex, CreateMissing = CreateMissing.IsChecked == true, Options = SqlBulkCopyOptions.TableLock
                };
                destination.SetTable(TableName.Text);
                TransferEngine.ValidateMapping(destination, preview.Columns);
                bool replace = destination.Mode == TransferMode.Replace;
                bool schema = destination.Mode == TransferMode.SchemaOnly;
                string message = schema ? "Create a new table without copying rows?" : replace ?
                    $"Truncate the destination, reset identity values and import {snapshot.Table.Rows.Count:N0} worksheet rows?" :
                    $"Append {snapshot.Table.Rows.Count:N0} worksheet rows?";
                if (MessageBox.Show(Window.GetWindow(this), message + "\n\n" + Path.GetFileName(Workbook.Text) + " / " + snapshot.WorksheetName +
                    "\n" + destination.Display, "Confirm import", MessageBoxButton.YesNo, replace ? MessageBoxImage.Warning : MessageBoxImage.Question,
                    MessageBoxResult.No) != MessageBoxResult.Yes) return;
                using (var reader = snapshot.Table.CreateDataReader())
                {
                    long count = await Task.Run(() => TransferEngine.WriteAsync(destination, reader, preview.Columns, progress, token), token);
                    Status.Text = (schema ? "Created " : $"Imported {count:N0} rows into ") + destination.Display + ".";
                }
            });
        }

        private void ResetClick(object sender, RoutedEventArgs e)
        {
            ClearPreview();
            Sheet.ItemsSource = null;
            target = null;
            Workbook.Clear();
            TableName.Clear();
            Destination.Text = "Choose a SQL Server database";
            Headers.IsChecked = CreateMissing.IsChecked = true;
            Mode.SelectedIndex = 0;
            Status.Text = "Choose an Excel workbook.";
            UpdateState();
        }

        private void CancelClick(object sender, RoutedEventArgs e)
        {
            CancelButton.IsEnabled = false;
            Status.Text = "Cancelling after the current read...";
            operation?.Cancel();
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            operation?.Cancel();
            if (operation == null) snapshot?.Table.Dispose();
            theme.Dispose();
        }
    }
}
