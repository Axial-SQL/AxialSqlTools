using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

namespace AxialSqlTools
{
    public partial class ExcelExportSuccessDialog : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController theme;
        private List<DataTable> tables;
        private readonly SettingsManager.ExcelExportSettings settings;
        private string sql;
        private CancellationTokenSource writing;

        internal ExcelExportSuccessDialog(string destination, List<DataTable> tables,
            SettingsManager.ExcelExportSettings settings, string sql)
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            this.tables = tables;
            this.settings = settings;
            this.sql = sql;
            Destination.Text = destination;
            Loaded += Start;
        }

        private async void Start(object sender, RoutedEventArgs e)
        {
            Loaded -= Start;
            await SaveAsync(Destination.Text, false);
        }

        private async Task SaveAsync(string path, bool csv)
        {
            using (var request = new CancellationTokenSource())
            {
                writing = request;
                CsvResult.Visibility = Visibility.Collapsed;
                Progress.Visibility = Visibility.Visible;
                CloseButton.Content = "Cancel";
                Destination.Text = path;
                Summary.Text = csv ? "Writing CSV results..." : "Writing workbook...";
                Status.Text = $"{tables.Count:N0} result sets  |  {tables.Sum(t => (long)t.Rows.Count):N0} rows";
                try
                {
                    await Task.Run(() => ExcelExport.WriteFile(tables, path, sql, settings, request.Token, csv), request.Token);
                    Summary.Text = "Export complete";
                    OpenResult.Content = csv ? "Open" : "Open in Excel";
                    OpenResult.Visibility = CopyResult.Visibility = Visibility.Visible;
                }
                catch (ExcelLimitException ex)
                {
                    Summary.Text = "Workbook exceeds Excel limits";
                    Status.Text = ex.Message + " CSV includes results only, without the source query.";
                    CsvResult.Content = tables.Count > 1 ? "Save CSV files in ZIP..." : "Save as CSV...";
                    CsvResult.Visibility = Visibility.Visible;
                }
                catch (OperationCanceledException) { Summary.Text = "Export canceled"; }
                catch (Exception ex) { Summary.Text = "Export failed"; Status.Text = ex.Message; }
                finally
                {
                    writing = null;
                    Progress.Visibility = Visibility.Collapsed;
                    CloseButton.Content = "Close";
                    CloseButton.IsEnabled = true;
                    if (CsvResult.Visibility != Visibility.Visible) { tables = null; sql = null; }
                }
            }
        }

        private async void CsvClick(object sender, RoutedEventArgs e)
        {
            bool zip = tables.Count > 1;
            var picker = new Microsoft.Win32.SaveFileDialog
            {
                FileName = Path.ChangeExtension(Destination.Text, zip ? ".zip" : ".csv"),
                Filter = zip ? "CSV archive (*.zip)|*.zip" : "CSV file (*.csv)|*.csv"
            };
            if (picker.ShowDialog(this) == true) await SaveAsync(picker.FileName, true);
        }

        private void OpenClick(object sender, RoutedEventArgs e)
        {
            try
            {
                if (!File.Exists(Destination.Text)) throw new FileNotFoundException("The exported file is no longer available.");
                Process.Start(new ProcessStartInfo(Destination.Text) { UseShellExecute = true });
                Close();
            }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private void CopyClick(object sender, RoutedEventArgs e)
        {
            try { Clipboard.SetText(Destination.Text); Status.Text = "Path copied."; }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private void CloseClick(object sender, RoutedEventArgs e) => Close();

        protected override void OnClosing(CancelEventArgs e)
        {
            base.OnClosing(e);
            if (writing == null) return;
            e.Cancel = true;
            CloseButton.IsEnabled = false;
            Summary.Text = "Canceling...";
            writing.Cancel();
        }
    }
}
