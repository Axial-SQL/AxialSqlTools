using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Windows;

namespace AxialSqlTools
{
    public partial class GoogleSheetsExportSuccessDialog : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController theme;
        private CancellationTokenSource uploading;

        internal GoogleSheetsExportSuccessDialog(List<DataTable> tables, SettingsManager.GoogleSheetsSettings settings, bool invertSource)
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            Destination.Visibility = Visibility.Collapsed;
            Summary.Text = "Exporting to Google Sheets...";
            Status.Text = $"{tables.Count:N0} result sets  |  {tables.Sum(t => (long)t.Rows.Count):N0} rows";
            // Start immediately while the active query still belongs to the originating editor.
            Upload(tables, settings, invertSource);
        }

        private async void Upload(List<DataTable> tables, SettingsManager.GoogleSheetsSettings settings, bool invertSource)
        {
            using (var request = new CancellationTokenSource())
            {
                uploading = request;
                try
                {
                    var sheet = await GoogleSheetsExport.ExportToNewSpreadsheetAsync(tables, settings, invertSource, request.Token);
                    Summary.Text = "Export complete";
                    Status.Text = sheet.SpreadsheetTitle;
                    if (Uri.TryCreate(sheet.SpreadsheetUrl, UriKind.Absolute, out var link) && link.Scheme == Uri.UriSchemeHttps)
                    {
                        Destination.Text = link.AbsoluteUri;
                        OpenResult.Visibility = CopyResult.Visibility = Destination.Visibility = Visibility.Visible;
                    }
                }
                catch (OperationCanceledException) when (request.IsCancellationRequested)
                {
                    Summary.Text = "Upload canceled";
                    Status.Text = "Google Sheets may contain a partially uploaded spreadsheet.";
                }
                catch (Exception ex) { Summary.Text = "Export failed"; Status.Text = ex.Message; }
                finally
                {
                    uploading = null;
                    Progress.Visibility = Visibility.Collapsed;
                    CloseButton.Content = "Close";
                    CloseButton.IsEnabled = true;
                }
            }
        }

        private void OpenClick(object sender, RoutedEventArgs e)
        {
            try { Process.Start(new ProcessStartInfo(Destination.Text) { UseShellExecute = true }); }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private void CopyClick(object sender, RoutedEventArgs e)
        {
            try { Clipboard.SetText(Destination.Text); Status.Text = "Link copied."; }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private void CloseClick(object sender, RoutedEventArgs e) => Close();

        protected override void OnClosing(CancelEventArgs e)
        {
            base.OnClosing(e);
            if (uploading == null) return;
            e.Cancel = true;
            CloseButton.IsEnabled = false;
            Summary.Text = "Canceling...";
            uploading.Cancel();
        }
    }
}
