namespace AxialSqlTools
{
    using System;
    using System.Diagnostics;
    using System.Diagnostics.CodeAnalysis;
    using System.IO;
    using System.Reflection;
    using System.Windows;
    using System.Windows.Controls;
    using System.Windows.Navigation;

    /// <summary>
    /// Interaction logic for AboutWindowControl.
    /// </summary>
    public partial class AboutWindowControl : UserControl
    {

        private readonly string _logFolder;
        private readonly ToolWindowThemeController _themeController;
        /// <summary>
        /// Initializes a new instance of the <see cref="AboutWindowControl"/> class.
        /// </summary>
        public AboutWindowControl()
        {
            this.InitializeComponent();

            _themeController = new ToolWindowThemeController(this, ApplyThemeBrushResources);

            Version currentVersion = Assembly.GetExecutingAssembly().GetName().Version;
            string currentVersionString = currentVersion.ToString();

            string hostVersion = "unknown";
            try
            {
                using (var process = Process.GetCurrentProcess())
                    hostVersion = process.MainModule.FileVersionInfo.ProductVersion;
            }
            catch (Exception ex) when (ex is System.ComponentModel.Win32Exception || ex is InvalidOperationException)
            {
                // Some hosts restrict process module information.
            }
            TextBlock_CurrentVersion.Text = $"Extension {currentVersionString}   |   SSMS {hostVersion}   |   {IntPtr.Size * 8}-bit";

            _logFolder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "AxialSQL",
                        "AxialSQLToolsLog"
                );


        }

        private void ApplyThemeBrushResources()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
        }

        private void CopyDiagnostics(object sender, RoutedEventArgs e)
        {
            RunAction(() => Clipboard.SetText("Axial SQL Tools   |   " + TextBlock_CurrentVersion.Text), "Versions copied.");
        }

        private void Hyperlink_RequestNavigate(object sender, RequestNavigateEventArgs e)
        {
            e.Handled = true;
            RunAction(() => Process.Start(new ProcessStartInfo(e.Uri.AbsoluteUri) { UseShellExecute = true }));
        }

        private void HyperlinkLogFolder_Click(object sender, RoutedEventArgs e)
        {
            RunAction(() =>
            {
                Directory.CreateDirectory(_logFolder);
                Process.Start(new ProcessStartInfo(_logFolder) { UseShellExecute = true });
            });
        }

        private void RunAction(Action action, string message = "")
        {
            try
            {
                action();
                StatusText.Text = message;
            }
            catch (Exception ex) { StatusText.Text = ex.Message; }
        }
    }
}
