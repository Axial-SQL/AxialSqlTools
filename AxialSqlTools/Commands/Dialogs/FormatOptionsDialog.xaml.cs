using System;
using System.Windows;

namespace AxialSqlTools
{
    public partial class FormatOptionsDialog : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController themeController;
        public SettingsManager.TSqlCodeFormatSettings Settings { get; private set; }

        internal FormatOptionsDialog(SettingsManager.TSqlCodeFormatSettings initial, string source, bool selection, object buffer)
        {
            InitializeComponent();
            themeController = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            Width = Math.Min(Width, Math.Max(MinWidth, SystemParameters.WorkArea.Width - 40));
            Height = Math.Min(Height, Math.Max(MinHeight, SystemParameters.WorkArea.Height - 40));
            ScopeText.Text = (selection ? "Selected SQL" : "Entire query") + " only. Change defaults in Settings > Code Format.";
            Formatter.LoadOptions(initial, source, buffer);
        }

        private void Ok_Click(object sender, RoutedEventArgs e)
        {
            Settings = Formatter.ReadOptions();
            DialogResult = true;
        }
    }
}
