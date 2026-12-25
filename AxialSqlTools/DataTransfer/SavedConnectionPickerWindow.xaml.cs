using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using Saved = AxialSqlTools.SettingsManager.DataTransferSavedConnection;

namespace AxialSqlTools
{
    public partial class SavedConnectionPickerWindow : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController theme;
        private readonly List<Saved> entries;
        public Saved SelectedConnection { get; private set; }

        public SavedConnectionPickerWindow(IEnumerable<Saved> connections, string title)
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            Closed += (s, e) => theme.Dispose();
            Loaded += (s, e) => Search.Focus();
            HeaderTextBlock.Text = title;
            entries = connections.ToList();
            SearchChanged(null, null);
        }

        private void SearchChanged(object sender, RoutedEventArgs e)
        {
            if (entries == null) return;
            var results = SavedConnectionManagerWindow.Filter(entries, Search.Text);
            Connections.ItemsSource = results;
            Connections.SelectedIndex = results.Count == 1 ? 0 : -1;
            SelectButton.IsEnabled = Connections.SelectedItem != null;
            Status.Text = entries.Count == 0 ? "Add a connection in Saved connections." :
                results.Count == 0 ? "No matching connections." : $"{results.Count} matches";
        }

        private void Selected(object sender, RoutedEventArgs e) => SelectButton.IsEnabled = Connections.SelectedItem != null;
        private void RowDoubleClick(object sender, MouseButtonEventArgs e) => SelectClick(sender, e);

        private void SelectClick(object sender, RoutedEventArgs e)
        {
            if (!(Connections.SelectedItem is Saved selected)) return;
            SelectedConnection = selected;
            DialogResult = true;
        }
    }
}
