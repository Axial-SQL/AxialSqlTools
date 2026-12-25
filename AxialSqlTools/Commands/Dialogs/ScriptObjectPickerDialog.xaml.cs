using System.Collections.Generic;
using System.Linq;
using System.Windows;

namespace AxialSqlTools
{
    public partial class ScriptObjectPickerDialog : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController themeController;
        public ScriptObjectSelectionItem SelectedObject { get; set; }

        public ScriptObjectPickerDialog(IEnumerable<ScriptObjectSelectionItem> matches, string action = "script")
        {
            InitializeComponent();
            themeController = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));

            HeaderTextBlock.Text = "Select the object to " + action + ".";
            ObjectsListBox.ItemsSource = matches.ToList();
            ObjectsListBox.Items.Filter = item => ((ScriptObjectSelectionItem)item).DisplayName
                .IndexOf(Filter.Text.Trim(), System.StringComparison.OrdinalIgnoreCase) >= 0;
            Loaded += (s, e) => Filter.Focus();
        }

        private void FilterChanged(object sender, System.Windows.Controls.TextChangedEventArgs e)
        {
            ObjectsListBox?.Items.Refresh();
        }

        private void SelectionChangedHandler(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (SelectButton != null) SelectButton.IsEnabled = ObjectsListBox.SelectedItem != null;
        }

        private void AcceptItem(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            if (e.ChangedButton != System.Windows.Input.MouseButton.Left) return;
            ObjectsListBox.SelectedItem = ((System.Windows.Controls.ListBoxItem)sender).Content;
            SelectButton_Click(sender, e);
        }

        private void SelectButton_Click(object sender, RoutedEventArgs e)
        {
            if (!(ObjectsListBox.SelectedItem is ScriptObjectSelectionItem selected)) return;
            SelectedObject = selected;
            DialogResult = true;
        }

        private void CancelButton_Click(object sender, RoutedEventArgs e)
        {
            DialogResult = false;
        }
    }
}
