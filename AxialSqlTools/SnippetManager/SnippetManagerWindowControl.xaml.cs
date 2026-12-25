using System;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace AxialSqlTools
{
    public partial class SnippetManagerWindowControl : UserControl
    {
        private readonly ToolWindowThemeController themeController;
        private readonly SnippetManagerViewModel model = new SnippetManagerViewModel();
        private SettingsManager.SnippetSettings settings;
        private SnippetItem Selected => Snippets.SelectedItem as SnippetItem;
        private bool Dirty => model.Changed(Prefix.Text, Description.Text, Body.Text);
        private bool SettingsDirty => Enabled.IsChecked != settings.useSnippets || Marker.Text != settings.cursorMarker
            || TriggerKey.SelectedValue as string != settings.replaceKey.ToString();

        public SnippetManagerWindowControl()
        {
            InitializeComponent();
            themeController = new ToolWindowThemeController(this, () =>
            {
                ToolWindowThemeResources.ApplySharedTheme(this);
                SqlEditorSupport.ApplyTheme(Body, this, true);
            });
            LoadOptions();
            IsKeyboardFocusWithinChanged += (sender, args) =>
            {
                if (IsKeyboardFocusWithin && !SettingsDirty) LoadOptions();
            };
            RefreshList();
        }

        private void LoadOptions()
        {
            settings = SettingsManager.GetSnippetSettings();
            Enabled.IsChecked = settings.useSnippets;
            TriggerKey.SelectedValue = settings.replaceKey.ToString();
            Marker.Text = settings.cursorMarker;
            InsertMarker.IsEnabled = !string.IsNullOrEmpty(settings.cursorMarker);
            Summary.Text = settings.useSnippets ? "Enabled  ·  " + (TriggerKey.SelectedItem as ComboBoxItem)?.Content : "Disabled";
        }

        private void ToggleSettings(object sender, RoutedEventArgs e)
        {
            Options.Visibility = Options.Visibility == Visibility.Visible ? Visibility.Collapsed : Visibility.Visible;
        }

        private void SaveSettings(object sender, RoutedEventArgs e) => TrySaveSettings();

        private bool TrySaveSettings()
        {
            if (!Enum.TryParse(TriggerKey.SelectedValue as string, out SettingsManager.SnippetReplaceKey key))
            {
                Status.Text = "Select a trigger key.";
                return false;
            }
            // Settings also edits the trigger and enabled state. Merge only local changes.
            var changed = SettingsManager.GetSnippetSettings();
            if (Enabled.IsChecked != settings.useSnippets) changed.useSnippets = Enabled.IsChecked == true;
            if (key != settings.replaceKey) changed.replaceKey = key;
            if (Marker.Text != settings.cursorMarker) changed.cursorMarker = Marker.Text;
            if (!SettingsManager.SaveSnippetSettings(changed))
            {
                Status.Text = SettingsManager.LastSaveError ?? "Could not save snippet settings.";
                return false;
            }
            LoadOptions();
            Options.Visibility = Visibility.Collapsed;
            Status.Text = "Settings saved.";
            return true;
        }

        private void RefreshList(string id = null)
        {
            var visible = model.Filter(Filter.Text.Trim());
            Snippets.ItemsSource = visible;
            Snippets.SelectedItem = visible.FirstOrDefault(s => s.Id == id) ?? visible.FirstOrDefault();
            if (Selected != null) Snippets.ScrollIntoView(Selected);
            Count.Text = $"{visible.Count} of {model.Count} snippets";
            if (model.Conflicts > 0) Count.Text += $"  ·  {model.Conflicts} duplicate prefixes";
            Display(Selected);
        }

        private void Search(object sender, TextChangedEventArgs e)
        {
            if (IsInitialized && !model.Editing) RefreshList(Selected?.Id);
        }

        private void ClearFilter(object sender, RoutedEventArgs e) => Filter.Clear();

        private void Reload(object sender, RoutedEventArgs e)
        {
            model.Reload();
            RefreshList(Selected?.Id);
        }

        private void SelectSnippet(object sender, SelectionChangedEventArgs e)
        {
            if (!model.Editing) Display(Selected);
        }

        private void Display(SnippetItem item)
        {
            Prefix.Text = item?.Prefix ?? "";
            Description.Text = item?.Description ?? "";
            Body.Text = item?.Body ?? "";
            Body.Document.UndoStack.ClearAll();
            Body.ScrollToHome();
            Prefix.IsReadOnly = Description.IsReadOnly = Body.IsReadOnly = !model.Editing;
            Actions.IsEnabled = Library.IsEnabled = !model.Editing;
            Insertions.Visibility = SaveBar.Visibility = model.Editing ? Visibility.Visible : Visibility.Collapsed;
            Add.IsEnabled = Import.IsEnabled = SnippetService.LoadError == null;
            Edit.IsEnabled = Duplicate.IsEnabled = Remove.IsEnabled = Selected != null && Add.IsEnabled;
            Status.Text = SnippetService.LoadError ?? (item == null ? "No matching snippets. Clear the filter or create a snippet." : "");
            DraftChanged(null, EventArgs.Empty);
        }

        private void Begin(SnippetItem item, bool duplicate = false)
        {
            if (model.Editing || SnippetService.LoadError != null) return;
            Display(model.Begin(item, duplicate));
            if (item != null && !duplicate) Body.Focus();
            else { Prefix.Focus(); Prefix.SelectAll(); }
        }

        private void DoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (Selected != null && e.OriginalSource is DependencyObject source &&
                ItemsControl.ContainerFromElement(Snippets, source) is DataGridRow) Begin(Selected);
        }

        private void NewSnippet(object sender, RoutedEventArgs e) => Begin(null);
        private void EditSnippet(object sender, RoutedEventArgs e) => Begin(Selected);
        private void DuplicateSnippet(object sender, RoutedEventArgs e) => Begin(Selected, true);

        private void Insert(object sender, RoutedEventArgs e)
        {
            string value = sender == InsertMarker ? settings.cursorMarker : ((Button)sender).Content.ToString();
            int start = Body.SelectionStart;
            Body.SelectedText = value;
            Body.Select(start + value.Length, 0);
            Body.Focus();
        }

        private void DraftChanged(object sender, EventArgs e)
        {
            if (!model.Editing) return;
            string error = model.Validate(Prefix.Text, Body.Text);
            Status.Text = error ?? (Dirty ? "Unsaved changes" : "Editing");
            Save.IsEnabled = error == null;
        }

        private void SaveSnippet(object sender, RoutedEventArgs e) => TrySave();

        private bool TrySave()
        {
            try
            {
                var saved = model.Save(Prefix.Text, Description.Text, Body.Text);
                if (!model.Filter(Filter.Text.Trim()).Any(i => i.Id == saved.Id)) Filter.Clear();
                RefreshList(saved.Id);
                Status.Text = $"Saved '{saved.Prefix}'.";
                return true;
            }
            catch (Exception ex)
            {
                Status.Text = "Snippet not saved. " + ex.Message;
                return false;
            }
        }

        private void Shortcut(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.S && Keyboard.Modifiers == ModifierKeys.Control && model.Editing)
            {
                e.Handled = true;
                TrySave();
            }
            else if (e.Key == Key.F && Keyboard.Modifiers == ModifierKeys.Control && !model.Editing)
            {
                e.Handled = true;
                Filter.Focus();
                Filter.SelectAll();
            }
        }

        private void Cancel(object sender, RoutedEventArgs e)
        {
            if (!Dirty || MessageBox.Show("Discard your snippet changes?", "Snippet Manager", MessageBoxButton.YesNo,
                MessageBoxImage.Question, MessageBoxResult.No) == MessageBoxResult.Yes) Discard();
        }

        private void Discard()
        {
            model.Finish();
            Display(Selected);
        }

        internal bool CanClose()
        {
            if (Dirty)
            {
                var choice = MessageBox.Show("Save your snippet before closing?", "Snippet Manager",
                    MessageBoxButton.YesNoCancel, MessageBoxImage.Question, MessageBoxResult.Cancel);
                if (choice == MessageBoxResult.Cancel || (choice == MessageBoxResult.Yes && !TrySave())) return false;
            }
            if (SettingsDirty)
            {
                var choice = MessageBox.Show("Save changes to snippet settings?", "Snippet Manager",
                    MessageBoxButton.YesNoCancel, MessageBoxImage.Question, MessageBoxResult.Cancel);
                if (choice == MessageBoxResult.Cancel || (choice == MessageBoxResult.Yes && !TrySaveSettings())) return false;
                if (choice == MessageBoxResult.No) LoadOptions();
            }
            if (model.Editing) Discard();
            return true;
        }

        private void DeleteSnippet(object sender, RoutedEventArgs e)
        {
            if (Selected == null || MessageBox.Show($"Delete snippet '{Selected.Prefix}'?", "Snippet Manager",
                MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            try
            {
                SnippetService.DeleteSnippet(Selected.Id);
                model.Finish();
                RefreshList();
                Status.Text = "Snippet deleted.";
            }
            catch (Exception ex) { Status.Text = "Delete failed. " + ex.Message; }
        }

        private void ImportSnippets(object sender, RoutedEventArgs e)
        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog { Description = "Import .sql snippets", ShowNewFolderButton = false })
            {
                if (dialog.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;
                try
                {
                    int imported = SnippetService.ImportFromLegacyFolder(dialog.SelectedPath, out int skipped);
                    model.Finish();
                    RefreshList(Selected?.Id);
                    Status.Text = $"Imported {imported} snippets. Skipped {skipped} files with duplicate or invalid prefixes, empty SQL or size at least 1 MB.";
                }
                catch (Exception ex) { Status.Text = "Import failed. " + ex.Message; }
            }
        }
    }
}
