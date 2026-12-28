using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Windows;
using Saved = AxialSqlTools.SettingsManager.DataTransferSavedConnection;
using ProviderKind = AxialSqlTools.SettingsManager.DataTransferProvider;

namespace AxialSqlTools
{
    public partial class SavedConnectionManagerWindow : Microsoft.VisualStudio.PlatformUI.DialogWindow
    {
        private readonly ToolWindowThemeController theme;
        private List<Saved> entries;
        private Saved current;
        private bool updating, dirty;
        private CancellationTokenSource testing;

        public SavedConnectionManagerWindow()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            Closing += (s, e) => { if (!Discard()) e.Cancel = true; };
            Closed += (s, e) => { testing?.Cancel(); theme.Dispose(); };
            try
            {
                entries = SavedConnectionStore.Load();
                Refresh(entries.FirstOrDefault());
            }
            catch (Exception ex)
            {
                Editor.IsEnabled = SaveButton.IsEnabled = TestButton.IsEnabled = false;
                Status.Text = "Could not read saved connections. " + ex.Message;
            }
        }

        internal static List<Saved> Filter(IEnumerable<Saved> entries, string search)
        {
            string term = search.Trim();
            return entries.Where(item => (item.DisplayName + " " + item.Server + " " + item.Database)
                .IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0)
                .OrderBy(item => item.Name, StringComparer.CurrentCultureIgnoreCase).ToList();
        }

        private void Refresh(Saved entry)
        {
            updating = true;
            Search.Clear();
            Connections.ItemsSource = Filter(entries, "");
            Connections.SelectedItem = entry;
            updating = false;
            ShowEntry(entry);
        }

        private void ShowEntry(Saved entry)
        {
            updating = true;
            current = entry;
            DeleteButton.IsEnabled = entry != null;
            NameBox.Text = entry?.Name ?? "";
            Provider.SelectedIndex = entry?.Provider == ProviderKind.MySql ? 1 : 0;
            Server.Text = entry?.Server ?? "";
            Port.Text = entry?.Port.ToString() ?? "5432";
            Database.Text = entry?.Database ?? "";
            Username.Text = entry?.Username ?? "";
            Secret.Clear();
            Status.Text = entry == null ? "Enter the details of a new connection." : "Ready.";
            try { Secret.Password = entry?.Password ?? ""; }
            catch (Exception) { Status.Text = "The saved password cannot be decrypted. Enter it again before saving."; }
            dirty = updating = false;
            SaveButton.IsEnabled = false;
        }

        private void Changed(object sender, RoutedEventArgs e)
        {
            if (updating || !IsInitialized) return;
            dirty = SaveButton.IsEnabled = true;
            Status.Text = "Unsaved changes.";
        }

        private void ProviderChanged(object sender, RoutedEventArgs e)
        {
            if (updating || !IsInitialized) return;
            if (Port.Text == "5432" || Port.Text == "3306" || Port.Text.Length == 0)
                Port.Text = Provider.SelectedIndex == 1 ? "3306" : "5432";
            Changed(sender, e);
        }

        private bool Discard() => !dirty || MessageBox.Show(this, "Discard unsaved changes?", "Saved connections",
            MessageBoxButton.YesNo, MessageBoxImage.Question, MessageBoxResult.No) == MessageBoxResult.Yes;

        private void SearchChanged(object sender, RoutedEventArgs e)
        {
            if (updating || entries == null) return;
            updating = true;
            Connections.ItemsSource = Filter(entries, Search.Text);
            Connections.SelectedItem = current;
            updating = false;
            if (!dirty) Status.Text = $"{Connections.Items.Count} matches.";
        }

        private void Selected(object sender, RoutedEventArgs e)
        {
            if (updating || !(Connections.SelectedItem is Saved entry) || current == entry) return;
            if (Discard()) ShowEntry(entry);
            else
            {
                updating = true;
                Connections.SelectedItem = current;
                updating = false;
            }
        }

        private void NewClick(object sender, RoutedEventArgs e)
        {
            if (!Discard()) return;
            Refresh(null);
            NameBox.Focus();
        }

        private bool Persist(List<Saved> changed)
        {
            if (!SettingsManager.SaveDataTransferSavedConnections(changed))
            {
                Status.Text = SettingsManager.LastSaveError ?? "Could not save connections.";
                return false;
            }
            entries = changed;
            return true;
        }

        private void DeleteClick(object sender, RoutedEventArgs e)
        {
            if (current == null || MessageBox.Show(this, "Delete '" + current.Name + "' and any unsaved edits?",
                "Delete saved connection", MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            if (Persist(entries.Where(item => item != current).ToList())) Refresh(entries.FirstOrDefault());
        }

        private TransferProvider SelectedProvider => Provider.SelectedIndex == 1 ? TransferProvider.MySql : TransferProvider.PostgreSql;
        private string ConnectionString() => TransferEngine.ExternalConnection(SelectedProvider, Server.Text, Port.Text,
            Database.Text, Username.Text, Secret.Password);

        private void SaveClick(object sender, RoutedEventArgs e)
        {
            try
            {
                string name = NameBox.Text.Trim();
                if (name.Length == 0) throw new InvalidOperationException("Enter a connection name.");
                ConnectionString();
                var provider = Provider.SelectedIndex == 1 ? ProviderKind.MySql : ProviderKind.PostgreSql;
                if (entries.Any(item => item != current && item.Provider == provider && string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("Choose a unique connection name for this provider.");
                var saved = new Saved
                {
                    Name = name, Provider = provider, Server = Server.Text.Trim(), Port = int.Parse(Port.Text),
                    Database = Database.Text.Trim(), Username = Username.Text.Trim(), Password = Secret.Password
                };
                if (!Persist(entries.Where(item => item != current).Concat(new[] { saved }).ToList())) return;
                Refresh(saved);
                Status.Text = "Saved " + name + ".";
            }
            catch (Exception ex) { Status.Text = ex.Message; }
        }

        private async void TestClick(object sender, RoutedEventArgs e)
        {
            if (testing != null) { testing.Cancel(); TestButton.IsEnabled = false; return; }
            testing = new CancellationTokenSource();
            try
            {
                Editor.IsEnabled = SaveButton.IsEnabled = false;
                TestButton.Content = "Cancel test";
                Status.Text = "Testing connection...";
                using (var db = TransferEngine.Connect(SelectedProvider, ConnectionString())) await db.OpenAsync(testing.Token);
                Status.Text = dirty ? "Connection succeeded. Save to keep your changes." : "Connection succeeded.";
            }
            catch (OperationCanceledException) { Status.Text = "Test cancelled."; }
            catch (Exception ex) { Status.Text = ex.Message; }
            finally
            {
                testing.Dispose();
                testing = null;
                Editor.IsEnabled = TestButton.IsEnabled = true;
                TestButton.Content = "Test connection";
                SaveButton.IsEnabled = dirty;
            }
        }

        private void CloseClick(object sender, RoutedEventArgs e) => Close();
    }
}
