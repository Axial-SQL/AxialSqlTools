using Microsoft.Data.SqlClient;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Navigation;

namespace AxialSqlTools
{
    public partial class DataTransferWindowControl : UserControl, IDisposable
    {
        private readonly ToolWindowThemeController theme;
        private readonly Dictionary<int, string> queries = new Dictionary<int, string>();
        private ScriptFactoryAccess.ConnectionInfo sqlSource, sqlTarget;
        private TransferPreview preview;
        private CancellationTokenSource operation;
        private int lastRoute = -1;
        private bool disposed;

        public DataTransferWindowControl()
        {
            InitializeComponent();
            theme = new ToolWindowThemeController(this, () =>
            {
                ToolWindowThemeResources.ApplySharedTheme(this);
                SqlEditorSupport.ApplyTheme(Query, this, true);
            });
            SetRoute();
        }

        private TransferProvider SourceProvider => Route.SelectedIndex == 3 ? TransferProvider.PostgreSql :
            Route.SelectedIndex == 4 ? TransferProvider.MySql : TransferProvider.SqlServer;
        private TransferProvider TargetProvider => Route.SelectedIndex == 1 ? TransferProvider.PostgreSql :
            Route.SelectedIndex == 2 ? TransferProvider.MySql : TransferProvider.SqlServer;
        private TransferProvider ExternalProvider => SourceProvider == TransferProvider.SqlServer ? TargetProvider : SourceProvider;

        private void RouteChanged(object sender, SelectionChangedEventArgs e)
        {
            if (IsInitialized) SetRoute();
        }

        private void SetRoute()
        {
            if (lastRoute >= 0) queries[lastRoute] = Query.Text;
            lastRoute = Route.SelectedIndex;
            Query.Text = queries.TryGetValue(lastRoute, out string query) ? query : "";
            Query.Document.UndoStack.ClearAll();
            bool fromSql = SourceProvider == TransferProvider.SqlServer;
            bool toSql = TargetProvider == TransferProvider.SqlServer;
            SqlSourcePanel.Visibility = fromSql ? Visibility.Visible : Visibility.Collapsed;
            SqlTargetPanel.Visibility = SqlOptions.Visibility = toSql ? Visibility.Visible : Visibility.Collapsed;
            ExternalPanel.Visibility = fromSql && toSql ? Visibility.Collapsed : Visibility.Visible;
            Grid.SetRow(ExternalPanel, fromSql ? 3 : 1);
            ExternalHeading.Text = (fromSql ? "Target  /  " : "Source  /  ") +
                (ExternalProvider == TransferProvider.PostgreSql ? "PostgreSQL" : "MySQL");
            Password.Clear();
            Host.Clear();
            Database.Clear();
            Username.Clear();
            Port.Text = ExternalProvider == TransferProvider.PostgreSql ? "5432" : "3306";
            TableName.Clear();
            Mode.SelectedIndex = 0;
            AllowEncrypted.IsChecked = false;
            UpdateMode();
            InvalidatePreview();
        }

        private void ModeChanged(object sender, SelectionChangedEventArgs e)
        {
            if (IsInitialized) UpdateMode();
        }

        private void ResizeQuery(object sender, System.Windows.Controls.Primitives.DragDeltaEventArgs e)
        {
            Query.Height = Math.Max(Query.MinHeight, Query.Height + e.VerticalChange);
        }

        private void TableChanged(object sender, TextChangedEventArgs e)
        {
            if (!IsInitialized) return;
            if (Mode.SelectedIndex == (int)TransferMode.Replace) Mode.SelectedIndex = 0;
            UpdateTargetSummary();
        }

        private void UpdateTargetSummary()
        {
            string label = TargetProvider == TransferProvider.SqlServer ? sqlTarget?.DisplayName :
                string.IsNullOrWhiteSpace(Host.Text) ? null : Host.Text.Trim() + ":" + Port.Text.Trim() + " / " + Database.Text.Trim();
            string table = string.IsNullOrWhiteSpace(TableName.Text) ? "Choose a table" : TableName.Text.Trim();
            TargetSummary.Text = (Mode.SelectedItem as ComboBoxItem)?.Content + "   |   " +
                (label ?? "Choose a target database") + "   /   " + table;
            TargetSummary.SetResourceReference(ForegroundProperty, Mode.SelectedIndex == (int)TransferMode.Replace
                ? "AxialThemeStatusWarningBrush" : "AxialThemeForegroundBrush");
        }

        private void UpdateMode()
        {
            UpdateTargetSummary();
            bool schema = Mode.SelectedIndex == (int)TransferMode.SchemaOnly;
            bool replace = Mode.SelectedIndex == (int)TransferMode.Replace;
            CreateMissing.Visibility = schema ? Visibility.Collapsed : Visibility.Visible;
            SqlOptions.IsEnabled = !schema;
            RunButton.Content = schema ? "Create table" : replace ? "Replace rows..." : "Copy rows";
            RunButton.SetResourceReference(StyleProperty, replace ? "AxialDangerButtonStyle" : "AxialPrimaryButtonStyle");
            ModeHint.SetResourceReference(ForegroundProperty, replace ? "AxialThemeStatusWarningBrush" : "AxialThemeForegroundBrush");
            ModeHint.Text = schema ? "Create a new table with the mapped columns. Existing tables are left untouched." :
                replace ? "Preview first. Replaces all destination rows in one transaction. An empty result cancels replacement." :
                "Append to existing rows. Preview to change the default column names.";
            if (TargetProvider == TransferProvider.MySql && !schema)
                ModeHint.Text += " MySQL requires InnoDB and local_infile. A newly created table may remain empty if the copy fails.";
        }

        private void InputChanged(object sender, RoutedEventArgs e)
        {
            if (!IsInitialized) return;
            if (SourceProvider != TransferProvider.SqlServer) InvalidatePreview();
            else
            {
                Mode.SelectedIndex = 0;
                UpdateTargetSummary();
                Status.Text = "Target connection changed. Test it before copying.";
            }
        }

        private void QueryChanged(object sender, EventArgs e)
        {
            if (IsInitialized) InvalidatePreview();
        }

        private void InvalidatePreview()
        {
            preview = null;
            Tabs.SelectedIndex = 0;
            MapTab.IsEnabled = SampleTab.IsEnabled = false;
            Mappings.ItemsSource = Sample.ItemsSource = null;
            Status.Text = "Select the source, enter a query and choose the destination.";
        }

        private void SelectSource(object sender, RoutedEventArgs e) => SelectSql(true);
        private void SelectTarget(object sender, RoutedEventArgs e) => SelectSql(false);

        private void SelectSql(bool source)
        {
            try
            {
                var info = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer();
                if (info == null) throw new InvalidOperationException("Select a connected database in Object Explorer first.");
                if (source)
                {
                    sqlSource = info;
                    SqlSource.Text = info.DisplayName;
                    InvalidatePreview();
                }
                else
                {
                    sqlTarget = info;
                    SqlTarget.Text = info.DisplayName;
                    Mode.SelectedIndex = 0;
                }
                UpdateTargetSummary();
                Status.Text = (source ? "Source" : "Target") + " set to " + info.DisplayName;
            }
            catch (Exception ex)
            {
                if (source)
                {
                    sqlSource = null;
                    SqlSource.Text = "Choose a SQL Server database";
                    InvalidatePreview();
                }
                else
                {
                    sqlTarget = null;
                    SqlTarget.Text = "Choose a SQL Server database";
                    UpdateTargetSummary();
                }
                Status.Text = ex.Message;
            }
        }

        private void HelpClick(object sender, RequestNavigateEventArgs e) => ToolWindowNavigation.HandleRequestNavigate(e);

        private void ManageClick(object sender, RoutedEventArgs e)
        {
            new SavedConnectionManagerWindow { Owner = Window.GetWindow(this) }.ShowDialog();
        }

        private void PickClick(object sender, RoutedEventArgs e)
        {
            try
            {
                var provider = ExternalProvider == TransferProvider.MySql ?
                    SettingsManager.DataTransferProvider.MySql : SettingsManager.DataTransferProvider.PostgreSql;
                var picker = new SavedConnectionPickerWindow(SavedConnectionStore.Load().FindAll(entry => entry.Provider == provider),
                    ExternalProvider == TransferProvider.MySql ? "Choose a MySQL connection" : "Choose a PostgreSQL connection")
                    { Owner = Window.GetWindow(this) };
                if (picker.ShowDialog() != true) return;
                var c = picker.SelectedConnection;
                string secret = c.Password;
                Host.Text = c.Server;
                Port.Text = c.Port.ToString();
                Database.Text = c.Database;
                Username.Text = c.Username;
                Password.Password = secret ?? "";
                Mode.SelectedIndex = 0;
                Status.Text = "Loaded " + c.Name + ".";
            }
            catch (Exception ex) { Status.Text = "Could not load this connection. " + ex.Message; }
        }

        private string ExternalConnection(bool bulk = false) => TransferEngine.ExternalConnection(ExternalProvider,
            Host.Text, Port.Text, Database.Text, Username.Text, Password.Password, bulk);

        private TransferTarget ReadTarget()
        {
            var target = new TransferTarget
            {
                Provider = TargetProvider,
                Mode = (TransferMode)Mode.SelectedIndex,
                CreateMissing = CreateMissing.IsChecked == true
            };
            target.SetTable(TableName.Text);
            if (TargetProvider == TransferProvider.SqlServer)
            {
                if (sqlTarget == null) throw new InvalidOperationException("Choose the target database in Object Explorer.");
                target.ConnectionString = sqlTarget.FullConnectionString;
                target.Label = sqlTarget.DisplayName;
                if (KeepIdentity.IsChecked == true) target.Options |= SqlBulkCopyOptions.KeepIdentity;
                if (CheckConstraints.IsChecked == true) target.Options |= SqlBulkCopyOptions.CheckConstraints;
                if (TableLock.IsChecked == true) target.Options |= SqlBulkCopyOptions.TableLock;
                if (KeepNulls.IsChecked == true) target.Options |= SqlBulkCopyOptions.KeepNulls;
                if (FireTriggers.IsChecked == true) target.Options |= SqlBulkCopyOptions.FireTriggers;
                if (AllowEncrypted.IsChecked == true) target.Options |= SqlBulkCopyOptions.AllowEncryptedValueModifications;
            }
            else
            {
                target.ConnectionString = ExternalConnection(true);
                target.Label = Host.Text.Trim() + ":" + Port.Text.Trim() + " / " + Database.Text.Trim();
            }
            return target;
        }

        private async void PreviewClick(object sender, RoutedEventArgs e) => await ExecuteAsync(true, false);
        private async void RunClick(object sender, RoutedEventArgs e) => await ExecuteAsync(false, false);
        private async void TestClick(object sender, RoutedEventArgs e) => await ExecuteAsync(false, true);

        private async Task ExecuteAsync(bool sampleOnly, bool test)
        {
            if (disposed || operation != null) return;
            var watch = Stopwatch.StartNew();
            using (var running = new CancellationTokenSource())
            {
                operation = running;
                var token = running.Token;
                IProgress<string> progress = new Progress<string>(message =>
                {
                    if (!disposed && operation == running && !token.IsCancellationRequested)
                        Status.Text = $"{message}   {watch.Elapsed.TotalSeconds:N1} s";
                });
                try
                {
                    if (test)
                    {
                        string connection = ExternalConnection();
                        var provider = ExternalProvider;
                        SetBusy(true);
                        Status.Text = "Testing connection...";
                        using (var db = TransferEngine.Connect(provider, connection)) await db.OpenAsync(token);
                        Status.Text = "Connected to " + Host.Text + " / " + Database.Text + ".";
                        return;
                    }

                    string sql = Query.Text.Trim();
                    if (sql.Length == 0) throw new InvalidOperationException("Enter a source query.");
                    var source = SourceProvider;
                    string sourceConnection = source == TransferProvider.SqlServer ?
                        sqlSource?.FullConnectionString : ExternalConnection();
                    if (string.IsNullOrEmpty(sourceConnection)) throw new InvalidOperationException("Choose the source database in Object Explorer.");
                    var destination = TargetProvider;
                    var target = sampleOnly ? null : ReadTarget();
                    Mappings.CommitEdit(DataGridEditingUnit.Cell, true);
                    Mappings.CommitEdit(DataGridEditingUnit.Row, true);
                    var reviewed = preview?.Columns;
                    if (target != null)
                    {
                        if (reviewed != null) TransferEngine.ValidateMapping(target, reviewed);
                        bool replace = target.Mode == TransferMode.Replace;
                        if (replace && (preview == null || preview.Sample.Rows.Count == 0))
                            throw new InvalidOperationException("Preview a query that returns rows before replacing data.");
                        string action = replace ? "Remove all existing rows and replace them with this query's results" :
                            target.Mode == TransferMode.SchemaOnly ? "Create a new table without copying rows" : "Append query results";
                        if (MessageBox.Show(Window.GetWindow(this), action + "?\n\n" + target.Display +
                            (replace ? target.Provider == TransferProvider.MySql ?
                                "\n\nThis deletes all destination rows and can fire DELETE triggers." :
                                target.Provider == TransferProvider.PostgreSql ?
                                "\n\nThis truncates the table without resetting sequences. PostgreSQL generates sequence-backed IDs." :
                                "\n\nThis truncates the table and resets identity values." : ""), "Confirm transfer",
                            MessageBoxButton.YesNo, replace ? MessageBoxImage.Warning : MessageBoxImage.Question, MessageBoxResult.No) != MessageBoxResult.Yes) return;
                    }
                    else InvalidatePreview();

                    SetBusy(true);
                    Status.Text = "Running source query...";
                    TransferPreview sample = null;
                    long rows = await Task.Run(async () =>
                    {
                        using (var connection = TransferEngine.Connect(source, sourceConnection))
                        {
                            await connection.OpenAsync(token);
                            using (var command = connection.CreateCommand())
                            {
                                command.CommandTimeout = 0;
                                command.CommandText = sql;
                                using (var reader = await command.ExecuteReaderAsync(CommandBehavior.SingleResult, token))
                                {
                                    if (sampleOnly)
                                    {
                                        sample = await TransferEngine.PreviewAsync(reader, destination, token);
                                        // Stop producing rows after the preview sample.
                                        if (sample.Sample.Rows.Count == 25) command.Cancel();
                                        return 0L;
                                    }
                                    var columns = TransferEngine.Describe(reader, destination);
                                    if (target.Mode == TransferMode.SchemaOnly)
                                    {
                                        command.Cancel();
                                        reader.Close();
                                    }
                                    TransferEngine.CheckPreview(columns, reviewed);
                                    return await TransferEngine.WriteAsync(target, reader, columns, progress, token);
                                }
                            }
                        }
                    }, token);
                    if (disposed) return;
                    if (sampleOnly)
                    {
                        preview = sample;
                        Mappings.ItemsSource = sample.Columns;
                        Sample.ItemsSource = sample.Sample.DefaultView;
                        SampleTab.IsEnabled = MapTab.IsEnabled = true;
                        Tabs.SelectedItem = MapTab;
                        Status.Text = $"{sample.Columns.Count:N0} columns and {sample.Sample.Rows.Count:N0} sample rows. Review the mappings before running.";
                    }
                    else
                    {
                        Status.Text = (target.Mode == TransferMode.SchemaOnly ? "Created " : $"{rows:N0} rows copied to ") +
                            target.Display + $" in {watch.Elapsed.TotalSeconds:N1} s.";
                    }
                }
                catch (OperationCanceledException) { Status.Text = "Operation cancelled."; }
                catch (Exception ex) { Status.Text = ex.Message; }
                finally
                {
                    operation = null;
                    if (!disposed) SetBusy(false);
                }
            }
        }

        private void SampleColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            if (preview?.Sample.Columns.Contains(e.PropertyName) == true)
                e.Column.Header = preview.Sample.Columns[e.PropertyName].Caption;
        }

        private void SetBusy(bool busy)
        {
            Setup.IsEnabled = !busy;
            RunButton.Visibility = PreviewButton.Visibility = busy ? Visibility.Collapsed : Visibility.Visible;
            Busy.Visibility = CancelButton.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            CancelButton.IsEnabled = busy;
        }

        private void CancelClick(object sender, RoutedEventArgs e)
        {
            CancelButton.IsEnabled = false;
            Status.Text = "Cancelling...";
            operation?.Cancel();
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            operation?.Cancel();
            theme.Dispose();
        }
    }
}
