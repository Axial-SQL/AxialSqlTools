using Microsoft.SqlServer.Management.UI.VSIntegration;
using Microsoft.VisualStudio.Shell;
using System;
using System.Collections.Generic;
using System.Data;
using Microsoft.Data.SqlClient;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.SqlServer.Management.UI.VSIntegration.ObjectExplorer;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Navigation;

namespace AxialSqlTools
{
    public partial class QuickSearchWindowControl : UserControl
    {
        private readonly ToolWindowThemeController themeController;
        private string selectedConnectionString;
        private string selectedDatabase;
        private string selectedServer;
        private CancellationTokenSource searchCancellationTokenSource;
        private CancellationTokenSource navigationCancellationTokenSource;
        private QuickSearchNavigationTarget resultTarget;
        private Microsoft.SqlServer.Management.Common.SqlConnectionInfo selectedJobConnection, resultJobConnection;

        private readonly TextMarkerService textMarkerService;
        private SearchExpression resultExpression;
        private readonly List<string> failures = new List<string>();

        public QuickSearchWindowControl()
        {
            this.InitializeComponent();

            Unloaded += (sender, args) =>
            {
                searchCancellationTokenSource?.Cancel();
                navigationCancellationTokenSource?.Cancel();
            };

            textMarkerService = new TextMarkerService(SqlEditor);
            themeController = new ToolWindowThemeController(this, ApplyThemeBrushResources);
        }

        private void ApplyThemeBrushResources()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            SqlEditorSupport.ApplyTheme(SqlEditor, this, true);
            var selection = (System.Windows.Media.Brush)FindResource("AxialThemeGridSelectionBrush");
            var selectionText = (System.Windows.Media.Brush)FindResource("AxialThemeGridSelectionTextBrush");
            textMarkerService?.SetColors(VsThemeBrushResolver.GetBrushColor(selection, SystemColors.HighlightColor),
                VsThemeBrushResolver.GetBrushColor(selectionText, SystemColors.HighlightTextColor));
        }

        private void WikiLink_RequestNavigate(object sender, RequestNavigateEventArgs e)
        {
            ToolWindowNavigation.HandleRequestNavigate(e);
        }

        private void Button_SelectConnection_Click(object sender, RoutedEventArgs e)
        {
            if (searchCancellationTokenSource != null || navigationCancellationTokenSource != null) return;
            ScriptFactoryAccess.ConnectionInfo ci;
            try { ci = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer(inMaster: false, captureForJobs: true); }
            catch (Exception ex)
            {
                TextBlock_NavigationStatus.Text = "Cannot use the selected connection. " + ex.Message;
                return;
            }
            if (ci == null)
            {
                MessageBox.Show("Please select a server or database node in Object Explorer first.", "Quick Search");
                return;
            }

            DataGrid_SearchResults.ItemsSource = null;
            SqlEditor.Text = string.Empty;
            resultTarget = null;
            TextBlock_ResultCount.Text = string.Empty;
            TextBlock_NavigationStatus.Text = string.Empty;
            selectedConnectionString = ci.FullConnectionString;
            selectedJobConnection = ci.ExplorerSnapshot;
            resultJobConnection = null;
            selectedDatabase = ci.Database;
            selectedServer = ci.ServerName;
            Target.Text = $"[{selectedServer}] / [{selectedDatabase}]";
            FailureDetails.Visibility = Visibility.Collapsed;
            CheckBox_AllDatabases.IsChecked = string.Equals(selectedDatabase, "master", StringComparison.OrdinalIgnoreCase);
            CheckBox_AgentJobSteps.IsChecked = CheckBox_AllDatabases.IsChecked == true
                || string.Equals(selectedDatabase, "msdb", StringComparison.OrdinalIgnoreCase);
            SearchInputsGrid.IsEnabled = true;
            TextBox_SearchText.Focus();
        }

        private async void Button_Search_Click(object sender, RoutedEventArgs e)
        {
            await RunSearchAsync();
        }

        private async Task RunSearchAsync()
        {
            if (navigationCancellationTokenSource != null) return;
            if (searchCancellationTokenSource != null)
            {
                searchCancellationTokenSource.Cancel();
                return;
            }

            if (string.IsNullOrWhiteSpace(selectedConnectionString))
            {
                MessageBox.Show("Select a connection from Object Explorer first.", "Quick Search");
                return;
            }

            string searchText = TextBox_SearchText.Text?.Trim();
            if (string.IsNullOrEmpty(searchText))
            {
                MessageBox.Show("Enter text to search.", "Quick Search");
                return;
            }

            if (!AnyTypeSelected())
            {
                MessageBox.Show("Select at least one object type.", "Quick Search");
                return;
            }

            searchCancellationTokenSource = new CancellationTokenSource();

            try
            {
                Button_Search.Content = "Cancel";
                failures.Clear();
                FailureDetails.Visibility = Visibility.Collapsed;
                Scope.IsEnabled = TextBox_SearchText.IsEnabled = MatchMode.IsEnabled = false;
                Button_SelectConnection.IsEnabled = false;
                resultTarget = null;
                TextBlock_NavigationStatus.Text = string.Empty;
                string searchConnectionString = selectedConnectionString;
                var searchJobConnection = selectedJobConnection;
                string searchDatabase = selectedDatabase;
                DataGrid_SearchResults.ItemsSource = null;
                SqlEditor.Text = string.Empty;
                TextBlock_ResultCount.Text = "Searching...";

                bool allDatabases = CheckBox_AllDatabases.IsChecked == true;
                var expression = new SearchExpression(searchText, MatchMode.SelectedIndex == 1, MatchMode.SelectedIndex == 2);
                bool includeProcs = CheckBox_StoredProcedures.IsChecked == true;
                bool includeViews = CheckBox_Views.IsChecked == true;
                bool includeFunctions = CheckBox_Functions.IsChecked == true;
                bool includeTables = CheckBox_Tables.IsChecked == true;
                bool includeAgentJobSteps = CheckBox_AgentJobSteps.IsChecked == true;

                CancellationToken cancellationToken = searchCancellationTokenSource.Token;
                var progress = new Progress<string>(databaseName =>
                {
                    if (searchCancellationTokenSource?.Token == cancellationToken)
                        TextBlock_ResultCount.Text = "Searching " + databaseName + "...";
                });

                var results = await Task.Run(() => ExecuteSearchAsync(searchConnectionString, searchDatabase,
                    expression, allDatabases, includeProcs, includeViews, includeFunctions, includeTables,
                    includeAgentJobSteps, progress, cancellationToken), cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();
                resultTarget = new QuickSearchNavigationTarget(searchConnectionString);
                resultJobConnection = searchJobConnection;
                resultExpression = expression;
                DataGrid_SearchResults.ItemsSource = results.Table.DefaultView;
                if (results.Table.Rows.Count > 0) DataGrid_SearchResults.SelectedIndex = 0;
                TextBlock_ResultCount.Text = $"{results.Table.Rows.Count:N0} matches  ·  {results.Completed}/{results.Total} sources searched";
                TextBlock_NavigationStatus.Text = results.Total == 0 ? "No accessible databases were found." :
                    $"Results for '{searchText}' on [{selectedServer}]";
                if (failures.Count > 0)
                {
                    FailureDetails.Content = $"{failures.Count} skipped - details";
                    FailureDetails.Visibility = Visibility.Visible;
                    TextBlock_NavigationStatus.Text = "Incomplete search. Review skipped sources before relying on these results.";
                }
            }
            catch (OperationCanceledException)
            {
                TextBlock_ResultCount.Text = "Search canceled";
            }
            catch (Exception ex)
            {
                if (searchCancellationTokenSource.IsCancellationRequested)
                {
                    TextBlock_ResultCount.Text = "Search canceled";
                }
                else
                {
                    MessageBox.Show($"Search failed: {ex.Message}", "Quick Search");
                    TextBlock_ResultCount.Text = "Search failed";
                }           
            }
            finally
            {
                searchCancellationTokenSource?.Dispose();
                searchCancellationTokenSource = null;
                Scope.IsEnabled = TextBox_SearchText.IsEnabled = MatchMode.IsEnabled = true;
                Button_Search.Content = "Search";
                UpdateActions();
                Button_SelectConnection.IsEnabled = true;
            }
        }

        private async void TextBox_SearchText_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Enter)
            {
                return;
            }

            e.Handled = true;
            await RunSearchAsync();
        }

        private void ShowFailures(object sender, RoutedEventArgs e)
        {
            MessageBox.Show(string.Join(Environment.NewLine, failures), "Skipped sources", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        private sealed class SearchResults
        {
            public readonly DataTable Table = BuildResultTable();
            public int Completed, Total;
        }

        private async Task<SearchResults> ExecuteSearchAsync(string connectionString, string databaseName,
            SearchExpression expression, bool allDatabases, bool procs, bool views, bool functions, bool tables,
            bool jobs, IProgress<string> progress, CancellationToken token)
        {
            var results = new SearchResults();
            var databases = new List<string>();
            if (procs || views || functions || tables)
            {
                if (allDatabases)
                {
                    var builder = new SqlConnectionStringBuilder(connectionString) { InitialCatalog = "master" };
                    using (var connection = new SqlConnection(builder.ConnectionString))
                    using (var command = new SqlCommand(@"SELECT name FROM sys.databases
                        WHERE name <> 'tempdb' AND state = 0 AND user_access = 0
                        AND HAS_DBACCESS(name) = 1 ORDER BY name", connection))
                    {
                        await connection.OpenAsync(token);
                        using (var reader = await command.ExecuteReaderAsync(token))
                            while (await reader.ReadAsync(token)) databases.Add(reader.GetString(0));
                    }
                }
                else databases.Add(databaseName);
            }

            // Jobs are an independent server-wide scope. Lack of Agent permissions
            // must not discard an otherwise successful search of msdb objects.
            results.Total = databases.Count + (jobs ? 1 : 0);
            for (int index = 0; index < results.Total; index++)
            {
                token.ThrowIfCancellationRequested();
                bool jobsOnly = index == databases.Count;
                string database = jobsOnly ? "msdb" : databases[index];
                string description = jobsOnly ? "SQL Agent (msdb)" : $"[{database}]";
                progress.Report($"{index + 1}/{results.Total}  {description}");
                try
                {
                    var rows = await SearchDatabaseAsync(connectionString, database, expression.Pattern,
                        procs, views, functions, tables, jobsOnly, token);
                    foreach (DataRow row in rows.Rows)
                    {
                        token.ThrowIfCancellationRequested();
                        string source = row["SourceText"].ToString();
                        if (!expression.TryPreview(source, jobsOnly ? row["ScriptObjectName"].ToString() : null,
                            jobsOnly ? row["StepName"].ToString() : null, out var preview)) continue;
                        string qualified = jobsOnly ? row["ObjectName"].ToString()
                            : row["SchemaName"] + "." + row["ObjectName"];
                        results.Table.Rows.Add(row["DatabaseName"], row["ObjectType"], row["SchemaName"],
                            row["ObjectName"], row["MatchLocation"], preview, row["ScriptDatabaseName"],
                            row["ScriptSchemaName"], row["ScriptObjectName"], source, row["NavigationTypeDesc"], qualified);
                    }
                    results.Completed++;
                }
                catch (SqlException ex)
                {
                    token.ThrowIfCancellationRequested();
                    failures.Add(description + ": " + ex.Message);
                }
            }
            return results;
        }

        private async Task<DataTable> SearchDatabaseAsync(string connectionString, string databaseName, string pattern, bool includeProcs, bool includeViews, bool includeFunctions, bool includeTables, bool includeAgentJobSteps, CancellationToken cancellationToken)
        {

            DataTable result = new DataTable();

            string definitionSql = @"
SELECT
    DB_NAME() AS DatabaseName,
    CASE
        WHEN o.[type] = 'P' THEN 'Stored Procedure'
        WHEN o.[type] = 'V' THEN 'View'
        ELSE 'Function'
    END AS ObjectType,
    s.[name] AS SchemaName,
    o.[name] AS ObjectName,
    'Definition' AS MatchLocation,
    m.[definition] AS SourceText,
    DB_NAME() AS ScriptDatabaseName,
    s.[name] AS ScriptSchemaName,
    o.[name] AS ScriptObjectName,
    o.type_desc AS NavigationTypeDesc
FROM sys.objects o
INNER JOIN sys.schemas s ON s.schema_id = o.schema_id
INNER JOIN sys.sql_modules m ON m.object_id = o.object_id
WHERE (
        (@includeProcs = 1 AND o.[type] = 'P') OR
        (@includeViews = 1 AND o.[type] = 'V') OR
        (@includeFunctions = 1 AND o.[type] IN ('FN', 'IF', 'TF'))
      )

  AND m.[definition] LIKE @pattern ESCAPE '!'
  AND o.is_ms_shipped = 0 ;";

            string tableSql = @"
SELECT
    DB_NAME() AS DatabaseName,
    'Table' AS ObjectType,
    s.[name] AS SchemaName,
    t.[name] AS ObjectName,
    'Table Name' AS MatchLocation,
    t.[name] AS SourceText,
    DB_NAME() AS ScriptDatabaseName,
    s.[name] AS ScriptSchemaName,
    t.[name] AS ScriptObjectName,
    t.type_desc AS NavigationTypeDesc
FROM sys.tables t
INNER JOIN sys.schemas s ON s.schema_id = t.schema_id
WHERE @includeTables = 1
  AND t.[name] LIKE @pattern ESCAPE '!';";

            string columnSql = @"
SELECT
    DB_NAME() AS DatabaseName,
    'Table' AS ObjectType,
    s.[name] AS SchemaName,
    t.[name] AS ObjectName,
    'Column' AS MatchLocation,
    c.[name] AS SourceText,
    DB_NAME() AS ScriptDatabaseName,
    s.[name] AS ScriptSchemaName,
    t.[name] AS ScriptObjectName,
    t.type_desc AS NavigationTypeDesc
FROM sys.tables t
INNER JOIN sys.schemas s ON s.schema_id = t.schema_id
INNER JOIN sys.columns c ON c.object_id = t.object_id
WHERE @includeTables = 1
  AND c.[name] LIKE @pattern ESCAPE '!';";

            string parameterSql = @"
SELECT
    DB_NAME() AS DatabaseName,
    CASE
        WHEN o.[type] = 'P' THEN 'Stored Procedure'
        WHEN o.[type] = 'V' THEN 'View'
        ELSE 'Function'
    END AS ObjectType,
    s.[name] AS SchemaName,
    o.[name] AS ObjectName,
    'Parameter' AS MatchLocation,
    p.[name] AS SourceText,
    DB_NAME() AS ScriptDatabaseName,
    s.[name] AS ScriptSchemaName,
    o.[name] AS ScriptObjectName,
    o.type_desc AS NavigationTypeDesc
FROM sys.parameters p
INNER JOIN sys.objects o ON o.object_id = p.object_id
INNER JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE p.parameter_id > 0
  AND (
        (@includeProcs = 1 AND o.[type] = 'P') OR
        (@includeViews = 1 AND o.[type] = 'V') OR
        (@includeFunctions = 1 AND o.[type] IN ('FN', 'IF', 'TF'))
      )
  AND p.[name] LIKE @pattern ESCAPE '!';";

            string agentJobsSql = @"
SELECT
    'msdb' AS DatabaseName,
    'SQL Agent Job Step' AS ObjectType,
    'dbo' AS SchemaName,
    j.[name] + N' / Step ' + CONVERT(varchar(12), js.step_id) + N' - ' + js.step_name AS ObjectName,
    'JobStep' AS MatchLocation,
    js.[command] AS SourceText,
    js.step_name AS StepName,
    N'msdb' AS ScriptDatabaseName,
    N'dbo' AS ScriptSchemaName,
    j.[name] AS ScriptObjectName,
    N'SQL_AGENT_JOB' AS NavigationTypeDesc
FROM dbo.sysjobs j
INNER JOIN dbo.sysjobsteps js ON js.job_id = j.job_id
WHERE js.[command] LIKE @pattern ESCAPE '!'
   OR js.step_name LIKE @pattern ESCAPE '!'
   OR j.[name] LIKE @pattern ESCAPE '!';";

            SqlConnectionStringBuilder builder = new SqlConnectionStringBuilder(connectionString)
            {
                InitialCatalog = databaseName
            };

            using (var conn = new SqlConnection(builder.ConnectionString))
            {
                await conn.OpenAsync(cancellationToken);

                if (includeAgentJobSteps)
                {
                    await ExecuteSearchQueryAsync(conn, agentJobsSql, pattern, includeProcs, includeViews, includeFunctions, includeTables, result, cancellationToken);
                }
                else
                {
                    if (includeProcs || includeViews || includeFunctions)
                    {
                        await ExecuteSearchQueryAsync(conn, definitionSql, pattern, includeProcs, includeViews, includeFunctions, includeTables, result, cancellationToken);
                        await ExecuteSearchQueryAsync(conn, parameterSql, pattern, includeProcs, includeViews, includeFunctions, includeTables, result, cancellationToken);
                    }
                    if (includeTables)
                    {
                        await ExecuteSearchQueryAsync(conn, tableSql, pattern, includeProcs, includeViews, includeFunctions, includeTables, result, cancellationToken);
                        await ExecuteSearchQueryAsync(conn, columnSql, pattern, includeProcs, includeViews, includeFunctions, includeTables, result, cancellationToken);
                    }
                }
            }

            return result;
        }

        private static async Task ExecuteSearchQueryAsync(SqlConnection conn, string sql, string pattern, bool includeProcs, bool includeViews, bool includeFunctions, bool includeTables, DataTable aggregateResult, CancellationToken cancellationToken)
        {
            using (var cmd = new SqlCommand(sql, conn))
            {
                cmd.CommandTimeout = 120;
                cmd.Parameters.AddWithValue("@pattern", pattern);
                cmd.Parameters.AddWithValue("@includeProcs", includeProcs ? 1 : 0);
                cmd.Parameters.AddWithValue("@includeViews", includeViews ? 1 : 0);
                cmd.Parameters.AddWithValue("@includeFunctions", includeFunctions ? 1 : 0);
                cmd.Parameters.AddWithValue("@includeTables", includeTables ? 1 : 0);

                using (var reader = await cmd.ExecuteReaderAsync(cancellationToken))
                {
                    // Read in the background with cancellation even after the first row.
                    // SQL Server returns different declared widths for type literals.
                    // Use unconstrained strings so one result does not truncate another.
                    if (aggregateResult.Columns.Count == 0)
                    {
                        for (int i = 0; i < reader.FieldCount; i++)
                            aggregateResult.Columns.Add(reader.GetName(i), typeof(string));
                    }
                    while (await reader.ReadAsync(cancellationToken))
                    {
                        var row = aggregateResult.NewRow();
                        for (int i = 0; i < reader.FieldCount; i++)
                            row[reader.GetName(i)] = reader[i];
                        aggregateResult.Rows.Add(row);
                    }
                }
            }
        }
        private bool AnyTypeSelected()
        {
            return CheckBox_StoredProcedures.IsChecked == true
                || CheckBox_Views.IsChecked == true
                || CheckBox_Functions.IsChecked == true
                || CheckBox_Tables.IsChecked == true
                || CheckBox_AgentJobSteps.IsChecked == true;
        }

        private async void Button_OpenInObjectExplorer_Click(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (navigationCancellationTokenSource != null || searchCancellationTokenSource != null
                || !(DataGrid_SearchResults.SelectedItem is DataRowView row)
                || resultTarget == null) return;

            // Capture the result and its connection before changing SSMS focus.
            var captured = resultTarget;
            var package = AxialSqlToolsPackage.PackageInstance;
            using (var cancellation = CancellationTokenSource.CreateLinkedTokenSource(package.DisposalToken))
            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation.Token))
            {
                navigationCancellationTokenSource = cancellation;
                timeout.CancelAfter(TimeSpan.FromSeconds(30));
                DataGrid_SearchResults.IsEnabled = false;
                UpdateActions();
                SearchInputsGrid.IsEnabled = false;
                Button_SelectConnection.IsEnabled = false;
                TextBlock_NavigationStatus.Text = "Opening in Object Explorer...";
                try
                {
                    var target = QuickSearchNavigationTarget.FromResult(row.Row);
                    var dte = Package.GetGlobalService(typeof(EnvDTE.DTE)) as EnvDTE.DTE;
                    dte?.ExecuteCommand("View.ObjectExplorer");
                    var explorer = ServiceCache.ServiceProvider.GetService(typeof(IObjectExplorerService)) as IObjectExplorerService;
                    if (explorer == null)
                        throw new InvalidOperationException("Object Explorer is unavailable. Open it from the View menu and try again.");
                    var host = new SsmsObjectExplorerNavigationHost(explorer, captured.ForObject(target).ConnectionString);
                    await ObjectExplorerNavigation.NavigateAsync(host, target, timeout.Token);
                    TextBlock_NavigationStatus.Text = "Selected " + target.ObjectName + " in Object Explorer.";
                }
                catch (OperationCanceledException)
                {
                    TextBlock_NavigationStatus.Text = cancellation.IsCancellationRequested
                        ? "Navigation canceled."
                        : "Object Explorer timed out. Refresh the object's folder and try again.";
                }
                catch (Exception ex)
                {
                    TextBlock_NavigationStatus.Text = "Navigation failed.";
                    if (!cancellation.IsCancellationRequested)
                        MessageBox.Show(ex.Message, "Open in Object Explorer");
                }
                finally
                {
                    navigationCancellationTokenSource = null;
                    DataGrid_SearchResults.IsEnabled = true;
                    UpdateActions();
                    SearchInputsGrid.IsEnabled = true;
                    Button_SelectConnection.IsEnabled = true;
                }
            }
        }

        private void SelectRow(object sender, MouseButtonEventArgs e)
        {
            if (e.OriginalSource is DependencyObject source)
                DataGrid_SearchResults.SelectedItem = (ItemsControl.ContainerFromElement(DataGrid_SearchResults, source) as DataGridRow)?.Item;
        }

        private void ResultMenuOpened(object sender, RoutedEventArgs e)
        {
            ExploreItem.IsEnabled = Explore.IsEnabled;
            ScriptItem.IsEnabled = Script.IsEnabled;
            ScriptItem.Visibility = Script.Visibility;
            ManageItem.IsEnabled = Manage.IsEnabled;
            ManageItem.Visibility = Manage.Visibility;
            CopyItem.IsEnabled = Copy.IsEnabled;
            CopyItem.Header = Copy.Content;
        }

        private void ManageJob(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (!(DataGrid_SearchResults.SelectedItem is DataRowView row) || !Manage.IsEnabled) return;
            try
            {
                var job = QuickSearchNavigationTarget.FromResult(row.Row);
                if (job.TypeDesc != "SQL_AGENT_JOB") return;
                var selection = JobQuickView.JobQuickViewSelection.FromSearch(resultJobConnection,
                    resultTarget.ForObject(job).DataSource, job.ObjectName);
                AxialSqlToolsPackage.PackageInstance.QuickManage.Open(selection);
            }
            catch (Exception ex) { TextBlock_NavigationStatus.Text = "Quick Manage failed. " + ex.Message; }
        }

        private void UpdateActions()
        {
            var row = DataGrid_SearchResults.SelectedItem as DataRowView;
            bool available = row != null && searchCancellationTokenSource == null && navigationCancellationTokenSource == null;
            Explore.IsEnabled = Copy.IsEnabled = available;
            bool job = row?["MatchLocation"] as string == "JobStep";
            Script.Visibility = job ? Visibility.Collapsed : Visibility.Visible;
            Script.IsEnabled = available && !job;
            Manage.Visibility = job && resultJobConnection != null && AxialSqlToolsPackage.PackageInstance?.QuickManage != null
                ? Visibility.Visible : Visibility.Collapsed;
            Manage.IsEnabled = available && Manage.Visibility == Visibility.Visible;
            Copy.Content = job ? "Copy step command" : "Copy source";
        }

        private void CopySource(object sender, RoutedEventArgs e)
        {
            try { Clipboard.SetText(SqlEditor.Text); }
            catch (Exception ex) { TextBlock_NavigationStatus.Text = ex.Message; }
        }

        private async void Button_ScriptResult_Click(object sender, RoutedEventArgs e)
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            if (!(DataGrid_SearchResults.SelectedItem is DataRowView row) || !Script.IsEnabled) return;
            using (var cancellation = CancellationTokenSource.CreateLinkedTokenSource(AxialSqlToolsPackage.PackageInstance.DisposalToken))
            {
                navigationCancellationTokenSource = cancellation;
                DataGrid_SearchResults.IsEnabled = SearchInputsGrid.IsEnabled = Button_SelectConnection.IsEnabled = false;
                UpdateActions();
                try
                {
                    var target = QuickSearchNavigationTarget.FromResult(row.Row);
                    var builder = resultTarget.ForObject(target);
                    TextBlock_NavigationStatus.Text = "Scripting " + target.DisplayName + "...";
                    string sql = await Task.Run(() => ScriptObjectDefinition.ScriptResolvedObject(builder.ConnectionString, target), cancellation.Token);
                    cancellation.Token.ThrowIfCancellationRequested();
                    ThreadHelper.ThrowIfNotOnUIThread();
                    NewQueryEditor.Open(sql, builder);
                    TextBlock_NavigationStatus.Text = "Opened " + target.DisplayName;
                }
                catch (OperationCanceledException) { TextBlock_NavigationStatus.Text = "Scripting canceled."; }
                catch (Exception ex) { TextBlock_NavigationStatus.Text = "Scripting failed. " + ex.Message; }
                finally
                {
                    navigationCancellationTokenSource = null;
                    DataGrid_SearchResults.IsEnabled = SearchInputsGrid.IsEnabled = Button_SelectConnection.IsEnabled = true;
                    UpdateActions();
                }
            }
        }

        private void DataGrid_SearchResults_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            UpdateActions();
            textMarkerService.RemoveAll();
            SqlEditor.Text = (DataGrid_SearchResults.SelectedItem as DataRowView)?["SourceText"] as string ?? string.Empty;
            SqlEditor.ScrollToHome();
            if (resultExpression == null || SqlEditor.Text.Length == 0) return;
            try
            {
                var match = resultExpression.Match(SqlEditor.Text);
                if (match.Success) SqlEditor.ScrollToLine(SqlEditor.Document.GetLineByOffset(match.Index).LineNumber);
                for (int i = 0; i < 250 && match.Success; i++, match = match.NextMatch())
                    if (match.Length > 0) textMarkerService.Create(match.Index, match.Length);
            }
            catch (RegexMatchTimeoutException)
            {
                TextBlock_NavigationStatus.Text = "The source is available without match highlighting.";
            }
        }

        private static DataTable BuildResultTable()
        {
            var table = new DataTable();
            table.Columns.Add("DatabaseName", typeof(string));
            table.Columns.Add("ObjectType", typeof(string));
            table.Columns.Add("SchemaName", typeof(string));
            table.Columns.Add("ObjectName", typeof(string));
            table.Columns.Add("MatchLocation", typeof(string));
            table.Columns.Add("MatchPreview", typeof(string));
            table.Columns.Add("ScriptDatabaseName", typeof(string));
            table.Columns.Add("ScriptSchemaName", typeof(string));
            table.Columns.Add("ScriptObjectName", typeof(string));
            table.Columns.Add("SourceText", typeof(string));
            table.Columns.Add("NavigationTypeDesc", typeof(string));
            table.Columns.Add("QualifiedObject", typeof(string));
            return table;
        }
    }
}
