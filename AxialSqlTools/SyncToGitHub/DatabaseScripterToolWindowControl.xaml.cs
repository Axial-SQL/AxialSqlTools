using Microsoft.Data.SqlClient;
using Microsoft.SqlServer.Dac;
using Microsoft.SqlServer.Management.Common;

using Microsoft.SqlServer.Management.Smo;
using Microsoft.SqlServer.Management.Smo.Agent;
using Octokit;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Net.Http;
using Newtonsoft.Json.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Navigation;



namespace AxialSqlTools
{
    public partial class DatabaseScripterToolWindowControl : UserControl
    {
        private readonly ToolWindowThemeController _themeController;

        private const string _dbPullQuery = @"
SET NOCOUNT ON;
DECLARE @Tokens TABLE (token nvarchar(4000), is_exclude bit, kind varchar(10));
INSERT @Tokens (token, is_exclude, kind)
SELECT x.value('(text())[1]', 'nvarchar(4000)'), x.value('@exclude','bit'), x.value('@kind','varchar(10)')
FROM @Templates.nodes('/selection/db') AS n(x);

SELECT d.name
FROM sys.databases AS d
CROSS JOIN @Tokens AS t
WHERE d.name <> N'tempdb' AND d.source_database_id IS NULL
  AND (
     (t.kind = 'literal' AND d.name = t.token)
     OR (t.kind = 'pattern' AND d.name LIKE t.token ESCAPE '\')
     OR (t.kind = 'name' AND (
         t.token = N'ALL_DATABASES'
         OR (t.token = N'USER_DATABASES' AND d.name NOT IN (N'master', N'model', N'msdb'))
         OR (t.token = N'SYSTEM_DATABASES' AND d.name IN (N'master', N'model', N'msdb'))
         OR (t.token = N'AVAILABILITY_GROUP_DATABASES' AND EXISTS (
             SELECT 1 FROM sys.availability_databases_cluster AS g WHERE g.database_name = d.name))
         OR (t.token NOT IN (N'ALL_DATABASES', N'USER_DATABASES', N'SYSTEM_DATABASES', N'AVAILABILITY_GROUP_DATABASES')
             AND d.name = t.token)
     ))
  )
GROUP BY d.name
HAVING MAX(CONVERT(int, t.is_exclude)) = 0
ORDER BY d.name;
";
        private readonly ObservableCollection<string> _progressMessages = new ObservableCollection<string>();

        private readonly ProfileStore store = new ProfileStore();
        private readonly ObservableCollection<GitHubSyncProfile> _profiles = new ObservableCollection<GitHubSyncProfile>();
        private GitHubSyncProfile _currentProfile;
        private bool _isEditingProfile = false;

        private ScriptFactoryAccess.ConnectionInfo SelectedProfileConnection;

        private void buttonWikiPage_Click(object sender, RequestNavigateEventArgs e)
        {
            ToolWindowNavigation.HandleRequestNavigate(e);
        }


        private SyncPlan plan;
        private CancellationTokenSource preview;
        private bool committing;

        public DatabaseScripterToolWindowControl()
        {
            InitializeComponent();
            _themeController = new ToolWindowThemeController(this, () => ToolWindowThemeResources.ApplySharedTheme(this));
            ProgressListBox.ItemsSource = _progressMessages;
            ProfilesComboBox.ItemsSource = _profiles;
            ResetPreview();
            try
            {
                foreach (var profile in store.Load()) _profiles.Add(profile);
            }
            catch (Exception ex)
            {
                NewButton.IsEnabled = false;
                EmptyMessage.Text = "Cannot load github-sync-profiles.json. Repair the file and reopen SSMS. " + ex.Message;
                Status.Text = "Saved profiles have been left untouched.";
            }
        }

        private void UpdateControls()
        {
            bool idle = preview == null && !committing;
            bool selected = _currentProfile != null;
            ProfilesComboBox.IsEnabled = NewButton.IsEnabled = idle;
            RunButton.IsEnabled = EditButton.IsEnabled = idle && selected;
            MessageTextBox.IsEnabled = selected && idle;
            AllowDeletes.IsEnabled = idle;
            StopButton.Visibility = preview == null ? Visibility.Collapsed : Visibility.Visible;
            OverallProgressBar.Visibility = idle ? Visibility.Collapsed : Visibility.Visible;
            CommitButton.IsEnabled = idle && plan != null && plan.Changes.Count > 0 &&
                (plan.Deletions == 0 || AllowDeletes.IsChecked == true);
        }

        private void ResetPreview()
        {
            plan = null;
            AllowDeletes.Visibility = Visibility.Collapsed;
            DeletesOnly.IsChecked = AllowDeletes.IsChecked = false;
            DeletesOnly.IsEnabled = false;
            Changes.ItemsSource = DatabaseList.ItemsSource = null;
            DetailsTabs.SelectedIndex = 0;
            Summary.Text = "No preview";
            EmptyMessage.Visibility = Visibility.Visible;
            EmptyMessage.Text = _currentProfile == null ? "Choose a profile or create one to get started." :
                "Preview the export to see which files would change.";
            _progressMessages.Clear();
            Status.Text = "Preview does not write to GitHub.";
            var repo = _currentProfile?.Repo;
            RepoUrlHyperlink.Inlines.Clear();
            RepoUrlHyperlink.NavigateUri = null;
            RepoSyncOptionsTextBlock.Text = RepoSyncDbsTextBlock.Text = "";
            if (repo != null)
            {
                RepoUrlHyperlink.Inlines.Add(repo.Owner + "/" + repo.Name + "   /   " + repo.Branch);
                if (Uri.TryCreate($"https://github.com/{repo.Owner}/{repo.Name}/tree/{repo.Branch}", UriKind.Absolute, out var url)
                    && url.Host == "github.com") RepoUrlHyperlink.NavigateUri = url;
                var options = new List<string> { _currentProfile.ServerConnection?.ServerName ?? "Reconnect to SQL Server" };
                if (_currentProfile.ExportServerJobs) options.Add("SQL Agent");
                if (_currentProfile.ExportServerConfigValues) options.Add("Configuration and linked servers");
                if (_currentProfile.ExportServerLoginsAndPermissions) options.Add("Logins");
                RepoSyncOptionsTextBlock.Text = string.Join("   |   ", options);
                RepoSyncDbsTextBlock.Text = "Database selection: " + (_currentProfile.DatabaseList ?? "");
            }
            UpdateControls();
        }

        private void RepoUrlHyperlink_RequestNavigate(object sender, RequestNavigateEventArgs e)
            => ToolWindowNavigation.HandleRequestNavigate(e);

        private void ProfilesComboBox_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            _currentProfile = ProfilesComboBox.SelectedItem as GitHubSyncProfile;
            ResetPreview();
        }

        private void AddNewProfileButton_Click(object sender, RoutedEventArgs e) => ShowEditor(null);
        private void EditProfileButton_Click(object sender, RoutedEventArgs e) => ShowEditor(_currentProfile);

        private void ShowEditor(GitHubSyncProfile profile)
        {
            _isEditingProfile = profile != null;
            ProfileNameTextBox.Text = profile?.ProfileName ?? "";
            RepoOwnerTextBox.Text = profile?.Repo?.Owner ?? "";
            RepoNameTextBox.Text = profile?.Repo?.Name ?? "";
            RepoBranchTextBox.Text = profile?.Repo?.Branch ?? "main";
            try { RepoTokenBox.Password = profile?.Repo?.Token ?? ""; }
            catch (Exception) { RepoTokenBox.Clear(); }
            SelectedProfileConnection = profile?.ServerConnection;
            ProfileConnectionInfoTextBox.Text = SelectedProfileConnection?.DisplayName ?? "Select a SQL Server connection";
            ListOfDatabasesTextBox.Text = profile?.DatabaseList ?? "";
            ExportServerParamsCheckBox.IsChecked = profile?.ExportServerConfigValues == true;
            ExportJobsCheckBox.IsChecked = profile?.ExportServerJobs == true;
            ExportLoginsCheckBox.IsChecked = profile?.ExportServerLoginsAndPermissions == true;
            DeleteButton.Visibility = profile == null ? Visibility.Collapsed : Visibility.Visible;
            ProfileEditorFrame.Visibility = Visibility.Visible;
            MainFrame.Visibility = Visibility.Collapsed;
            ProfileNameTextBox.Focus();
        }

        private void SetProfileServerConnection_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                var selected = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer(inMaster: true);
                if (selected == null) throw new InvalidOperationException("Select a server or database in Object Explorer first.");
                SelectedProfileConnection = selected;
                ProfileConnectionInfoTextBox.Text = selected.DisplayName;
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Select a connection"); }
        }

        private async void SaveProfile_Click(object sender, RoutedEventArgs e)
        {
            ProfileEditorFrame.IsEnabled = false;
            try
            {
                string name = ProfileNameTextBox.Text.Trim();
                var repo = new GitRepo { Owner = RepoOwnerTextBox.Text.Trim(), Name = RepoNameTextBox.Text.Trim(),
                    Branch = RepoBranchTextBox.Text.Trim(), Token = RepoTokenBox.Password.Trim() };
                if (new[] { name, repo.Owner, repo.Name, repo.Branch, repo.Token }.Any(string.IsNullOrWhiteSpace) ||
                    SelectedProfileConnection == null)
                    throw new InvalidOperationException("Complete the profile, GitHub destination and SQL Server connection.");
                if (_profiles.Any(p => (!_isEditingProfile || p != _currentProfile) &&
                    string.Equals(name, p.ProfileName, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("Choose a unique profile name.");
                var updated = new GitHubSyncProfile
                {
                    ProfileName = name, Repo = repo, ServerConnection = SelectedProfileConnection,
                    DatabaseList = ListOfDatabasesTextBox.Text.Trim(),
                    ExportServerConfigValues = ExportServerParamsCheckBox.IsChecked == true,
                    ExportServerJobs = ExportJobsCheckBox.IsChecked == true,
                    ExportServerLoginsAndPermissions = ExportLoginsCheckBox.IsChecked == true
                };
                DatabaseSelection.Tokens(updated.DatabaseList);
                await Client(repo).Repository.Branch.Get(repo.Owner, repo.Name, repo.Branch);
                var next = _profiles.ToList();
                if (_isEditingProfile) next[next.IndexOf(_currentProfile)] = updated;
                else next.Add(updated);
                store.Save(next);
                if (_isEditingProfile) _profiles[_profiles.IndexOf(_currentProfile)] = updated;
                else _profiles.Add(updated);
                ProfilesComboBox.SelectedItem = updated;
                CloseEditor();
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Cannot save sync profile"); }
            finally { ProfileEditorFrame.IsEnabled = true; }
        }

        private void CancelProfileEdit_Click(object sender, RoutedEventArgs e) => CloseEditor();

        private void CloseEditor()
        {
            RepoTokenBox.Clear();
            SelectedProfileConnection = null;
            ProfileEditorFrame.Visibility = Visibility.Collapsed;
            MainFrame.Visibility = Visibility.Visible;
        }

        private void DeleteProfile_Click(object sender, RoutedEventArgs e)
        {
            if (!_isEditingProfile || _currentProfile == null || MessageBox.Show(
                $"Delete profile '{_currentProfile.ProfileName}'?", "Delete profile", MessageBoxButton.YesNo,
                MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
            try
            {
                store.Save(_profiles.Where(p => p != _currentProfile).ToList());
                _profiles.Remove(_currentProfile);
                CloseEditor();
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Cannot delete sync profile"); }
        }

        private static GitHubClient Client(GitRepo repo) => new GitHubClient(new ProductHeaderValue("AxialSqlTools"))
        {
            Credentials = new Credentials(repo.Token)
        };

        private void Report(string message)
        {
            Status.Text = message;
            _progressMessages.Add(message);
            if (_progressMessages.Count > 500) _progressMessages.RemoveAt(0);
            ProgressListBox.ScrollIntoView(message);
        }

        private void CancelPreview(object sender, RoutedEventArgs e)
        {
            preview?.Cancel();
            StopButton.IsEnabled = false;
            Report("Cancelling preview after the current operation...");
        }

        private void ChangeFilter(object sender, RoutedEventArgs e)
        {
            if (plan != null)
                Changes.ItemsSource = DeletesOnly.IsChecked == true ? plan.Changes.Where(c => c.IsDeletion).ToList() : plan.Changes;
        }

        private void ApprovalChanged(object sender, RoutedEventArgs e) => UpdateControls();

        private async void RunButton_Click(object sender, RoutedEventArgs e)
        {
            if (_currentProfile == null || preview != null || committing) return;
            ResetPreview();
            preview = new CancellationTokenSource();
            var token = preview.Token;
            OverallProgressBar.Value = 0;
            StopButton.IsEnabled = true;
            UpdateControls();
            DetailsTabs.SelectedIndex = 2;
            try
            {
                var profile = _currentProfile;
                var repo = profile.Repo;
                string connection = profile.ServerConnection?.FullConnectionString;
                if (string.IsNullOrEmpty(connection) || repo == null || string.IsNullOrWhiteSpace(repo.Token))
                    throw new InvalidOperationException("Edit the profile to reconnect and validate its GitHub destination.");
                Report("Resolving databases...");
                var databases = new List<string>();
                string server;
                using (var db = new SqlConnection(connection))
                {
                    await db.OpenAsync(token);
                    using (var cmd = new SqlCommand(_dbPullQuery, db))
                    {
                        cmd.Parameters.Add("@Templates", System.Data.SqlDbType.Xml).Value = DatabaseSelection.Tokens(profile.DatabaseList);
                        using (var reader = await cmd.ExecuteReaderAsync(token))
                            while (await reader.ReadAsync(token)) databases.Add(reader.GetString(0));
                    }
                    using (var cmd = new SqlCommand("SELECT CONVERT(sysname, SERVERPROPERTY('ServerName'))", db))
                        server = Convert.ToString(await cmd.ExecuteScalarAsync(token)).Replace('\\', '_');
                }
                if (databases.Count == 0 && (!string.IsNullOrWhiteSpace(profile.DatabaseList) ||
                    !(profile.ExportServerConfigValues || profile.ExportServerJobs || profile.ExportServerLoginsAndPermissions)))
                    throw new InvalidOperationException("No databases matched. Verify the profile and permissions.");
                DatabaseList.ItemsSource = databases;
                RepoSyncDbsTextBlock.Text = databases.Count + " databases selected   |   " + string.Join(", ", databases);
                var scope = new SyncScope(server, databases, profile.ExportServerConfigValues, profile.ExportServerJobs,
                    profile.ExportServerLoginsAndPermissions);
                var files = new Dictionary<string, string>(StringComparer.Ordinal);
                int done = 0;
                foreach (var database in databases)
                {
                    token.ThrowIfCancellationRequested();
                    Report($"Exporting {database} ({done + 1} of {databases.Count})");
                    var output = await Task.Run(() => ScriptDatabase(connection, server, database, token), token);
                    foreach (var file in output) files.Add(file.Key, file.Value);
                    OverallProgressBar.Value = ++done * 85.0 / (databases.Count + 1);
                }
                if (profile.ExportServerConfigValues || profile.ExportServerJobs || profile.ExportServerLoginsAndPermissions)
                {
                    Report("Exporting selected server objects...");
                    var output = await Task.Run(() => ScriptServer(profile, connection, server, token), token);
                    foreach (var file in output) files.Add(file.Key, file.Value);
                }
                token.ThrowIfCancellationRequested();
                OverallProgressBar.Value = 85;
                Report("Reading " + repo.DisplayName + "...");
                var client = Client(repo);
                var head = (await client.Git.Reference.Get(repo.Owner, repo.Name, "heads/" + repo.Branch)).Object.Sha;
                var commit = await client.Git.Commit.Get(repo.Owner, repo.Name, head);
                token.ThrowIfCancellationRequested();
                var tree = await client.Git.Tree.GetRecursive(repo.Owner, repo.Name, commit.Tree.Sha);
                if (tree.Truncated) throw new InvalidOperationException("GitHub returned an incomplete file tree. No changes were prepared.");
                OverallProgressBar.Value = 95;
                var pending = await Task.Run(() =>
                {
                    var remote = new Dictionary<string, string>(StringComparer.Ordinal);
                    foreach (var item in tree.Tree)
                    {
                        token.ThrowIfCancellationRequested();
                        if (!scope.Includes(item.Path)) continue;
                        if (item.Type.Value != TreeType.Blob || item.Mode != "100644")
                            throw new InvalidOperationException("Unexpected file type or mode. Review " + item.Path);
                        remote.Add(item.Path, item.Sha);
                    }
                    return new SyncPlan(head, commit.Tree.Sha, scope, files, remote, token);
                }, token);
                token.ThrowIfCancellationRequested();
                plan = pending;
                DetailsTabs.SelectedIndex = 0;
                Changes.ItemsSource = plan.Changes;
                Summary.Text = $"{plan.Changes.Count(c => c.Action == "Add")} added    {plan.Changes.Count(c => c.Action == "Modify")} modified    {plan.Deletions} deleted";
                DeletesOnly.IsEnabled = plan.Deletions > 0;
                AllowDeletes.Visibility = plan.Deletions > 0 ? Visibility.Visible : Visibility.Collapsed;
                AllowDeletes.Content = $"I approve deletion of all {plan.Deletions} listed files";
                EmptyMessage.Visibility = plan.Changes.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                EmptyMessage.Text = "No changes found.";
                Report(plan.Changes.Count == 0 ? "Already up to date." : $"Review {plan.Changes.Count} changes against {head.Substring(0, 8)}. No files have been committed.");
            }
            catch (Exception) when (token.IsCancellationRequested) { Report("Preview cancelled. No files were committed."); }
            catch (Exception ex) { Report("Preview failed. " + ex.Message); }
            finally
            {
                preview.Dispose();
                preview = null;
                UpdateControls();
            }
        }

        private async void CommitClick(object sender, RoutedEventArgs e)
        {
            if (plan == null || committing || preview != null) return;
            var reviewed = plan;
            var repo = _currentProfile.Repo;
            string message = MessageTextBox.Text.Trim();
            if (message.Length == 0) { MessageTextBox.Focus(); Report("Enter a commit message."); return; }
            if (MessageBox.Show(Window.GetWindow(this), repo.DisplayName + Environment.NewLine + Summary.Text +
                Environment.NewLine + "Commit all reviewed changes to this branch?", "Confirm GitHub commit",
                MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes)
            {
                Report("Commit cancelled. The preview is still available.");
                return;
            }

            committing = true;
            OverallProgressBar.IsIndeterminate = true;
            UpdateControls();
            try
            {
                Report("Verifying branch...");
                var client = Client(repo);
                var reference = "heads/" + repo.Branch;
                var before = await client.Git.Reference.Get(repo.Owner, repo.Name, reference);
                reviewed.ValidateCommit(before.Object.Sha, AllowDeletes.IsChecked == true);
                Report("Preparing a single commit...");
                var treeId = await CreateTree(repo, reviewed);
                var commit = await client.Git.Commit.Create(repo.Owner, repo.Name,
                    new NewCommit(message, treeId, new[] { reviewed.Head }));
                // Never force-update. An intervening push must not be overwritten.
                var latest = await client.Git.Reference.Get(repo.Owner, repo.Name, reference);
                reviewed.ValidateCommit(latest.Object.Sha, AllowDeletes.IsChecked == true);
                await client.Git.Reference.Update(repo.Owner, repo.Name, reference, new ReferenceUpdate(commit.Sha, false));
                Report("Committed " + commit.Sha + " to " + repo.DisplayName + ".");
            }
            catch (Exception ex) { Report("Commit could not be confirmed. Preview again to check the branch. " + ex.Message); }
            finally
            {
                plan = null;
                committing = false;
                DeletesOnly.IsChecked = false;
                Changes.ItemsSource = reviewed.Changes;
                OverallProgressBar.IsIndeterminate = false;
                DeletesOnly.IsEnabled = false;
                AllowDeletes.Visibility = Visibility.Collapsed;
                UpdateControls();
            }
        }

        private static async Task<string> CreateTree(GitRepo repo, SyncPlan reviewed)
        {
            var json = await Task.Run(reviewed.TreeJson).ConfigureAwait(false);
            using (var http = new HttpClient(new HttpClientHandler { AllowAutoRedirect = false }))
            using (var body = new StringContent(json, Encoding.UTF8, "application/json"))
            {
                http.DefaultRequestHeaders.UserAgent.ParseAdd("AxialSqlTools");
                http.DefaultRequestHeaders.Authorization = new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", repo.Token);
                string uri = "https://api.github.com/repos/" + Uri.EscapeDataString(repo.Owner) + "/" +
                    Uri.EscapeDataString(repo.Name) + "/git/trees";
                using (var response = await http.PostAsync(uri, body).ConfigureAwait(false))
                {
                    var text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    var result = JObject.Parse(text);
                    if (!response.IsSuccessStatusCode || string.IsNullOrEmpty((string)result["sha"]))
                        throw new InvalidOperationException((string)result["message"] ?? "GitHub could not create the file tree.");
                    return (string)result["sha"];
                }
            }
        }

        private static string SanitizeFileName(string name)
        {
            // Replace invalid filename chars with underscore
            var invalidChars = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(name.Length);
            foreach (var c in name)
            {
                sb.Append(invalidChars.Contains(c) ? '_' : c);
            }

            // Trim trailing dots/spaces
            var result = sb.ToString().TrimEnd(' ');

            return result;
        }

        private static Dictionary<string, string> ScriptDatabase(string connectionString,
            string serverName, string databaseName, CancellationToken token)
        {
            var dacResults = new Dictionary<string, string>();

            string tempRoot = Path.Combine(Path.GetTempPath(), "dac_extract_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempRoot);

            try
            {
                var dac = new DacServices(connectionString);

                var extractOptions = new DacExtractOptions
                {
                    // Matches: /p:ExtractTarget=SchemaObjectType
                    ExtractTarget = DacExtractTarget.SchemaObjectType,
                    // Matches: /p:VerifyExtraction=false
                    VerifyExtraction = false,
                };

                dac.Extract(
                    targetPath: tempRoot,     // folder when ExtractTarget is folder-based
                    databaseName: databaseName,
                    applicationName: "Snapshot-" + databaseName,
                    applicationVersion: new Version(1, 0, 0, 0),
                    applicationDescription: "Automated extract",
                    tables: null,
                    extractOptions: extractOptions,
                    cancellationToken: token
                );

                token.ThrowIfCancellationRequested();
                var files = Directory.EnumerateFiles(tempRoot, "*.sql", SearchOption.AllDirectories)
                                     .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                                     .ToArray();

                if (files.Length == 0)
                    throw new InvalidOperationException("The export contained no SQL scripts. Check the selection and metadata permissions.");

                foreach (var file in files)
                {
                    token.ThrowIfCancellationRequested();
                    var sql = File.ReadAllText(file).Trim();

                    var scriptPath = file.Substring(tempRoot.Length).Replace("\\", "/");

                    if (scriptPath.StartsWith("/Security/"))
                    {
                        if (sql.StartsWith("CREATE LOGIN ["))
                        {
                            //remove autogenerated password
                            sql = Regex.Replace(
                                sql,
                                @"PASSWORD\s*=\s*N?'[^']+'",
                                "PASSWORD = N'<..password..>'",
                                RegexOptions.IgnoreCase);

                        }
                    }

                    var path = $"{serverName}/Databases/{databaseName}{scriptPath}";
                    dacResults.Add(path, sql);

                }

            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Export failed for " + databaseName + ". " + ex.Message, ex);
            }
            finally
            {
                // delete temp folder with all files
                try
                {
                    if (Directory.Exists(tempRoot))
                        Directory.Delete(tempRoot, recursive: true);
                }
                catch
                {
                    // best effort cleanup
                }
            }

            return dacResults;
        }

        private static Dictionary<string, string> ScriptServer(GitHubSyncProfile currentProfile,
            string connectionString, string serverName, CancellationToken token)
        {
            using (var sqlConn = new SqlConnection(connectionString))
            {
                var serverConn = new ServerConnection(sqlConn);
                try { return ExportSettings(new Server(serverConn), currentProfile, serverName, token); }
                finally { serverConn.Disconnect(); }
            }
        }

        private static Dictionary<string, string> ExportSettings(Server server, GitHubSyncProfile currentProfile,
            string serverName, CancellationToken token)
        {
            var options = new ScriptingOptions
            {
                IncludeHeaders = false,
                IncludeIfNotExists = false,
                ScriptSchema = true,
                DriAll = true,
                Indexes = true,
                SchemaQualify = true,
                ScriptBatchTerminator = true,
                IncludeDatabaseContext = false,

                LoginSid = true,
                ExtendedProperties = true,

                EnforceScriptingOptions = true
            };

            var result = new Dictionary<string, string>();

            if (currentProfile.ExportServerConfigValues)
            {

                var md = new StringBuilder();
                md.AppendLine($"# SQL Server Configuration for `{serverName}`");
                md.AppendLine();
                md.AppendLine("| Name | Configured | Minimum | Maximum | Dynamic | Advanced | Description |");
                md.AppendLine("|------|-----------:|--------:|--------:|:-------:|:--------:|-------------|");

                string Esc(string s) =>
                    string.IsNullOrEmpty(s) ? "" : s.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");

                foreach (ConfigProperty prop in server.Configuration.Properties)
                {
                    token.ThrowIfCancellationRequested();
                    md.AppendLine($"| `{Esc(prop.DisplayName)}` | {prop.ConfigValue} | " +
                                  $"{prop.Minimum} | {prop.Maximum} | {(prop.IsDynamic ? "Yes" : "No")} | " +
                                  $"{(prop.IsAdvanced ? "Yes" : "No")} | {Esc(prop.Description)} |");
                }

                var mdPath = $"{serverName}/ServerConfiguration.md";
                result[mdPath] = md.ToString();

                foreach (LinkedServer ls in server.LinkedServers)
                {
                    token.ThrowIfCancellationRequested();
                    var lsScript = ls.Script(options);

                    var safeKey = SanitizeFileName($"{ls.Name}.sql");

                    var path = $"{serverName}/ServerObjects/LinkedServers/{safeKey}";

                    result.Add(path, string.Join(Environment.NewLine, lsScript.Cast<string>()));

                }

            }

            if (currentProfile.ExportServerJobs)
            {
                foreach (Job job in server.JobServer.Jobs)
                {
                    token.ThrowIfCancellationRequested();
                    var jobScript = job.Script(options);

                    var safeKey = SanitizeFileName($"{job.Name}.sql");

                    var path = $"{serverName}/SQLServerAgent/Jobs/{safeKey}";

                    result.Add(path, string.Join(Environment.NewLine, jobScript.Cast<string>()));

                }

                foreach (Operator agentOperator in server.JobServer.Operators)
                {
                    token.ThrowIfCancellationRequested();
                    var safeKey = SanitizeFileName($"{agentOperator.Name}.sql");
                    var opScript = agentOperator.Script(options);
                    var path = $"{serverName}/SQLServerAgent/Operators/{safeKey}";
                    result.Add(path, string.Join(Environment.NewLine, opScript.Cast<string>()));
                }

                foreach (Alert alert in server.JobServer.Alerts)
                {
                    token.ThrowIfCancellationRequested();
                    var safeKey = SanitizeFileName($"{alert.Name}.sql");
                    var opScript = alert.Script(options);
                    var path = $"{serverName}/SQLServerAgent/Alerts/{safeKey}";
                    result.Add(path, string.Join(Environment.NewLine, opScript.Cast<string>()));
                }

                foreach (JobCategory jobCat in server.JobServer.JobCategories)
                {
                    token.ThrowIfCancellationRequested();
                    var safeKey = SanitizeFileName($"{jobCat.Name}.sql");
                    var opScript = jobCat.Script(options);
                    var path = $"{serverName}/SQLServerAgent/JobCategories/{safeKey}";
                    result.Add(path, string.Join(Environment.NewLine, opScript.Cast<string>()));
                }

            }

            if (currentProfile.ExportServerLoginsAndPermissions)
            {

                foreach (Login login in server.Logins)
                {
                    token.ThrowIfCancellationRequested();
                    var lines = login.Script(options).Cast<string>().ToList();

                    // Replace any "PASSWORD = ..." clause with a static password
                    for (int i = 0; i < lines.Count; i++)
                    {
                        lines[i] = System.Text.RegularExpressions.Regex.Replace(
                            lines[i],
                            @"PASSWORD\s*=\s*[^,]+", // match PASSWORD = <something>
                            "PASSWORD = '<..password..>'" // static replacement
                        );
                    }

                    var loginScript = string.Join(Environment.NewLine, lines);

                    var safeKey = SanitizeFileName($"{login.Name}.sql");

                    var path = $"{serverName}/Security/Logins/{safeKey}";
                    result.Add(path, loginScript);

                }
            }
            return result;
        }
    }
}
