namespace AxialSqlTools
{
    using Microsoft.Data.SqlClient;
    using System;
    using System.Diagnostics;
    using System.IO;
    using System.Linq;
    using System.Threading.Tasks;
    using System.Windows.Controls.Primitives;
    using System.Net.Http;
    using System.Threading;
    using System.Windows;
    using System.Windows.Controls;
    using System.Collections.ObjectModel;
    using System.Windows.Media;
    using System.Windows.Navigation;
    using static AxialSqlTools.AxialSqlToolsPackage;

    /// <summary>
    /// Interaction logic for SettingsWindowControl.
    /// </summary>
    public partial class SettingsWindowControl : UserControl
    {
        private const string QueryHistoryStorageModeDatabase = "Database";
        private const string QueryHistoryStorageModeTextFiles = "TextFiles";
        private const string QueryHistoryStorageModeDisabled = "Disabled";

        private string _queryHistoryConnectionString;
        private bool _settingsLoaded;
        private CancellationTokenSource authorization;
        private readonly System.Collections.Generic.HashSet<TabItem> changed =
            new System.Collections.Generic.HashSet<TabItem>();
        private CancellationTokenSource transfer;
        private TemplateDownload reviewed;
        private string _savedGitHubToken = string.Empty;
        private SettingsManager.GoogleSheetsSettings _googleSheetsDraft;
        private SettingsManager.GoogleSheetsSettings _googleSheetsAtLoad;
        private SettingsManager.SnippetSettings _snippetsAtLoad;
        private readonly ToolWindowThemeController _themeController;
        private bool updateResultSubscribed;
        private ObservableCollection<SettingsManager.ConnectionColorRule> _connectionColorRules;

        /// <summary>
        /// Initializes a new instance of the <see cref="SettingsWindowControl"/> class.
        /// </summary>
        public SettingsWindowControl()
        {
            this.InitializeComponent();

            _connectionColorRules = new ObservableCollection<SettingsManager.ConnectionColorRule>();
            ConnectionColorRulesListView.ItemsSource = _connectionColorRules;

            _themeController = new ToolWindowThemeController(this, ApplyThemeBrushResources);

            this.Loaded += UserControl_Loaded;
            this.Unloaded += UserControl_Unloaded;
            SettingsTabs.AddHandler(TextBoxBase.TextChangedEvent, new TextChangedEventHandler(FieldTextChanged), true);
            SettingsTabs.AddHandler(ButtonBase.ClickEvent, new RoutedEventHandler(OptionClicked), true);
            SettingsTabs.AddHandler(Selector.SelectionChangedEvent, new SelectionChangedEventHandler(SelectionChanged), true);
            SMTP_Password.PasswordChanged += PasswordChanged;
            GoogleSheetsClientSecret.PasswordChanged += PasswordChanged;
            Formatter.AddHandler(ToggleButton.CheckedEvent, new RoutedEventHandler(FormatterOptionChanged));
            Formatter.AddHandler(ToggleButton.UncheckedEvent, new RoutedEventHandler(FormatterOptionChanged));
        }

        private void UserControl_Loaded(object sender, System.Windows.RoutedEventArgs e)
        {
            SubscribeToUpdateResultChanges();
            if (!_settingsLoaded)
                LoadSavedSettings();
        }

        private void UserControl_Unloaded(object sender, System.Windows.RoutedEventArgs e)
        {
            UnsubscribeFromUpdateResultChanges();
            transfer?.Cancel();
            CancelAuthorization(sender, e);
        }

        private void SearchSettings(object sender, TextChangedEventArgs e)
        {
            if (SettingsTabs == null) return;
            var words = SettingsSearch.Text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            TabItem first = null;
            foreach (TabItem item in SettingsTabs.Items)
            {
                if (item.Tag == null) continue; // Only the categories exposed by this release.
                string keywords = item.Header + " " + item.Tag;
                bool match = words.All(word => keywords.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0);
                item.Visibility = match ? Visibility.Visible : Visibility.Collapsed;
                if (match && first == null) first = item;
            }
            if (!(SettingsTabs.SelectedItem is TabItem selected) || selected.Visibility != Visibility.Visible)
                SettingsTabs.SelectedItem = first;
            SettingsTabs.Visibility = first == null ? Visibility.Collapsed : Visibility.Visible;
            NoMatches.Visibility = first == null ? Visibility.Visible : Visibility.Collapsed;
        }

        private void ClearSearch(object sender, RoutedEventArgs e)
        {
            SettingsSearch.Clear();
            SettingsSearch.Focus();
        }

        private void FieldTextChanged(object sender, TextChangedEventArgs e)
        {
            // Generated cells can be rebound while scrolling. Only an edit should mark the grid dirty.
            if (e.OriginalSource is TextBox box && !box.IsReadOnly && box != SampleServer && box != SampleDatabase &&
                (box.IsKeyboardFocusWithin || !string.IsNullOrEmpty(box.Name)))
                MarkDirty();
        }

        private void PasswordChanged(object sender, RoutedEventArgs e) => MarkDirty();

        private void FormatterOptionChanged(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource is CheckBox) MarkDirty();
        }

        private void OptionClicked(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource is CheckBox option && option != OverwriteTemplates) MarkDirty();
        }

        private void SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (e.OriginalSource is ComboBox) MarkDirty();
            if (e.OriginalSource == SettingsTabs) UpdateButtons();
        }

        private void MarkDirty(TabItem category = null)
        {
            if (!_settingsLoaded) return;
            category = category ?? SettingsTabs.SelectedItem as TabItem;
            if (category == null) return;
            if (changed.Add(category)) category.Header = category.Header + " *";
            if (category == ColorSettingsTab) MatchSummary.Text = "";
            SaveStatus.Text = "Unsaved changes";
            UpdateButtons();
        }

        private void ClearChanged(TabItem category)
        {
            if (changed.Remove(category)) category.Header = category.Header.ToString().TrimEnd(' ', '*');
        }

        private void UpdateButtons()
        {
            SaveAllButton.IsEnabled = _settingsLoaded && changed.Count > 0 && authorization == null;
            DiscardButton.IsEnabled = changed.Count > 0 && transfer == null && authorization == null;
            RevertCategoryButton.IsEnabled = DiscardButton.IsEnabled && changed.Contains(SettingsTabs.SelectedItem as TabItem);
        }

        private void RevertCategory(object sender, RoutedEventArgs e)
        {
            var category = SettingsTabs.SelectedItem as TabItem;
            if (category == null || !changed.Contains(category)) return;
            _settingsLoaded = false;
            try
            {
                LoadCategories(category);
                ClearChanged(category);
                SaveStatus.Text = changed.Count == 0 ? "Category restored" : "Other categories have unsaved changes";
            }
            catch (Exception ex) { SaveStatus.Text = "Unable to restore this category. " + ex.Message; }
            finally { _settingsLoaded = true; UpdateButtons(); }
        }

        private void ClearMatch(object sender, RoutedEventArgs e)
        {
            if (MatchSummary != null) MatchSummary.Text = "";
        }

        private void TestRules(object sender, RoutedEventArgs e)
        {
            ConnectionColorRulesListView.CommitEdit(DataGridEditingUnit.Cell, true);
            ConnectionColorRulesListView.CommitEdit(DataGridEditingUnit.Row, true);
            var color = GridAccess.FindMatchingConnectionColor(SampleServer.Text.Trim(), SampleDatabase.Text.Trim(),
                _connectionColorRules, out int position);
            MatchSummary.Text = color.HasValue
                ? "Rule " + position + " wins. Tab and status bar color " + _connectionColorRules[position - 1].StatusBarColor
                : "No enabled rule matches this server and database.";
        }

        private void SubscribeToUpdateResultChanges()
        {
            if (updateResultSubscribed)
            {
                return;
            }

            UpdateChecker.LastUpdateResultChanged += UpdateChecker_LastUpdateResultChanged;
            updateResultSubscribed = true;
        }

        private void UnsubscribeFromUpdateResultChanges()
        {
            if (!updateResultSubscribed)
            {
                return;
            }

            UpdateChecker.LastUpdateResultChanged -= UpdateChecker_LastUpdateResultChanged;
            updateResultSubscribed = false;
        }

        private void ApplyThemeBrushResources()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            SqlEditorSupport.ApplyTheme(QueryHistoryCreateScript, this, useHostColors: true);

            ApplyGoogleSheetsAuthorizationBrush();
        }

        private Brush GetThemedStatusBrush(bool isSuccess)
        {
            string key = isSuccess ? "AxialThemeStatusSuccessBrush" : "AxialThemeStatusErrorBrush";
            return Resources[key] as Brush
                ?? (isSuccess ? new SolidColorBrush(Color.FromRgb(0x10, 0x7C, 0x10)) : new SolidColorBrush(Color.FromRgb(0xA1, 0x26, 0x0D)));
        }

        private void ApplyGoogleSheetsAuthorizationBrush()
        {
            if (GoogleSheetsRefreshTokenLabel == null)
            {
                return;
            }

            bool isAuthorized = GoogleSheetsRefreshTokenLabel.Text.StartsWith("Authorized", StringComparison.OrdinalIgnoreCase);
            GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(isAuthorized);
        }

        private void LoadCategories(TabItem only = null)
        {
            if (only == null || only == GeneralTab)
            {
                var generalSettings = SettingsManager.GetGeneralSettings();
                UseTransactionWarning.IsChecked = generalSettings.useTransactionWarning;
                UseAlwaysEncryptedWarning.IsChecked = generalSettings.useAlwaysEncryptedWarning;
                UsePreciseExecutionTime.IsChecked = generalSettings.usePreciseExecutionTime;
                AlignNumericValuesToRight.IsChecked = generalSettings.alignNumericValuesToRight;
                SelectQuotedStringOnDoubleClick.IsChecked = generalSettings.selectQuotedStringOnDoubleClick;
            }
            if (only == null || only == TemplatesTab)
            {
                ResetDownload();
                ScriptFolder.Text = SettingsManager.GetTemplatesFolder();
                UpdateTemplatesFolderStatus();
            }
            if (only == null || only == SnippetsTab)
            {
                DisplaySnippets(SettingsManager.GetSnippetSettings());
                var asteriskSettings = SettingsManager.GetAsteriskExpansionSettings();
                UseAsteriskExpansion.IsChecked = asteriskSettings.useAsteriskExpansion;
                AsteriskExpansionTriggerMode.SelectedValue = asteriskSettings.triggerKey.ToString();
            }
            if (only == null || only == HistoryTab)
            {
                _queryHistoryConnectionString = SettingsManager.GetQueryHistoryConnectionString();
                QueryHistoryTableName.Text = SettingsManager.GetQueryHistoryTableName();
                QueryHistoryTextFilesInfo.Text = SettingsManager.GetQueryHistoryTextFileFolder();
                SelectQueryHistoryStorageType(SettingsManager.GetQueryHistoryStorageMode());
                UpdateQueryHistoryStorageControls();
                UpdateQueryHistoryConnectionDetails();

                RefreshQueryHistoryCreateScript();
            }
            if (only == null || only == SmtpSettingsTab)
            {
                MyEmailAddress.Text = SettingsManager.GetMyEmail();

                SettingsManager.SmtpSettings smtpSettings = SettingsManager.GetSmtpSettings();

                SMTP_Server.Text = smtpSettings.ServerName;
                SMTP_Port.Text = smtpSettings.Port.ToString();
                SMTP_UserName.Text = smtpSettings.Username;
                SMTP_Password.Password = smtpSettings.Password;
                SMTP_EnableSSL.IsChecked = smtpSettings.EnableSsl;
            }
            if (only == null || only == FormatTab)
            {
                Formatter.LoadOptions(SettingsManager.GetTSqlCodeFormatSettings(), FormatOptionsControl.Example);
            }
            if (only == null || only == ExcelTab)
            {
                // Excel export settings
                var excelSettings = SettingsManager.GetExcelExportSettings();
                ExcelExportIncludeSourceQuery.IsChecked = excelSettings.includeSourceQuery;
                ExcelExportAddAutoFilter.IsChecked = excelSettings.addAutofilter;
                ExcelExportBoolsAsNumbers.IsChecked = excelSettings.exportBoolsAsNumbers;
                ExcelExportDefaultDirectory.Text = excelSettings.defaultDirectory;
                ExcelExportDefaultFilename.Text = excelSettings.defaultFileName;
            }
            if (only == null || only == SheetsTab)
            {
                CancelAuthorization(this, null);
                var googleSettings = SettingsManager.GetGoogleSheetsSettings();
                _googleSheetsAtLoad = _googleSheetsDraft = googleSettings;
                GoogleSheetsIncludeSourceQuery.IsChecked = googleSettings.includeSourceQuery;
                GoogleSheetsExportBoolsAsNumbers.IsChecked = googleSettings.exportBoolsAsNumbers;
                GoogleSheetsDefaultSpreadsheetName.Text = googleSettings.defaultSpreadsheetName;
                GoogleSheetsClientId.Text = googleSettings.clientId;
                GoogleSheetsClientSecret.Password = googleSettings.clientSecret;
                UpdateGoogleSheetsStatus(googleSettings.refreshToken);
            }
            if (only == null || only == ExecutionTab)
            {
                WarnWhenRunningFatalAction.IsChecked = SettingsManager.GetWarnWhenRunningFatalAction();
            }
            if (only == null || only == UpdatesTab)
            {
                EnableUpdateChecks.IsChecked = SettingsManager.GetEnableUpdateChecks();
                UpdateUpdateStatus();
            }
            if (only == null || only == ColorSettingsTab)
            {
                LoadConnectionColorRules();
                NewRuleServerPattern.Clear();
                NewRuleDatabasePattern.Clear();
                NewRuleColorPreview.Background = new SolidColorBrush(Color.FromRgb(0xFF, 0x44, 0x44));
                MatchSummary.Text = "";
            }
        }

        private void LoadSavedSettings()
        {
            foreach (var item in changed.ToArray()) ClearChanged(item);
            SaveStatus.Text = string.Empty;
            _settingsLoaded = false;
            SaveAllButton.IsEnabled = false;
            try
            {

                LoadCategories();
                _settingsLoaded = true;

            }
            catch (Exception ex)
            {
                _logger.Error(ex, "An exception occurred while loading settings");

                string msg = $"Error message: {ex.Message} \nInnerException: {ex.InnerException}";
                MessageBox.Show(msg, "Error");
            }

            GitHubToken.Password = string.Empty;
            try
            {
                GitHubToken.Password = WindowsCredentialHelper.LoadToken("AxialSqlTools_GitHubToken");
            }
            catch 
            {
                // No credential has been saved, or Credential Manager is unavailable.
            }
            _savedGitHubToken = GitHubToken.Password;
            UpdateButtons();

        }

        private void UpdateQueryHistoryConnectionDetails()
        {

            if (string.IsNullOrWhiteSpace(_queryHistoryConnectionString))
            {
                Label_QueryHistoryConnectionInfo.Text = " < not configured > ";
            }
            else
            {
                try
                {

                    SqlConnectionStringBuilder builder = new SqlConnectionStringBuilder(_queryHistoryConnectionString);

                    string msg = string.Format("Server: {0}; Database: {1}; User ID: {2}", builder.DataSource, builder.InitialCatalog, builder.UserID);

                    Label_QueryHistoryConnectionInfo.Text = msg;

                }
                catch (Exception ex)
                {
                    Label_QueryHistoryConnectionInfo.Text = ex.Message;
                }
            }

        }

        private void TemplateLocationChanged(object sender, TextChangedEventArgs e)
        {
            if (TransferReview == null) return;
            ResetDownload();
            TemplatesFolderStatus.Visibility = Visibility.Collapsed;
        }

        private void ResetDownload()
        {
            reviewed = null;
            TransferReview.Visibility = Visibility.Collapsed;
            TemplateFiles.ItemsSource = null;
            TemplateStatus.Text = string.Empty;
            OverwriteTemplates.IsChecked = false;
        }

        private void SetTransferBusy(bool busy)
        {
            TemplateLocation.IsEnabled = ReviewTemplates.IsEnabled = TransferReview.IsEnabled = !busy;
            CancelTransfer.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
            UpdateButtons();
        }

        private void CancelTransfer_Click(object sender, RoutedEventArgs e) => transfer?.Cancel();

        private async void ReviewTemplates_Click(object sender, RoutedEventArgs e)
        {
            if (transfer != null) return;
            ResetDownload();
            string folder = ScriptFolder.Text.Trim();
            using (var request = new CancellationTokenSource())
            {
                transfer = request;
                SetTransferBusy(true);
                TemplateStatus.Text = "Downloading the query library for review...";
                try
                {
                    if (string.IsNullOrEmpty(folder) || !Path.IsPathRooted(folder))
                        throw new ArgumentException("Choose a full path for the templates folder.");
                    using (var client = new HttpClient { MaxResponseContentBufferSize = 64 * 1024 * 1024 })
                    {
                        client.DefaultRequestHeaders.UserAgent.ParseAdd("AxialSqlTools/1.0");
                        using (var response = await client.GetAsync("https://github.com/Axial-SQL/AxialSqlTools/archive/main.zip", request.Token))
                        {
                            response.EnsureSuccessStatusCode();
                            using (var stream = await response.Content.ReadAsStreamAsync())
                                reviewed = await Task.Run(() => TemplateDownload.Review(stream, folder, request.Token), request.Token);
                        }
                    }
                    request.Token.ThrowIfCancellationRequested();
                    TemplateFiles.ItemsSource = reviewed.Summary.ToArray();
                    TemplateStatus.Text = $"{reviewed.Count} scripts for {reviewed.Destination}  |  {reviewed.Conflicts} existing files skipped by default.";
                    OverwriteTemplates.Visibility = reviewed.Conflicts > 0 ? Visibility.Visible : Visibility.Collapsed;
                    TransferReview.Visibility = Visibility.Visible;
                }
                catch (OperationCanceledException) when (request.IsCancellationRequested)
                {
                    TemplateStatus.Text = "Review canceled. No files written.";
                }
                catch (Exception ex) { TemplateStatus.Text = "Could not review scripts. " + ex.Message; }
                finally { transfer = null; SetTransferBusy(false); }
            }
        }

        private async void InstallTemplates_Click(object sender, RoutedEventArgs e)
        {
            if (transfer != null || reviewed == null) return;
            var plan = reviewed;
            bool replace = OverwriteTemplates.IsChecked == true;
            ResetDownload();
            using (var request = new CancellationTokenSource())
            {
                transfer = request;
                SetTransferBusy(true);
                TemplateStatus.Text = "Installing scripts...";
                var progress = new Progress<int>(written =>
                {
                    if (transfer == request) TemplateStatus.Text = $"Installed {written} scripts...";
                });
                try
                {
                    int written = await Task.Run(() => plan.Install(replace, progress, request.Token), request.Token);
                    TemplateStatus.Text = $"Installed {written} scripts in {plan.Destination}  |  {plan.Count - written} skipped. Refresh Templates to reload the menu.";
                    TemplatesFolderStatus.Visibility = Visibility.Collapsed;
                }
                catch (OperationCanceledException) { TemplateStatus.Text = "Canceled. Completed scripts were kept."; }
                catch (Exception ex) { TemplateStatus.Text = "Installation stopped. Completed scripts were kept. " + ex.Message; }
                finally { transfer = null; SetTransferBusy(false); }
            }
        }

        private void DisplaySnippets(SettingsManager.SnippetSettings settings)
        {
            _snippetsAtLoad = settings;
            UseSnippets.IsChecked = settings.useSnippets;
            SnippetFolder.Text = settings.snippetFolder;
            SnippetReplaceMode.SelectedValue = settings.replaceKey.ToString();
        }

        // Snippet Manager can save the same section while this tab stays open.
        // Apply only fields changed here, retaining its cursor marker and other edits.
        private SettingsManager.SnippetSettings MergeSnippetChanges()
        {
            var latest = SettingsManager.GetSnippetSettings();
            bool enabled = UseSnippets.IsChecked.GetValueOrDefault();
            var trigger = GetSelectedSnippetReplaceKey();
            if (enabled != _snippetsAtLoad.useSnippets) latest.useSnippets = enabled;
            if (trigger != _snippetsAtLoad.replaceKey) latest.replaceKey = trigger;
            if (SnippetFolder.Text != _snippetsAtLoad.snippetFolder) latest.snippetFolder = SnippetFolder.Text;
            return latest;
        }

        private SettingsManager.SnippetReplaceKey GetSelectedSnippetReplaceKey()
        {
            var selectedValue = SnippetReplaceMode.SelectedValue as string;
            if (Enum.TryParse(selectedValue, out SettingsManager.SnippetReplaceKey key))
            {
                return key;
            }

            return _snippetsAtLoad.replaceKey;
        }

        private SettingsManager.SnippetReplaceKey GetSelectedAsteriskExpansionTriggerKey()
        {
            var selectedValue = AsteriskExpansionTriggerMode.SelectedValue as string;
            if (Enum.TryParse(selectedValue, out SettingsManager.SnippetReplaceKey key))
            {
                return key;
            }

            return SettingsManager.SnippetReplaceKey.Tab;
        }

        private void SaveAllSettings_Click(object sender, RoutedEventArgs e)
        {
            if (!_settingsLoaded || authorization != null)
                return;

            if (!int.TryParse(SMTP_Port.Text, out int smtpPort) || smtpPort < 1 || smtpPort > 65535)
            {
                SettingsSearch.Clear();
                SettingsTabs.SelectedItem = SmtpSettingsTab;
                MessageBox.Show("Enter an SMTP port between 1 and 65535.", "Invalid settings",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                SMTP_Port.Focus();
                SMTP_Port.SelectAll();
                return;
            }

            bool pendingRule = !string.IsNullOrWhiteSpace(NewRuleServerPattern.Text) || !string.IsNullOrWhiteSpace(NewRuleDatabasePattern.Text);
            var blankRule = _connectionColorRules.FirstOrDefault(r => string.IsNullOrWhiteSpace(r.ServerNamePattern)
                && string.IsNullOrWhiteSpace(r.DatabaseNamePattern));
            if (pendingRule || blankRule != null)
            {
                SettingsSearch.Clear();
                SettingsTabs.SelectedItem = ColorSettingsTab;
                if (blankRule != null)
                {
                    ConnectionColorRulesListView.SelectedItem = blankRule;
                    ConnectionColorRulesListView.ScrollIntoView(blankRule);
                }
                SaveStatus.Text = pendingRule ? "Add or clear the pending color rule before saving."
                    : "Enter a server or database pattern for the selected rule, or remove it.";
                return;
            }

            var snippets = MergeSnippetChanges();
            var google = BuildGoogleSheetsSettings();
            // An in-flight export can rotate the refresh token. A fresh authorization
            // made in this tab is explicit and must take precedence over a rotation.
            if (ReferenceEquals(_googleSheetsAtLoad, _googleSheetsDraft))
            {
                var latest = SettingsManager.GetGoogleSheetsSettings();
                if (latest.clientId == google.clientId && latest.clientSecret == google.clientSecret)
                    google.refreshToken = latest.refreshToken;
            }

            var settings = new SettingsManager.WindowSettings
            {
                General = new SettingsManager.GeneralSettings
                {
                    useTransactionWarning = UseTransactionWarning.IsChecked.GetValueOrDefault(),
                    useAlwaysEncryptedWarning = UseAlwaysEncryptedWarning.IsChecked.GetValueOrDefault(),
                    usePreciseExecutionTime = UsePreciseExecutionTime.IsChecked.GetValueOrDefault(),
                    alignNumericValuesToRight = AlignNumericValuesToRight.IsChecked.GetValueOrDefault(),
                    selectQuotedStringOnDoubleClick = SelectQuotedStringOnDoubleClick.IsChecked.GetValueOrDefault()
                },
                TemplatesFolder = ScriptFolder.Text,
                Snippets = snippets,
                AsteriskExpansion = new SettingsManager.AsteriskExpansionSettings
                {
                    useAsteriskExpansion = UseAsteriskExpansion.IsChecked.GetValueOrDefault(),
                    triggerKey = GetSelectedAsteriskExpansionTriggerKey()
                },
                QueryHistoryConnectionString = _queryHistoryConnectionString,
                QueryHistoryTableName = QueryHistoryTableName.Text,
                QueryHistoryStorageMode = GetSelectedQueryHistoryStorageType(),
                MyEmail = MyEmailAddress.Text,
                Smtp = new SettingsManager.SmtpSettings
                {
                    ServerName = SMTP_Server.Text,
                    Port = smtpPort,
                    Username = SMTP_UserName.Text,
                    Password = SMTP_Password.Password,
                    EnableSsl = SMTP_EnableSSL.IsChecked.GetValueOrDefault()
                },
                CodeFormat = Formatter.ReadOptions(),
                ExcelExport = new SettingsManager.ExcelExportSettings
                {
                    includeSourceQuery = ExcelExportIncludeSourceQuery.IsChecked.GetValueOrDefault(),
                    addAutofilter = ExcelExportAddAutoFilter.IsChecked.GetValueOrDefault(),
                    exportBoolsAsNumbers = ExcelExportBoolsAsNumbers.IsChecked.GetValueOrDefault(),
                    defaultDirectory = ExcelExportDefaultDirectory.Text,
                    defaultFileName = ExcelExportDefaultFilename.Text
                },
                GoogleSheets = google,
                ConnectionColorRules = new System.Collections.Generic.List<SettingsManager.ConnectionColorRule>(_connectionColorRules),
                WarnWhenRunningFatalAction = WarnWhenRunningFatalAction.IsChecked == true,
                EnableUpdateChecks = EnableUpdateChecks.IsChecked.GetValueOrDefault(true)
            };

            if (!SaveSettings(() => SettingsManager.SaveWindowSettings(settings)))
                return;

            DisplaySnippets(settings.Snippets);
            _googleSheetsAtLoad = _googleSheetsDraft = settings.GoogleSheets;
            UpdateGoogleSheetsStatus(_googleSheetsDraft.refreshToken);
            UpdateTemplatesFolderStatus();
            RefreshQueryHistoryCreateScript();
            GridAccess.ColorAllDocumentTabs();
            GridAccess.ScheduleReapplyAllTabColors();

            // The hidden GitHub tab uses Credential Manager, not settings.json.
            // Leave its credential alone unless it was explicitly edited.
            if (!string.Equals(GitHubToken.Password, _savedGitHubToken, StringComparison.Ordinal))
            {
                try
                {
                    WindowsCredentialHelper.SaveToken("AxialSqlTools_GitHubToken", "AxialSqlTools_GitHubToken", GitHubToken.Password);
                    _savedGitHubToken = GitHubToken.Password;
                }
                catch (Exception ex)
                {
                    SettingsFileStore.ReportSaveFailure(ex);
                    MessageBox.Show("Settings were saved, but the GitHub token could not be saved to Windows Credential Manager. Please try again.",
                        "GitHub token not saved", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }

            foreach (var item in changed.ToArray()) ClearChanged(item);
            SaveStatus.Text = "Settings saved";
            UpdateButtons();
        }

        private void DiscardChanges_Click(object sender, RoutedEventArgs e)
        {
            LoadSavedSettings();
        }

        private bool SaveSettings(Func<bool> save)
        {
            try
            {
                if (save())
                {
                    return true;
                }
            }
            catch (Exception ex)
            {
                SettingsFileStore.ReportSaveFailure(ex);
            }

            MessageBox.Show(SettingsManager.LastSaveError ?? "The settings could not be saved. Please try again.",
                "Settings not saved", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }

        private void UpdateTemplatesFolderStatus()
        {
            bool available = Directory.Exists(SettingsManager.GetTemplatesFolder());
            TemplatesFolderStatus.Text = available ? string.Empty
                : "The templates folder is currently unavailable or has not been created. The configured path is retained.";
            TemplatesFolderStatus.Visibility = available ? Visibility.Collapsed : Visibility.Visible;
        }

        private void buttonWikiPage_Click(object sender, RequestNavigateEventArgs e)
        {
            e.Handled = true;
            try { Process.Start(new ProcessStartInfo(e.Uri.AbsoluteUri) { UseShellExecute = true }); }
            catch (Exception ex) { SaveStatus.Text = "Unable to open documentation. " + ex.Message; }
        }

        private void button_CheckUpdates_Click(object sender, RoutedEventArgs e)
        {
            UpdateChecker.CheckNow(AxialSqlToolsPackage.PackageInstance, ignoreSettings: true);
            UpdateUpdateStatus();
        }

        private void UpdateChecker_LastUpdateResultChanged()
        {
            try
            {
                Dispatcher.BeginInvoke(new Action(UpdateUpdateStatus));
            }
            catch
            {
            }
        }

        private void UpdateUpdateStatus()
        {
            if (UpdateCheckStatus != null)
            {
                UpdateCheckStatus.Text = UpdateChecker.LastUpdateResult;
            }
        }

        private void button_AuthorizeGoogleSheets_Click(object sender, RoutedEventArgs e)
        {
            if (authorization != null) return;
            var settings = BuildGoogleSheetsSettings();
            if (!settings.HasClientConfiguration())
            {
                GoogleSheetsRefreshTokenLabel.Text = "Enter the client ID and secret first.";
                GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(false);
                return;
            }
            try
            {
                string address = GoogleSheetsExport.BuildAuthorizationUrl(settings);
                Process.Start(new ProcessStartInfo(address) { UseShellExecute = true });
                AuthorizationCode.Clear();
                AuthorizationPanel.Visibility = Visibility.Visible;
                AuthorizationCode.Focus();
            }
            catch (Exception ex)
            {
                GoogleSheetsRefreshTokenLabel.Text = "Unable to open the browser. " + ex.Message;
                GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(false);
            }
        }

        private void CancelAuthorization(object sender, RoutedEventArgs e)
        {
            authorization?.Cancel();
            AuthorizationCode.Clear();
            AuthorizationPanel.Visibility = Visibility.Collapsed;
        }

        private async void VerifyAuthorization(object sender, RoutedEventArgs e)
        {
            if (authorization != null) return;
            var settings = BuildGoogleSheetsSettings();
            string code = AuthorizationCode.Password.Trim();
            if (code.Length == 0)
            {
                AuthorizationCode.Focus();
                return;
            }
            using (var request = new CancellationTokenSource())
            {
                authorization = request;
                UpdateButtons();
                button_AuthorizeGoogleSheets.IsEnabled = CompleteAuthorization.IsEnabled = AuthorizationCode.IsEnabled = false;
                GoogleSheetsRefreshTokenLabel.Text = "Verifying code...";
                GoogleSheetsRefreshTokenLabel.SetResourceReference(TextBlock.ForegroundProperty, "AxialThemeForegroundBrush");
                try
                {
                    var authResult = await GoogleSheetsExport.ExchangeAuthorizationCodeAsync(settings, code, request.Token);
                    request.Token.ThrowIfCancellationRequested();
                    if (string.IsNullOrWhiteSpace(authResult.RefreshToken))
                        throw new InvalidOperationException("Google did not return a refresh token. Authorize the app again.");

                    settings.refreshToken = authResult.RefreshToken;
                    _googleSheetsDraft = settings;
                    MarkDirty(SheetsTab);
                    UpdateGoogleSheetsStatus(settings.refreshToken);
                    GoogleSheetsRefreshTokenLabel.Text = "Authorized. Save to keep changes.";
                    AuthorizationPanel.Visibility = Visibility.Collapsed;
                }
                catch (OperationCanceledException) when (request.IsCancellationRequested)
                {
                    UpdateGoogleSheetsStatus(BuildGoogleSheetsSettings().refreshToken);
                }
                catch (Exception ex)
                {
                    GoogleSheetsRefreshTokenLabel.Text = "Authorization failed. " + ex.Message;
                    GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(false);
                }
                finally
                {
                    AuthorizationCode.Clear();
                    authorization = null;
                    button_AuthorizeGoogleSheets.IsEnabled = CompleteAuthorization.IsEnabled = AuthorizationCode.IsEnabled = true;
                    UpdateButtons();
                }
            }
        }

        private SettingsManager.GoogleSheetsSettings BuildGoogleSheetsSettings()
        {
            return new SettingsManager.GoogleSheetsSettings
            {
                includeSourceQuery = GoogleSheetsIncludeSourceQuery.IsChecked.GetValueOrDefault(false),
                exportBoolsAsNumbers = GoogleSheetsExportBoolsAsNumbers.IsChecked.GetValueOrDefault(false),
                defaultSpreadsheetName = GoogleSheetsDefaultSpreadsheetName.Text,
                clientId = GoogleSheetsClientId.Text,
                clientSecret = GoogleSheetsClientSecret.Password,
                refreshToken = _googleSheetsDraft != null
                    && string.Equals(_googleSheetsDraft.clientId, GoogleSheetsClientId.Text, StringComparison.Ordinal)
                    && string.Equals(_googleSheetsDraft.clientSecret, GoogleSheetsClientSecret.Password, StringComparison.Ordinal)
                        ? _googleSheetsDraft.refreshToken : string.Empty
            };
        }

        private void GoogleSheetsCredentialsChanged(object sender, RoutedEventArgs e)
        {
            if (AuthorizationPanel != null) CancelAuthorization(sender, e);
            if (_settingsLoaded)
                UpdateGoogleSheetsStatus(BuildGoogleSheetsSettings().refreshToken);
        }

        private void UpdateGoogleSheetsStatus(string refreshToken)
        {
            if (string.IsNullOrWhiteSpace(refreshToken))
            {
                GoogleSheetsRefreshTokenLabel.Text = "Not authorized";
                GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(false);
            }
            else
            {
                GoogleSheetsRefreshTokenLabel.Text = "Authorized";
                GoogleSheetsRefreshTokenLabel.Foreground = GetThemedStatusBrush(true);
            }
        }

        private void Button_SelectDatabaseFromObjectExplorer_Click(object sender, RoutedEventArgs e)
        {

            try
            {
                var ci = ScriptFactoryAccess.GetCurrentConnectionInfoFromObjectExplorer();
                if (string.IsNullOrWhiteSpace(ci?.FullConnectionString))
                {
                    SaveStatus.Text = "Select the target database in Object Explorer first.";
                    return;
                }
                _queryHistoryConnectionString = ci.FullConnectionString;
                MarkDirty();
                UpdateQueryHistoryConnectionDetails();
            }
            catch (Exception ex) { SaveStatus.Text = "Unable to read the selected connection. " + ex.Message; }
        }

        private void BrowseButton_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.Description = "Select templates folder";
                dialog.ShowNewFolderButton = true;

                // Show the dialog and check if the user selected a folder
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    // Set the selected folder path to the TextBox
                    ScriptFolder.Text = dialog.SelectedPath;
                }
            }
        }

        private void SnippetsBrowseButton_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new System.Windows.Forms.FolderBrowserDialog())
            {
                dialog.Description = "Select snippets folder";
                dialog.ShowNewFolderButton = true;

                // Show the dialog and check if the user selected a folder
                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    // Set the selected folder path to the TextBox
                    SnippetFolder.Text = dialog.SelectedPath;
                }
            }
        }

        private string GetSelectedQueryHistoryStorageType()
        {
            if (QueryHistoryStorageType.SelectedItem is ComboBoxItem item)
            {
                return item.Tag?.ToString() ?? QueryHistoryStorageModeDatabase;
            }

            return QueryHistoryStorageModeDatabase;
        }

        private void SelectQueryHistoryStorageType(string storageType)
        {
            string mode = string.IsNullOrWhiteSpace(storageType) ? QueryHistoryStorageModeDatabase : storageType;

            foreach (var obj in QueryHistoryStorageType.Items)
            {
                if (obj is ComboBoxItem item && string.Equals(item.Tag?.ToString(), mode, StringComparison.OrdinalIgnoreCase))
                {
                    QueryHistoryStorageType.SelectedItem = item;
                    return;
                }
            }

            QueryHistoryStorageType.SelectedIndex = 0;
        }

        private void UpdateQueryHistoryStorageControls()
        {
            bool isDisabledStorage = string.Equals(GetSelectedQueryHistoryStorageType(), QueryHistoryStorageModeDisabled, StringComparison.OrdinalIgnoreCase);
            bool isDatabaseStorage = string.Equals(GetSelectedQueryHistoryStorageType(), QueryHistoryStorageModeDatabase, StringComparison.OrdinalIgnoreCase);
            Label_QueryHistoryConnectionInfoTitle.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            Label_QueryHistoryConnectionInfo.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            button_SelectDatabaseFromObjectExplorer.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            Label_QueryHistoryTargetTableName.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            QueryHistoryTableName.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            Label_QueryHistoryTargetTableHint.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            Group_QueryHistoryCreateScript.Visibility = isDatabaseStorage ? Visibility.Visible : Visibility.Collapsed;
            QueryHistoryTextFilesPanel.Visibility = (!isDatabaseStorage && !isDisabledStorage) ? Visibility.Visible : Visibility.Collapsed;
            Label_QueryHistoryTextFilesInfo.Visibility = (!isDatabaseStorage && !isDisabledStorage) ? Visibility.Visible : Visibility.Collapsed;
        }

        private void QueryHistoryStorageType_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            UpdateQueryHistoryStorageControls();
        }

        private void Button_OpenQueryHistoryFolder_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                string folderPath = SettingsManager.GetQueryHistoryTextFileFolder();
                Directory.CreateDirectory(folderPath);
                Process.Start(new ProcessStartInfo(folderPath) { UseShellExecute = true });
            }
            catch (Exception ex) { SaveStatus.Text = "Unable to open the history folder. " + ex.Message; }
        }

        private static string DefaultQueryHistoryTableName => "[dbo].[QueryHistory]";

        private void QueryHistoryTableName_TextChanged(object sender, TextChangedEventArgs e)
        {
            RefreshQueryHistoryCreateScript();
        }

        private string EffectiveQueryHistoryTableName()
        {
            var name = QueryHistoryTableName?.Text;
            return string.IsNullOrWhiteSpace(name) ? DefaultQueryHistoryTableName : name.Trim();
        }

        private string GenerateQueryHistoryCreateTableScript(string tableName)
        {
            string indexNameGuid = Guid.NewGuid().ToString();

            return $@"
IF OBJECT_ID(N'{tableName}', N'U') IS NULL
BEGIN
    CREATE TABLE {tableName} (
        [QueryID]           INT            IDENTITY (1, 1) NOT NULL,
        [StartTime]         DATETIME       NOT NULL,
        [FinishTime]        DATETIME       NOT NULL,
        [ElapsedTime]       VARCHAR (15)   NOT NULL,
        [TotalRowsReturned] BIGINT         NOT NULL,
        [ExecResult]        VARCHAR (100)  NOT NULL,
        [QueryText]         NVARCHAR (MAX) NOT NULL,
        [DataSource]        NVARCHAR (128) NOT NULL,
        [DatabaseName]      NVARCHAR (128) NOT NULL,
        [LoginName]         NVARCHAR (128) NOT NULL,
        [WorkstationId]     NVARCHAR (128) NOT NULL,
        PRIMARY KEY CLUSTERED ([QueryID]),
        INDEX [IDX_{indexNameGuid}_1] ([StartTime]),
        INDEX [IDX_{indexNameGuid}_2] ([FinishTime]),
        INDEX [IDX_{indexNameGuid}_3] ([DataSource]),
        INDEX [IDX_{indexNameGuid}_4] ([DatabaseName])
    );
    ALTER INDEX ALL ON {tableName} REBUILD WITH (DATA_COMPRESSION = PAGE);
END
".Trim();
        }

        private void RefreshQueryHistoryCreateScript()
        {
            try
            {
                QueryHistoryCreateScript.Text = GenerateQueryHistoryCreateTableScript(EffectiveQueryHistoryTableName());
            }
            catch (Exception ex)
            {
                QueryHistoryCreateScript.Text = $"-- Failed to generate script: {ex.Message}";
            }
        }

        private void LoadConnectionColorRules()
        {
            _connectionColorRules = new ObservableCollection<SettingsManager.ConnectionColorRule>(SettingsManager.GetConnectionColorRules());
            ConnectionColorRulesListView.ItemsSource = _connectionColorRules;
        }

        private void EnsureConnectionColorRulesLoaded()
        {
            if (_connectionColorRules == null)
            {
                _connectionColorRules = new ObservableCollection<SettingsManager.ConnectionColorRule>();
                ConnectionColorRulesListView.ItemsSource = _connectionColorRules;
            }
        }

        private string PickColor(string currentHex)
        {
            using (var dialog = new System.Windows.Forms.ColorDialog())
            {
                try
                {
                    dialog.Color = System.Drawing.ColorTranslator.FromHtml(currentHex);
                }
                catch { }
                dialog.FullOpen = true;

                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    return System.Drawing.ColorTranslator.ToHtml(dialog.Color);
                }
                return null;
            }
        }

        private void NewRuleColorPreview_Click(object sender, RoutedEventArgs e)
        {
            var currentBrush = NewRuleColorPreview.Background as SolidColorBrush;
            string currentHex = currentBrush != null
                ? string.Format("#{0:X2}{1:X2}{2:X2}", currentBrush.Color.R, currentBrush.Color.G, currentBrush.Color.B)
                : "#FF4444";

            string picked = PickColor(currentHex);
            if (picked != null)
            {
                try
                {
                    var color = System.Drawing.ColorTranslator.FromHtml(picked);
                    NewRuleColorPreview.Background = new SolidColorBrush(
                        System.Windows.Media.Color.FromRgb(color.R, color.G, color.B));
                }
                catch { }
            }
        }

        private void NewRuleColorPreview_Click(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            NewRuleColorPreview_Click(sender, (RoutedEventArgs)e);
        }

        private void RuleColorPreview_Click(object sender, RoutedEventArgs e)
        {
            if (sender is FrameworkElement fe && fe.DataContext is SettingsManager.ConnectionColorRule rule)
            {
                string picked = PickColor(rule.StatusBarColor);
                if (picked != null)
                {
                    rule.StatusBarColor = picked;
                    ConnectionColorRulesListView.Items.Refresh();
                    MarkDirty();
                }
            }
        }

        private void ButtonAddColorRule_Click(object sender, RoutedEventArgs e)
        {
            EnsureConnectionColorRulesLoaded();

            string serverPattern = NewRuleServerPattern.Text?.Trim();
            string databasePattern = NewRuleDatabasePattern.Text?.Trim();

            if (string.IsNullOrEmpty(serverPattern) && string.IsNullOrEmpty(databasePattern))
            {
                MessageBox.Show("Fill in at least the server name or the database name.", "Connection Colors");
                return;
            }

            var brush = NewRuleColorPreview.Background as SolidColorBrush;
            string hex = "#FF4444";
            if (brush != null)
            {
                hex = string.Format("#{0:X2}{1:X2}{2:X2}", brush.Color.R, brush.Color.G, brush.Color.B);
            }

            _connectionColorRules.Add(new SettingsManager.ConnectionColorRule
            {
                ServerNamePattern = serverPattern ?? string.Empty,
                DatabaseNamePattern = databasePattern ?? string.Empty,
                StatusBarColor = hex,
                IsEnabled = true
            });

            ClearNewRule(sender, e);
            ConnectionColorRulesListView.SelectedIndex = _connectionColorRules.Count - 1;
            ConnectionColorRulesListView.ScrollIntoView(ConnectionColorRulesListView.SelectedItem);
            MarkDirty();
        }

        private void ClearNewRule(object sender, RoutedEventArgs e)
        {
            NewRuleServerPattern.Clear();
            NewRuleDatabasePattern.Clear();
        }

        private void MoveRule(object sender, RoutedEventArgs e)
        {
            int from = ConnectionColorRulesListView.SelectedIndex;
            int to = from + (((Button)sender).Tag as string == "-1" ? -1 : 1);
            if (from < 0 || to < 0 || to >= _connectionColorRules.Count) return;
            _connectionColorRules.Move(from, to);
            ConnectionColorRulesListView.SelectedIndex = to;
            ConnectionColorRulesListView.ScrollIntoView(_connectionColorRules[to]);
            MarkDirty();
        }

        private void ButtonRemoveColorRule_Click(object sender, RoutedEventArgs e)
        {
            if (ConnectionColorRulesListView.SelectedItem is SettingsManager.ConnectionColorRule selectedRule)
            {
                _connectionColorRules.Remove(selectedRule);
                MarkDirty();
            }
        }

    }
}
