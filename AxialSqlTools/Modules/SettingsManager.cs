using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Security.Cryptography;
using Newtonsoft.Json;
using Newtonsoft.Json.Converters;

namespace AxialSqlTools
{


    public class SettingsManager
    {
        public static string LastSaveError => SettingsFileStore.LastSaveError;

        // One draft for every settings tab. Persist the file once so a failure cannot
        // leave only some tabs saved or invalidate query approvals prematurely.
        internal class WindowSettings
        {
            public GeneralSettings General;
            public string TemplatesFolder;
            public SnippetSettings Snippets;
            public AsteriskExpansionSettings AsteriskExpansion;
            public string QueryHistoryConnectionString;
            public string QueryHistoryTableName;
            public string QueryHistoryStorageMode;
            public string MyEmail;
            public SmtpSettings Smtp;
            public TSqlCodeFormatSettings CodeFormat;
            public ExcelExportSettings ExcelExport;
            public GoogleSheetsSettings GoogleSheets;
            public List<ConnectionColorRule> ConnectionColorRules;
            public bool WarnWhenRunningFatalAction;
            public bool EnableUpdateChecks;
        }

        internal static bool SaveWindowSettings(WindowSettings settings)
        {
            try
            {
                if (settings == null) throw new ArgumentNullException(nameof(settings));
                var values = CreateSmtpValues(settings.Smtp);
                byte[] connectionString = Protect(Encoding.UTF8.GetBytes(settings.QueryHistoryConnectionString ?? string.Empty));
                if (connectionString == null) throw new CryptographicException();

                values["GeneralSettings"] = settings.General ?? new GeneralSettings();
                values["ScriptTemplatesFolder"] = settings.TemplatesFolder;
                values["SnippetSettings"] = NormalizeSnippetSettings(settings.Snippets ?? new SnippetSettings());
                values["AsteriskExpansionSettings"] = settings.AsteriskExpansion ?? new AsteriskExpansionSettings();
                values["QueryHistoryConnectionString"] = Convert.ToBase64String(connectionString);
                values["QueryHistoryTableName"] = settings.QueryHistoryTableName;
                values["QueryHistoryStorageMode"] = string.IsNullOrWhiteSpace(settings.QueryHistoryStorageMode)
                    ? "Database" : settings.QueryHistoryStorageMode;
                values["MyEmail"] = settings.MyEmail;
                values["TSqlCodeFormatSettings"] = settings.CodeFormat;
                values["ExcelExportSettings"] = settings.ExcelExport;
                values["GoogleSheetsSettings"] = CreateStoredGoogleSheetsSettings(settings.GoogleSheets);
                values["ConnectionColorRules"] = settings.ConnectionColorRules ?? new List<ConnectionColorRule>();
                values["WarnWhenRunningFatalAction"] = settings.WarnWhenRunningFatalAction;
                values["EnableUpdateChecks"] = settings.EnableUpdateChecks;

                if (!SettingsFileStore.SaveValues(values))
                    return false;

                QuerySafety.FatalActionGuard.ResetApprovals();
                return true;
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        public class GeneralSettings
        {
            // Preserve existing behavior when the section or an individual setting is absent.
            public bool useTransactionWarning = true;
            public bool useAlwaysEncryptedWarning = true;
            public bool usePreciseExecutionTime = true;
            public bool alignNumericValuesToRight = true;
            public bool selectQuotedStringOnDoubleClick = false;
        }

        public static GeneralSettings GetGeneralSettings()
        {
            try
            {
                string json = SettingsFileStore.GetValue("GeneralSettings");
                if (!string.IsNullOrEmpty(json))
                    return JsonConvert.DeserializeObject<GeneralSettings>(json) ?? new GeneralSettings();
            }
            catch (JsonException)
            {
                // Use defaults if this section cannot be read.
            }
            return new GeneralSettings();
        }

        public class SmtpSettings
        {
            public bool hasBeenConfiguredAndTested;
            public string Username;
            public string Password;
            public string ServerName;
            public int Port;
            public bool EnableSsl;
        }

        public enum SnippetReplaceKey
        {
            Enter,
            ShiftEnter,
            Tab,
            CtrlSpace
        }

        public class SnippetSettings
        {
            public bool useSnippets = false;
            public string snippetFolder = string.Empty;
            public SnippetReplaceKey replaceKey = SnippetReplaceKey.Tab;
            public string cursorMarker = "#";
        }

        public class AsteriskExpansionSettings
        {
            public bool useAsteriskExpansion = false;
            public SnippetReplaceKey triggerKey = SnippetReplaceKey.Tab;
        }

        public class ExcelExportSettings
        {
            public bool includeSourceQuery = false;
            public bool addAutofilter = false;
            public bool exportBoolsAsNumbers = false;
            public string defaultDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            public string defaultFileName = "DataExport_{yyyyMMdd_HHmmss}.xlsx";

            public string GetDefaultDirectory()
            {
                if (!string.IsNullOrEmpty(defaultDirectory)
                    && Directory.Exists(defaultDirectory))
                {
                    return defaultDirectory;
                }

                return Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            }

            public string GetDefaultFileName()
            {
                if (!string.IsNullOrWhiteSpace(defaultFileName))
                {
                    return defaultFileName;
                }

                return "DataExport_{yyyyMMdd_HHmmss}.xlsx";
            }
        }

        public class GoogleSheetsSettings
        {
            public bool includeSourceQuery = false;
            public bool exportBoolsAsNumbers = false;
            public string clientId = string.Empty;
            public string clientSecret = string.Empty;
            public string refreshToken = string.Empty;
            public string defaultSpreadsheetName = "DataExport_{yyyyMMdd_HHmmss}";

            public bool HasClientConfiguration()
            {
                return !string.IsNullOrWhiteSpace(clientId) && !string.IsNullOrWhiteSpace(clientSecret);
            }

            public string GetSpreadsheetTitle()
            {
                if (!string.IsNullOrWhiteSpace(defaultSpreadsheetName))
                {
                    return defaultSpreadsheetName;
                }

                return "DataExport_{yyyyMMdd_HHmmss}";
            }
        }

        private class StoredGoogleSheetsSettings
        {
            public bool includeSourceQuery;
            public bool exportBoolsAsNumbers;
            public string clientId;
            public string clientSecretEncrypted;
            public string refreshTokenEncrypted;
            public string defaultSpreadsheetName = "DataExport_{yyyyMMdd_HHmmss}";
        }

        private static string EncryptGoogleSecret(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            var encrypted = ProtectedData.Protect(Encoding.UTF8.GetBytes(value), null, DataProtectionScope.CurrentUser);
            return Convert.ToBase64String(encrypted);
        }

        private static string DecryptGoogleSecret(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            return Encoding.UTF8.GetString(ProtectedData.Unprotect(
                Convert.FromBase64String(value), null, DataProtectionScope.CurrentUser));
        }

        public class TSqlCodeFormatSettings
        {
            public bool disregardSsmsFormatterSettings = false;
            public bool preserveComments = false;
            public bool removeNewLineAfterJoin = false;
            public bool addTabAfterJoinOn = false;
            public bool moveCrossJoinToNewLine = false;
            public bool formatCaseAsMultiline = false;
            public bool addNewLineBetweenStatementsInBlocks = false;
            public bool breakSprocParametersPerLine = false;
            public bool uppercaseBuiltInFunctions = false;
            public bool unindentBeginEndBlocks = false;
            public bool breakVariableDefinitionsPerLine = false;
            public bool breakSprocDefinitionParametersPerLine = false;
            // Retain the existing serialized name; this option now handles DISTINCT as well as TOP.
            public bool breakSelectFieldsAfterTopAndUnindent = false;

            public bool HasAnyFormattingEnabled()
            {
                // Formatter selection and comment preservation are handled before post-processing.
                return removeNewLineAfterJoin
                    || addTabAfterJoinOn
                    || moveCrossJoinToNewLine
                    || formatCaseAsMultiline
                    || addNewLineBetweenStatementsInBlocks
                    || breakSprocParametersPerLine
                    || uppercaseBuiltInFunctions
                    || unindentBeginEndBlocks
                    || breakVariableDefinitionsPerLine
                    || breakSprocDefinitionParametersPerLine
                    || breakSelectFieldsAfterTopAndUnindent;
            }
        }

        public class FrequentlyUsedEmail
        {
            public string EmailAddress;
            public int UsedTimes;

            public FrequentlyUsedEmail(string emailAddress, int usedTimes)
            {
                EmailAddress = emailAddress;
                UsedTimes = usedTimes;
            }
        }

        public enum DataTransferProvider
        {
            PostgreSql,
            MySql
        }

        public class DataTransferSavedConnection
        {
            public string Name { get; set; }

            [JsonConverter(typeof(StringEnumConverter))]
            public DataTransferProvider Provider { get; set; }

            public string Server { get; set; }
            public int Port { get; set; }
            public string Database { get; set; }
            public string Username { get; set; }

            [JsonProperty("Password")]
            public string EncryptedPassword { get; set; }

            [JsonIgnore]
            private string _password;

            [JsonIgnore]
            public string Password
            {
                get
                {
                    if (_password == null && !string.IsNullOrEmpty(EncryptedPassword))
                    {
                        var cipher = Convert.FromBase64String(EncryptedPassword);
                        var plain = SettingsManager.Unprotect(cipher);
                        _password = plain != null
                            ? Encoding.UTF8.GetString(plain)
                            : throw new InvalidOperationException("Failed to decrypt saved connection password.");
                    }
                    return _password;
                }
                set
                {
                    _password = value;
                    if (!string.IsNullOrEmpty(value))
                    {
                        var data = Encoding.UTF8.GetBytes(value);
                        var cipher = SettingsManager.Protect(data);
                        EncryptedPassword = Convert.ToBase64String(cipher);
                    }
                    else
                    {
                        EncryptedPassword = null;
                    }
                }
            }

            [JsonIgnore]
            public string DisplayName => $"{Name} ({Provider})";
        }

        public static byte[] Protect(byte[] data)
        {
            try
            {
                // Use the current user scope to encrypt the data.
                return ProtectedData.Protect(data, null, DataProtectionScope.CurrentUser);
            }
            catch (CryptographicException e)
            {
                Console.WriteLine($"A cryptographic error occurred: {e.Message}");
                return null;
            }
        }

        public static byte[] Unprotect(byte[] data)
        {
            try
            {
                // Decrypt the data using the current user scope.
                return ProtectedData.Unprotect(data, null, DataProtectionScope.CurrentUser);
            }
            catch (CryptographicException e)
            {
                Console.WriteLine($"A cryptographic error occurred: {e.Message}");
                return null;
            }
        }

        // ----------------------------------------------------------------------
        public static string GetMyEmail()
        {
            return SettingsFileStore.GetValue("MyEmail");
        }
        public static bool SaveMyEmail(string myEmail)
        {
            return SettingsFileStore.SaveValue("MyEmail", myEmail);
        }
        // ----------------------------------------------------------------------
        public static SmtpSettings GetSmtpSettings()
        {

            string password = "";
            try
            {
                string encPassword = SettingsFileStore.GetValue("SMTP_Password");
                byte[] decryptedData = Unprotect(Convert.FromBase64String(encPassword));
                password = Encoding.UTF8.GetString(decryptedData);
            } catch {
            }

            SmtpSettings smtpSettings = new SmtpSettings();            
            smtpSettings.hasBeenConfiguredAndTested = true; //TODO
            smtpSettings.Username = SettingsFileStore.GetValue("SMTP_Username");
            smtpSettings.Password = password;
            smtpSettings.ServerName = SettingsFileStore.GetValue("SMTP_Server");

            smtpSettings.Port = 587;
            int savedPort;
            bool success = int.TryParse(SettingsFileStore.GetValue("SMTP_Port"), out savedPort);
            if (success) smtpSettings.Port = savedPort;

            smtpSettings.EnableSsl = true;
            bool enableSsl;
            success = bool.TryParse(SettingsFileStore.GetValue("SMTP_EnableSSL"), out enableSsl);
            if (success) smtpSettings.EnableSsl = enableSsl;

            return smtpSettings;
        }

        public static bool SaveSmtpSettings(SmtpSettings smtpSettings)
        {
            try
            {
                return SettingsFileStore.SaveValues(CreateSmtpValues(smtpSettings));
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        private static Dictionary<string, object> CreateSmtpValues(SmtpSettings settings)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            byte[] password = Protect(Encoding.UTF8.GetBytes(settings.Password ?? string.Empty));
            if (password == null) throw new CryptographicException();
            return new Dictionary<string, object>
            {
                ["SMTP_Username"] = settings.Username,
                ["SMTP_Password"] = Convert.ToBase64String(password),
                ["SMTP_Server"] = settings.ServerName,
                ["SMTP_Port"] = settings.Port,
                ["SMTP_EnableSSL"] = settings.EnableSsl
            };
        }

        public static string GetTemplatesFolder()
        {
            var folder = SettingsFileStore.GetValue("ScriptTemplatesFolder");
            return string.IsNullOrWhiteSpace(folder)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "AxialSqlToolsTemplates")
                : folder;
        }

        public static bool SaveTemplatesFolder(string folder)
        {
            return SettingsFileStore.SaveValue("ScriptTemplatesFolder", folder);
        }

        public static bool GetWarnWhenRunningFatalAction()
        {
            string value = SettingsFileStore.GetValue("WarnWhenRunningFatalAction");
            return !bool.TryParse(value, out bool enabled) || enabled;
        }

        public static bool SaveWarnWhenRunningFatalAction(bool enabled)
        {
            bool saved = SettingsFileStore.SaveValue("WarnWhenRunningFatalAction", enabled);
            if (saved) QuerySafety.FatalActionGuard.ResetApprovals();
            return saved;
        }

        public static bool GetEnableUpdateChecks()
        {
            string value = SettingsFileStore.GetValue("EnableUpdateChecks");
            if (bool.TryParse(value, out bool enabled))
            {
                return enabled;
            }

            return true;
        }

        public static bool SaveEnableUpdateChecks(bool enableUpdateChecks)
        {
            return SettingsFileStore.SaveValue("EnableUpdateChecks", enableUpdateChecks);
        }

        public static List<FrequentlyUsedEmail> GetFrequentlyUsedEmails()
        {

            try
            {

                string JsonString = SettingsFileStore.GetValue("FrequentlyUsedEmails");
                var deserializedEmailList = JsonConvert.DeserializeObject<List<FrequentlyUsedEmail>>(JsonString);

                if (deserializedEmailList == null)
                    return new List<FrequentlyUsedEmail>();

                return deserializedEmailList;

            } catch {}

            return new List<FrequentlyUsedEmail>();

        }

        public static void SaveFrequentlyUsedEmails(List<string> UsedEmails)
        {

            List<FrequentlyUsedEmail> existingEmails = GetFrequentlyUsedEmails();

            foreach (var email in UsedEmails)
            {
                var existingEmail = existingEmails.FirstOrDefault(e => e.EmailAddress == email);
                if (existingEmail != null)
                {
                    existingEmail.UsedTimes++;
                }
                else
                {
                    existingEmails.Add(new FrequentlyUsedEmail(email, 1));
                }
            }

            existingEmails.Sort((email1, email2) => email2.UsedTimes.CompareTo(email1.UsedTimes));

            // Keep only the top 30 most frequently used emails
            if (existingEmails.Count > 30)
                existingEmails = existingEmails.Take(30).ToList();

            SettingsFileStore.SaveValue("FrequentlyUsedEmails", existingEmails);

        }

        public static SnippetSettings GetSnippetSettings()
        {
            try
            {
                string json = SettingsFileStore.GetValue("SnippetSettings");
                if (!string.IsNullOrEmpty(json))
                {
                    var settings = JsonConvert.DeserializeObject<SnippetSettings>(json);
                    if (settings != null)
                    {
                        return NormalizeSnippetSettings(settings);
                    }
                }
            }
            catch
            {
            }

            return new SnippetSettings();
        }

        public static bool SaveSnippetSettings(SnippetSettings settings)
        {
            try
            {
                var normalized = NormalizeSnippetSettings(settings ?? new SnippetSettings());
                return SettingsFileStore.SaveValue("SnippetSettings", normalized);
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        private static SnippetSettings NormalizeSnippetSettings(SnippetSettings settings)
        {
            settings.snippetFolder = settings.snippetFolder ?? string.Empty;
            settings.cursorMarker = settings.cursorMarker ?? "#";
            return settings;
        }

        public static bool GetUseSnippets()
        {
            return GetSnippetSettings().useSnippets;
        }
        public static string GetSnippetFolder()
        {
            return GetSnippetSettings().snippetFolder;
        }
        public static bool SaveSnippetUse(bool UseSnippets, string SnippetFolder)
        {
            var settings = GetSnippetSettings();
            settings.useSnippets = UseSnippets;
            settings.snippetFolder = SnippetFolder;
            return SaveSnippetSettings(settings);
        }
        public static bool SaveUseSnippets(bool UseSnippets)
        {
            var settings = GetSnippetSettings();
            settings.useSnippets = UseSnippets;
            return SaveSnippetSettings(settings);
        }
        public static bool SaveSnippetFolder(string folder)
        {
            var settings = GetSnippetSettings();
            settings.snippetFolder = folder;
            return SaveSnippetSettings(settings);
        }

        public static AsteriskExpansionSettings GetAsteriskExpansionSettings()
        {
            try
            {
                string json = SettingsFileStore.GetValue("AsteriskExpansionSettings");
                if (!string.IsNullOrEmpty(json))
                {
                    var settings = JsonConvert.DeserializeObject<AsteriskExpansionSettings>(json);
                    if (settings != null)
                    {
                        return settings;
                    }
                }
            }
            catch
            {
            }

            return new AsteriskExpansionSettings();
        }

        public static bool SaveAsteriskExpansionSettings(AsteriskExpansionSettings settings)
        {
            try
            {
                return SettingsFileStore.SaveValue("AsteriskExpansionSettings", settings ?? new AsteriskExpansionSettings());
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }


        public static string GetQueryHistoryConnectionString()
        {
            string key = "";
            try
            {
                string encKey = SettingsFileStore.GetValue("QueryHistoryConnectionString");
                byte[] decryptedData = Unprotect(Convert.FromBase64String(encKey));
                key = Encoding.UTF8.GetString(decryptedData);
            }
            catch
            {
            }

            return key;
        }
        public static bool SaveQueryHistoryConnectionString(string connectionString)
        {
            try
            {
                byte[] encKey = Protect(Encoding.UTF8.GetBytes(connectionString));
                if (encKey == null)
                    return SettingsFileStore.ReportSaveFailure(new CryptographicException());
                return SettingsFileStore.SaveValue("QueryHistoryConnectionString", Convert.ToBase64String(encKey));
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        public static string GetQueryHistoryTableNameOrDefault()
        {
            string qhTable = SettingsFileStore.GetValue("QueryHistoryTableName");

            if (string.IsNullOrEmpty(qhTable))
            {
                qhTable = "QueryHistory";
            }
            return qhTable;
        }

        public static string GetQueryHistoryTableName()
        {
            return SettingsFileStore.GetValue("QueryHistoryTableName");
        }
        public static bool SaveQueryHistoryTableName(string qhTableName)
        {
            return SettingsFileStore.SaveValue("QueryHistoryTableName", qhTableName);
        }

        public static string GetQueryHistoryStorageMode()
        {
            string mode = SettingsFileStore.GetValue("QueryHistoryStorageMode");
            return string.IsNullOrWhiteSpace(mode) ? "Database" : mode;
        }

        public static bool SaveQueryHistoryStorageMode(string storageMode)
        {
            if (string.IsNullOrWhiteSpace(storageMode))
            {
                storageMode = "Database";
            }

            return SettingsFileStore.SaveValue("QueryHistoryStorageMode", storageMode);
        }

        public static string GetQueryHistoryTextFileFolder()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "AxialSQL",
                "QueryHistory");
        }

        public static List<DataTransferSavedConnection> GetDataTransferSavedConnections()
        {
            try
            {
                return SavedConnectionStore.Load();
            }
            catch
            {
                return new List<DataTransferSavedConnection>();
            }
        }

        public static bool SaveDataTransferSavedConnections(List<DataTransferSavedConnection> connections)
        {
            try
            {
                SavedConnectionStore.Save(connections ?? new List<DataTransferSavedConnection>());
                return true;
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        public static ExcelExportSettings GetExcelExportSettings()
        {
            try
            {
                // read the JSON blob (or empty string)
                string json = SettingsFileStore.GetValue("ExcelExportSettings");
                if (string.IsNullOrEmpty(json))
                    return new ExcelExportSettings();

                // deserialize; on failure fall back to defaults
                var settings = JsonConvert.DeserializeObject<ExcelExportSettings>(json);
                return settings ?? new ExcelExportSettings();
            }
            catch
            {
                return new ExcelExportSettings();
            }
        }

        public static bool SaveExcelExportSettings(ExcelExportSettings settings)
        {
            try
            {
                return SettingsFileStore.SaveValue("ExcelExportSettings", settings);
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        public static GoogleSheetsSettings GetGoogleSheetsSettings()
        {
            try
            {
                string json = SettingsFileStore.GetValue("GoogleSheetsSettings");
                if (string.IsNullOrEmpty(json))
                {
                    return new GoogleSheetsSettings();
                }

                var stored = JsonConvert.DeserializeObject<StoredGoogleSheetsSettings>(json);
                if (stored == null) return new GoogleSheetsSettings();
                return new GoogleSheetsSettings
                {
                    includeSourceQuery = stored.includeSourceQuery,
                    exportBoolsAsNumbers = stored.exportBoolsAsNumbers,
                    clientId = stored.clientId ?? string.Empty,
                    clientSecret = DecryptGoogleSecret(stored.clientSecretEncrypted),
                    refreshToken = DecryptGoogleSecret(stored.refreshTokenEncrypted),
                    defaultSpreadsheetName = stored.defaultSpreadsheetName
                };
            }
            catch
            {
                return new GoogleSheetsSettings();
            }
        }

        public static bool SaveGoogleSheetsSettings(GoogleSheetsSettings settings)
        {
            try
            {
                return SettingsFileStore.SaveValue("GoogleSheetsSettings", CreateStoredGoogleSheetsSettings(settings));
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

        private static StoredGoogleSheetsSettings CreateStoredGoogleSheetsSettings(GoogleSheetsSettings settings)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            return new StoredGoogleSheetsSettings
            {
                includeSourceQuery = settings.includeSourceQuery,
                exportBoolsAsNumbers = settings.exportBoolsAsNumbers,
                clientId = settings.clientId,
                clientSecretEncrypted = EncryptGoogleSecret(settings.clientSecret),
                refreshTokenEncrypted = EncryptGoogleSecret(settings.refreshToken),
                defaultSpreadsheetName = settings.defaultSpreadsheetName
            };
        }

        public static TSqlCodeFormatSettings GetTSqlCodeFormatSettings()
        {
            try
            {
                string json = SettingsFileStore.GetValue("TSqlCodeFormatSettings");
                if (string.IsNullOrEmpty(json))
                    return new TSqlCodeFormatSettings();

                var settings = JsonConvert.DeserializeObject<TSqlCodeFormatSettings>(json);
                return settings ?? new TSqlCodeFormatSettings();
            }
            catch
            {
                return new TSqlCodeFormatSettings();
            }
        }

        public static bool SaveTSqlCodeFormatSettings(TSqlCodeFormatSettings settings)
        {
            try
            {
                return SettingsFileStore.SaveValue("TSqlCodeFormatSettings", settings);
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }


        public class ConnectionColorRule
        {
            public string ServerNamePattern { get; set; } = string.Empty;
            public string DatabaseNamePattern { get; set; } = string.Empty;
            // persisted name kept for compatibility; the color now applies to both status bars and tabs.
            public string StatusBarColor { get; set; } = "#FF0000";
            public bool IsEnabled { get; set; } = true;
        }

        public static List<ConnectionColorRule> GetConnectionColorRules()
        {
            try
            {
                string json = SettingsFileStore.GetValue("ConnectionColorRules");
                if (!string.IsNullOrEmpty(json))
                {
                    var rules = JsonConvert.DeserializeObject<List<ConnectionColorRule>>(json);
                    if (rules != null)
                        return rules;
                }
            }
            catch { }

            return new List<ConnectionColorRule>();
        }

        public static bool SaveConnectionColorRules(List<ConnectionColorRule> rules)
        {
            try
            {
                return SettingsFileStore.SaveValue("ConnectionColorRules", rules ?? new List<ConnectionColorRule>());
            }
            catch (Exception ex)
            {
                return SettingsFileStore.ReportSaveFailure(ex);
            }
        }

    }
}
