using Microsoft.VisualStudio.Shell;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web;

namespace AxialSqlTools
{
    public class GoogleSheetsExportResult
    {
        public string SpreadsheetId { get; set; }

        public string SpreadsheetUrl { get; set; }

        public string SpreadsheetTitle { get; set; }
    }

    public class GoogleSheetsAuthorizationResult
    {
        public string AccessToken { get; set; }

        public string RefreshToken { get; set; }
    }

    public static class GoogleSheetsExport
    {
        private const string SheetsScope = "https://www.googleapis.com/auth/spreadsheets";
        private const string AuthorizationEndpoint = "https://accounts.google.com/o/oauth2/v2/auth";
        private const string TokenEndpoint = "https://oauth2.googleapis.com/token";
        private const string RedirectUri = "urn:ietf:wg:oauth:2.0:oob";

        public static string ExpandDateWildcards(string pattern)
        {
            if (string.IsNullOrWhiteSpace(pattern))
            {
                throw new ArgumentException("Pattern must not be empty", nameof(pattern));
            }

            string result = System.Text.RegularExpressions.Regex.Replace(pattern, @"\{([^}]+)\}", match =>
            {
                string formatInside = match.Groups[1].Value;
                try
                {
                    return DateTime.Now.ToString(formatInside);
                }
                catch (FormatException)
                {
                    return match.Value;
                }
            });

            return result;
        }

        public static string BuildAuthorizationUrl(SettingsManager.GoogleSheetsSettings settings)
        {
            var query = HttpUtility.ParseQueryString(string.Empty);
            query["client_id"] = settings.clientId;
            query["redirect_uri"] = RedirectUri;
            query["response_type"] = "code";
            query["scope"] = SheetsScope;
            query["access_type"] = "offline";
            query["prompt"] = "consent";

            return new UriBuilder(AuthorizationEndpoint)
            {
                Query = query.ToString()
            }.ToString();
        }

        public static async Task<GoogleSheetsAuthorizationResult> ExchangeAuthorizationCodeAsync(SettingsManager.GoogleSheetsSettings settings, string authorizationCode, CancellationToken cancellationToken)
        {
            using (var httpClient = new HttpClient())
            {
                var content = new FormUrlEncodedContent(new Dictionary<string, string>
                {
                    { "grant_type", "authorization_code" },
                    { "code", authorizationCode },
                    { "redirect_uri", RedirectUri },
                    { "client_id", settings.clientId },
                    { "client_secret", settings.clientSecret }
                });

                var response = await httpClient.PostAsync(TokenEndpoint, content, cancellationToken);
                response.EnsureSuccessStatusCode();

                string json = await response.Content.ReadAsStringAsync();
                JObject token = JObject.Parse(json);

                return new GoogleSheetsAuthorizationResult
                {
                    AccessToken = token.Value<string>("access_token"),
                    RefreshToken = token.Value<string>("refresh_token")
                };
            }
        }

        private static async Task<string> GetAccessTokenAsync(SettingsManager.GoogleSheetsSettings settings, CancellationToken cancellationToken)
        {
            if (string.IsNullOrWhiteSpace(settings.refreshToken))
            {
                throw new InvalidOperationException("Google Sheets is not authorized. Please authorize first.");
            }

            using (var httpClient = new HttpClient())
            {
                var content = new FormUrlEncodedContent(new Dictionary<string, string>
                {
                    { "grant_type", "refresh_token" },
                    { "refresh_token", settings.refreshToken },
                    { "client_id", settings.clientId },
                    { "client_secret", settings.clientSecret }
                });

                var response = await httpClient.PostAsync(TokenEndpoint, content, cancellationToken);

                if (!response.IsSuccessStatusCode)
                {
                    string errorBody = await response.Content.ReadAsStringAsync();
                    throw new InvalidOperationException($"Failed to obtain access token: {response.ReasonPhrase}. {errorBody}");
                }

                string json = await response.Content.ReadAsStringAsync();
                JObject token = JObject.Parse(json);

                string newRefreshToken = token.Value<string>("refresh_token");
                if (!string.IsNullOrWhiteSpace(newRefreshToken) && !string.Equals(newRefreshToken, settings.refreshToken, StringComparison.Ordinal))
                {
                    var latest = SettingsManager.GetGoogleSheetsSettings();
                    if (latest.clientId != settings.clientId || latest.clientSecret != settings.clientSecret ||
                        latest.refreshToken != settings.refreshToken)
                        throw new InvalidOperationException("The saved Google account changed during export. Retry with the current settings.");
                    latest.refreshToken = newRefreshToken;
                    if (!SettingsManager.SaveGoogleSheetsSettings(latest))
                        throw new InvalidOperationException("Google returned a new refresh token, but it could not be saved. "
                            + SettingsManager.LastSaveError);
                }

                return token.Value<string>("access_token");
            }
        }

        public static async Task<GoogleSheetsExportResult> ExportToNewSpreadsheetAsync(List<DataTable> dataTables, SettingsManager.GoogleSheetsSettings settings, bool isShiftPressed, CancellationToken cancellationToken)
        {
            if (dataTables == null || dataTables.Count == 0)
            {
                throw new ArgumentException("No data tables provided for export", nameof(dataTables));
            }

            cancellationToken.ThrowIfCancellationRequested();
            bool includeSource = settings.includeSourceQuery ^ isShiftPressed;
            string sourceQuery = includeSource ? GetSourceQueryText() : string.Empty;
            string spreadsheetTitle = ExpandDateWildcards(settings.GetSpreadsheetTitle());

            // This is the last point that can touch the editor. Conversion and JSON
            // serialization must never run on the SSMS dispatcher, even on a fast response.
            return await Task.Run(async () =>
            {
                string accessToken = await GetAccessTokenAsync(settings, cancellationToken).ConfigureAwait(false);
                cancellationToken.ThrowIfCancellationRequested();
                using (var httpClient = new HttpClient())
                {
                    httpClient.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
                    return await UploadAsync(httpClient, dataTables, settings.exportBoolsAsNumbers, spreadsheetTitle,
                        includeSource ? sourceQuery ?? string.Empty : null, cancellationToken).ConfigureAwait(false);
                }
            }, cancellationToken).ConfigureAwait(false);
        }

        internal static async Task<GoogleSheetsExportResult> UploadAsync(HttpClient httpClient, List<DataTable> dataTables,
            bool exportBoolsAsNumbers, string spreadsheetTitle, string sourceQuery, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            bool includeSource = sourceQuery != null;
            var sheetNames = BuildSheetNames(dataTables.Count, includeSource);
            var createPayload = new
            {
                properties = new { title = spreadsheetTitle },
                sheets = sheetNames.Select(name => new { properties = new { title = name } }).ToList()
            };

            var createContent = new StringContent(JsonConvert.SerializeObject(createPayload), Encoding.UTF8, "application/json");
            var createResponse = await httpClient.PostAsync(
                "https://sheets.googleapis.com/v4/spreadsheets",
                createContent,
                cancellationToken);

            if (!createResponse.IsSuccessStatusCode)
            {
                var errorBody = await createResponse.Content.ReadAsStringAsync();
                throw new InvalidOperationException(
                    $"Sheets create failed: {(int)createResponse.StatusCode} {createResponse.ReasonPhrase}\n{errorBody}");
            }

            string createJson = await createResponse.Content.ReadAsStringAsync();
            JObject spreadsheet = JObject.Parse(createJson);
            string spreadsheetId = spreadsheet.Value<string>("spreadsheetId");
            string spreadsheetUrl = spreadsheet.Value<string>("spreadsheetUrl");

            Dictionary<string, int> sheetNameToId = spreadsheet["sheets"]?
                .OfType<JObject>()
                .Select(s => s["properties"] as JObject)
                .Where(p => p != null)
                .ToDictionary(
                    p => p.Value<string>("title"),
                    p => p.Value<int>("sheetId"),
                    StringComparer.OrdinalIgnoreCase)
                ?? new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            List<object> batchRequests = new List<object>();

            for (int i = 0; i < dataTables.Count; i++)
            {
                var values = BuildValues(dataTables[i], exportBoolsAsNumbers, cancellationToken);
                await AppendValuesAsync(httpClient, spreadsheetId, sheetNames[i], values, cancellationToken);

                if (sheetNameToId.TryGetValue(sheetNames[i], out int sheetId))
                {
                    int columnCount = dataTables[i].Columns.Count;
                    batchRequests.Add(CreateFilterRequest(sheetId, columnCount));
                    batchRequests.Add(CreateAutoResizeRequest(sheetId, columnCount));
                }
            }

            if (includeSource)
            {
                var sourceValues = BuildSourceQueryValues(sourceQuery, cancellationToken);
                string sourceSheetName = sheetNames.Last();
                await AppendValuesAsync(httpClient, spreadsheetId, sourceSheetName, sourceValues, cancellationToken);

                if (sheetNameToId.TryGetValue(sourceSheetName, out int sourceSheetId))
                {
                    const int sourceColumnCount = 1;
                    batchRequests.Add(CreateFilterRequest(sourceSheetId, sourceColumnCount));
                    batchRequests.Add(CreateAutoResizeRequest(sourceSheetId, sourceColumnCount));
                }
            }

            if (batchRequests.Count > 0)
            {
                await BatchUpdateAsync(httpClient, spreadsheetId, batchRequests, cancellationToken);
            }

            return new GoogleSheetsExportResult
            {
                SpreadsheetId = spreadsheetId,
                SpreadsheetUrl = spreadsheetUrl,
                SpreadsheetTitle = spreadsheetTitle
            };
        }

        private static async Task AppendValuesAsync(HttpClient httpClient, string spreadsheetId, string sheetName, IEnumerable<object[]> values, CancellationToken cancellationToken)
        {
            var payload = new
            {
                range = $"{sheetName}!A1",
                majorDimension = "ROWS",
                values = values
            };

            string range = $"{sheetName}!A1";

            string requestUri =
                $"https://sheets.googleapis.com/v4/spreadsheets/" +
                $"{Uri.EscapeDataString(spreadsheetId)}/values/" +
                $"{Uri.EscapeDataString(range)}:append?valueInputOption=RAW";

            cancellationToken.ThrowIfCancellationRequested();
            var content = new StringContent(JsonConvert.SerializeObject(payload), Encoding.UTF8, "application/json");
            cancellationToken.ThrowIfCancellationRequested();
            var response = await httpClient.PostAsync(requestUri, content, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var responseBody = await response.Content.ReadAsStringAsync();
                throw new Exception($"Append failure: {(int)response.StatusCode} {response.ReasonPhrase}\n{responseBody}");
            }
        }

        // Json.NET enumerates as it writes. Do not retain another full table of boxed
        // values. RAW preserves leading zeroes, formula-like strings and source SQL.
        internal static IEnumerable<object[]> BuildValues(DataTable table, bool numericBools, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            yield return table.Columns.Cast<DataColumn>()
                .Select(column => (object)(column.ExtendedProperties["columnName"]?.ToString() ?? column.ColumnName))
                .ToArray();

            foreach (DataRow row in table.Rows)
            {
                token.ThrowIfCancellationRequested();
                var cells = new object[table.Columns.Count];
                foreach (DataColumn column in table.Columns)
                {
                    object value = row[column];
                    if (value is DBNull) value = string.Empty;
                    else if (numericBools && value is bool flag) value = flag ? 1 : 0;
                    cells[column.Ordinal] = value;
                }
                yield return cells;
            }
        }

        private static IEnumerable<object[]> BuildSourceQueryValues(string sourceQuery, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            yield return new object[] { "Query Text" };
            using (var reader = new System.IO.StringReader(sourceQuery))
            {
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    token.ThrowIfCancellationRequested();
                    yield return new object[] { line };
                }
            }
        }

        private static List<string> BuildSheetNames(int dataTableCount, bool includeSource)
        {
            List<string> sheetNames = new List<string>();
            for (int i = 1; i <= dataTableCount; i++)
            {
                sheetNames.Add($"QueryResult_{i}");
            }

            if (includeSource)
            {
                sheetNames.Add("SourceQuery");
            }

            return sheetNames;
        }

        private static string GetSourceQueryText()
        {
            ThreadHelper.ThrowIfNotOnUIThread();
            return ScriptFactoryAccess.GetActiveQueryWindowText();
        }

        private static object CreateFilterRequest(int sheetId, int columnCount)
        {
            return new
            {
                setBasicFilter = new
                {
                    filter = new
                    {
                        range = new
                        {
                            sheetId = sheetId,
                            startRowIndex = 0,
                            startColumnIndex = 0,
                            endColumnIndex = columnCount
                        }
                    }
                }
            };
        }

        private static object CreateAutoResizeRequest(int sheetId, int columnCount)
        {
            return new
            {
                autoResizeDimensions = new
                {
                    dimensions = new
                    {
                        sheetId = sheetId,
                        dimension = "COLUMNS",
                        startIndex = 0,
                        endIndex = columnCount
                    }
                }
            };
        }

        private static async Task BatchUpdateAsync(HttpClient httpClient, string spreadsheetId, List<object> requests, CancellationToken cancellationToken)
        {
            var payload = new
            {
                requests = requests
            };

            string requestUri = $"https://sheets.googleapis.com/v4/spreadsheets/{Uri.EscapeDataString(spreadsheetId)}:batchUpdate";

            cancellationToken.ThrowIfCancellationRequested();
            var content = new StringContent(JsonConvert.SerializeObject(payload), Encoding.UTF8, "application/json");
            cancellationToken.ThrowIfCancellationRequested();
            var response = await httpClient.PostAsync(requestUri, content, cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode)
            {
                var responseBody = await response.Content.ReadAsStringAsync();
                throw new Exception($"BatchUpdate failure: {(int)response.StatusCode} {response.ReasonPhrase}\n{responseBody}");
            }
        }
    }
}
