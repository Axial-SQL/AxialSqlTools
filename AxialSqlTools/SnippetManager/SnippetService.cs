using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Newtonsoft.Json;

namespace AxialSqlTools
{
    public static class SnippetService
    {
        private static readonly object _lock = new object();
        private static List<SnippetItem> _snippets = new List<SnippetItem>();
        private static Dictionary<string, SnippetItem> _snippetDictionary = new Dictionary<string, SnippetItem>(StringComparer.OrdinalIgnoreCase);
        private static volatile bool _loaded;

        public static string SnippetFilePath
        {
            get
            {
                string folder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "AxialSqlTools");
                return Path.Combine(folder, "snippets.json");
            }
        }

        public static Dictionary<string, SnippetItem> SnippetDictionary
        {
            get
            {
                EnsureLoaded();
                lock (_lock)
                {
                    return new Dictionary<string, SnippetItem>(_snippetDictionary, StringComparer.OrdinalIgnoreCase);
                }
            }
        }

        public static List<SnippetItem> GetAllSnippets()
        {
            EnsureLoaded();
            lock (_lock)
            {
                return new List<SnippetItem>(_snippets);
            }
        }

        private static string loadedJson;
        internal static string LoadError { get; private set; }

        public static void ReloadSnippets()
        {
            lock (_lock)
            {
                try
                {
                    string json = ReadFile();
                    var items = json == null ? GetDefaultSnippets() : JsonConvert.DeserializeObject<List<SnippetItem>>(json);
                    if (items == null || items.Any(item => item == null || string.IsNullOrEmpty(item.Id))
                        || items.GroupBy(item => item.Id).Any(group => group.Count() > 1))
                        throw new InvalidDataException("Invalid snippet file or duplicate snippet ID.");
                    _snippets = items;
                    loadedJson = json;
                    LoadError = null;
                    RebuildDictionary();
                }
                catch (Exception ex)
                {
                    // Preserve the last valid expansion dictionary and block writes
                    // until a successful reload. Never overwrite unreadable content.
                    LoadError = "Cannot read snippets.json. " + ex.Message;
                }
                _loaded = true;
            }
        }

        private static string ReadFile()
        {
            try { return File.ReadAllText(SnippetFilePath); }
            catch (FileNotFoundException) { return null; }
            catch (DirectoryNotFoundException) { return null; }
        }

        public static void AddSnippet(SnippetItem snippet) => Store(snippet, false);
        public static void UpdateSnippet(SnippetItem snippet) => Store(snippet, true);

        private static void Store(SnippetItem snippet, bool update)
        {
            lock (_lock)
            {
                EnsureLoaded();
                var items = new List<SnippetItem>(_snippets);
                int index = items.FindIndex(s => s.Id == snippet.Id);
                if (update != (index >= 0)) throw new InvalidOperationException("The snippet list changed. Reload and retry.");
                if (string.IsNullOrWhiteSpace(snippet.Prefix) || items.Any(s => s.Id != snippet.Id &&
                    string.Equals(s.Prefix, snippet.Prefix, StringComparison.OrdinalIgnoreCase)))
                    throw new InvalidOperationException("Use a unique, nonempty prefix.");
                if (update) items[index] = snippet;
                else items.Add(snippet);
                SaveAllSnippets(items);
            }
        }

        public static void DeleteSnippet(string id)
        {
            lock (_lock)
            {
                EnsureLoaded();
                SaveAllSnippets(_snippets.Where(s => s.Id != id).ToList());
            }
        }

        public static int ImportFromLegacyFolder(string folderPath, out int skipped)
        {
            lock (_lock)
            {
                EnsureLoaded();
                var items = new List<SnippetItem>(_snippets);
                var existing = new HashSet<string>(_snippets.Select(s => s.Prefix), StringComparer.OrdinalIgnoreCase);
                skipped = 0;
                foreach (var file in Directory.EnumerateFiles(folderPath, "*.sql"))
                {
                    string prefix = Path.GetFileNameWithoutExtension(file);
                    if (new FileInfo(file).Length >= 1024 * 1024 || !ValidPrefix(prefix) || existing.Contains(prefix))
                    {
                        skipped++;
                        continue;
                    }
                    string body = File.ReadAllText(file);
                    if (string.IsNullOrWhiteSpace(body))
                    {
                        skipped++;
                        continue;
                    }
                    existing.Add(prefix);
                    items.Add(new SnippetItem(prefix, prefix, body));
                }
                int imported = items.Count - _snippets.Count;
                if (imported > 0) SaveAllSnippets(items);
                return imported;
            }
        }

        internal static bool ValidPrefix(string prefix) => !string.IsNullOrWhiteSpace(prefix)
            && !prefix.Any(c => char.IsWhiteSpace(c) || "(),;".IndexOf(c) >= 0);

        private static void SaveAllSnippets(List<SnippetItem> items)
        {
            if (LoadError != null) throw new InvalidOperationException(LoadError);
            string file = SnippetFilePath;
            Directory.CreateDirectory(Path.GetDirectoryName(file));
            string temp = file + "." + Guid.NewGuid().ToString("N") + ".tmp";
            string json = JsonConvert.SerializeObject(items, Formatting.Indented);
            try
            {
                File.WriteAllText(temp, json);
                if (!string.Equals(ReadFile(), loadedJson, StringComparison.Ordinal))
                    throw new IOException("Snippets changed on disk. Copy your draft, then reload before saving.");
                if (loadedJson == null) File.Move(temp, file);
                else File.Replace(temp, file, null);
                loadedJson = json;
                _snippets = items;
                RebuildDictionary();
            }
            finally
            {
                if (File.Exists(temp)) File.Delete(temp);
            }
        }

        private static void EnsureLoaded()
        {
            if (!_loaded)
            {
                ReloadSnippets();
            }
        }

        private static void RebuildDictionary()
        {
            _snippetDictionary = new Dictionary<string, SnippetItem>(StringComparer.OrdinalIgnoreCase);
            foreach (var snippet in _snippets)
            {
                if (!string.IsNullOrEmpty(snippet.Prefix) && !_snippetDictionary.ContainsKey(snippet.Prefix))
                {
                    _snippetDictionary[snippet.Prefix] = snippet;
                }
            }
        }

        private static List<SnippetItem> GetDefaultSnippets()
        {
            return new List<SnippetItem>
            {
                new SnippetItem("sel", "Select all from table", "SELECT *\r\nFROM #\r\nWHERE 1=1"),
                new SnippetItem("selc", "Select count", "SELECT COUNT(*)\r\nFROM #"),
                new SnippetItem("selt", "Select top 100", "SELECT TOP 100 *\r\nFROM #\r\nWHERE 1=1"),
                new SnippetItem("upd", "Update template", "UPDATE #\r\nSET \r\nWHERE 1=1"),
                new SnippetItem("del", "Delete template", "DELETE FROM #\r\nWHERE 1=1"),
                new SnippetItem("ins", "Insert template", "INSERT INTO # ()\r\nVALUES ()"),
                new SnippetItem("beg", "Begin/End block", "BEGIN\r\n    #\r\nEND"),
                new SnippetItem("iff", "If block", "IF #\r\nBEGIN\r\n    \r\nEND"),
                new SnippetItem("trycatch", "Try/Catch block", "BEGIN TRY\r\n    #\r\nEND TRY\r\nBEGIN CATCH\r\n    SELECT ERROR_MESSAGE() AS ErrorMessage\r\nEND CATCH"),
                new SnippetItem("cte", "Common Table Expression", "WITH CTE AS (\r\n    SELECT #\r\n)\r\nSELECT * FROM CTE"),
                new SnippetItem("tempt", "Temp table", "CREATE TABLE #TempTable (\r\n    Id INT,\r\n    #\r\n)"),
                new SnippetItem("header", "Script header", "-- =============================================\r\n-- Author:      $USER$\r\n-- Create date: $DATE$\r\n-- Description: #\r\n-- ============================================="),
            };
        }
    }
}
