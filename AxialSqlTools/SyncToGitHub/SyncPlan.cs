using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Xml.Linq;

namespace AxialSqlTools
{
    // Parse before calling SQL so commas and reserved words inside a quoted identifier
    // are treated literally. SQL Server still performs matching under its own collation.
    internal static class DatabaseSelection
    {
        public static string Tokens(string selection)
        {
            var root = new XElement("selection");
            string input = selection ?? "";
            int i = 0;
            while (i < input.Length)
            {
                if (char.IsWhiteSpace(input[i]) || input[i] == ',') { i++; continue; }
                bool exclude = input[i] == '-';
                if (exclude) i++;
                while (i < input.Length && char.IsWhiteSpace(input[i])) i++;
                bool quoted = i < input.Length && input[i] == '[';
                string name;
                if (quoted)
                {
                    i++;
                    var text = new StringBuilder();
                    bool closed = false;
                    while (i < input.Length)
                    {
                        char c = input[i++];
                        if (c != ']') { text.Append(c); continue; }
                        if (i == input.Length || input[i] != ']') { closed = true; break; }
                        text.Append(']');
                        i++;
                    }
                    while (i < input.Length && char.IsWhiteSpace(input[i])) i++;
                    if (!closed || (i < input.Length && input[i] != ','))
                        throw new InvalidOperationException("Check brackets and commas in the database list.");
                    name = text.ToString();
                }
                else
                {
                    int start = i;
                    while (i < input.Length && input[i] != ',') i++;
                    name = input.Substring(start, i - start).Trim();
                }
                if (string.IsNullOrWhiteSpace(name) || name.Length > 4000)
                    throw new InvalidOperationException("Check the database name or pattern in the profile.");
                string kind = quoted ? "literal" : name.Contains("%") ? "pattern" : "name";
                root.Add(new XElement("db", new XAttribute("exclude", exclude ? 1 : 0),
                    new XAttribute("kind", kind), name));
            }
            return root.ToString(SaveOptions.DisableFormatting);
        }
    }

    internal sealed class SyncChange
    {
        public string Action { get; }
        public string Path { get; }
        public string Content { get; }
        public bool IsDeletion => Action == "Delete";

        public SyncChange(string action, string path, string content)
        {
            Action = action;
            Path = path;
            Content = content;
        }
    }

    // Only the selected database and server object folders belong to this export.
    // Comparisons use Git's case-sensitive paths, including on Windows.
    internal sealed class SyncScope
    {
        private readonly string server;
        private readonly HashSet<string> databases;
        private readonly bool configuration, agent, logins;

        public SyncScope(string serverName, IEnumerable<string> names, bool configuration, bool agent, bool logins)
        {
            ValidateSegment(serverName);
            server = serverName;
            databases = new HashSet<string>(names, StringComparer.Ordinal);
            foreach (var name in databases) ValidateSegment(name);
            this.configuration = configuration;
            this.agent = agent;
            this.logins = logins;
        }

        private static void ValidateSegment(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name == "." || name == ".." ||
                name.IndexOfAny(new[] { '/', '\\', '\0' }) >= 0)
                throw new InvalidOperationException("The selected server or database cannot be represented as a single Git folder.");
        }

        public bool Includes(string path)
        {
            var parts = path.Split('/');
            if (parts.Length < 2 || parts[0] != server || parts.Any(part =>
                string.IsNullOrWhiteSpace(part) || part == "." || part == ".." || part.Contains("\\"))) return false;
            if (parts.Length == 2) return configuration && parts[1] == "ServerConfiguration.md";
            if (!path.EndsWith(".sql", StringComparison.OrdinalIgnoreCase) || parts.Length < 4) return false;
            if (parts[1] == "Databases") return databases.Contains(parts[2]);
            if (parts.Length != 4) return false;
            if (parts[1] == "Security") return logins && parts[2] == "Logins";
            if (parts[1] == "ServerObjects") return configuration && parts[2] == "LinkedServers";
            return agent && parts[1] == "SQLServerAgent" &&
                (parts[2] == "Jobs" || parts[2] == "JobCategories" || parts[2] == "Operators" || parts[2] == "Alerts");
        }
    }

    internal sealed class SyncPlan
    {
        public string Head { get; }
        public string BaseTree { get; }
        public IReadOnlyList<SyncChange> Changes { get; }
        public int Deletions { get; }

        public SyncPlan(string head, string baseTree, SyncScope scope, IDictionary<string, string> files,
            IDictionary<string, string> remote, CancellationToken token)
        {
            Head = head;
            BaseTree = baseTree;
            var changes = new List<SyncChange>();
            foreach (var pair in files)
            {
                token.ThrowIfCancellationRequested();
                if (!scope.Includes(pair.Key)) throw new InvalidOperationException("Unexpected export path: " + pair.Key);
                if (!remote.TryGetValue(pair.Key, out string sha))
                    changes.Add(new SyncChange("Add", pair.Key, pair.Value));
                else if (!string.Equals(BlobId(pair.Value), sha, StringComparison.OrdinalIgnoreCase))
                    changes.Add(new SyncChange("Modify", pair.Key, pair.Value));
            }
            foreach (string path in remote.Keys)
            {
                token.ThrowIfCancellationRequested();
                if (scope.Includes(path) && !files.ContainsKey(path))
                    changes.Add(new SyncChange("Delete", path, null));
            }
            Changes = changes.OrderByDescending(c => c.IsDeletion).ThenBy(c => c.Path, StringComparer.Ordinal).ToList();
            Deletions = Changes.Count(c => c.IsDeletion);
        }

        public void ValidateCommit(string currentHead, bool allowDeletes)
        {
            if (Changes.Count == 0) throw new InvalidOperationException("There are no changes to commit.");
            if (!string.Equals(Head, currentHead, StringComparison.Ordinal))
                throw new InvalidOperationException("The GitHub branch changed. Preview the changes again.");
            if (Deletions > 0 && !allowDeletes)
                throw new InvalidOperationException("Review and approve the listed deletions before committing.");
        }

        public string TreeJson()
        {
            // Octokit's default serializer omits nulls. The tree API requires an explicit null sha for deletion.
            var entries = Changes.Select(c => c.IsDeletion
                ? (object)new { path = c.Path, type = "blob", mode = "100644", sha = (string)null }
                : new { path = c.Path, type = "blob", mode = "100644", content = c.Content });
            return JsonConvert.SerializeObject(new { base_tree = BaseTree, tree = entries },
                new JsonSerializerSettings { NullValueHandling = NullValueHandling.Include });
        }

        internal static string BlobId(string content)
        {
            var data = Encoding.UTF8.GetBytes(content);
            var header = Encoding.ASCII.GetBytes("blob " + data.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\0");
            using (var sha = SHA1.Create())
            {
                sha.TransformBlock(header, 0, header.Length, null, 0);
                sha.TransformFinalBlock(data, 0, data.Length);
                return BitConverter.ToString(sha.Hash).Replace("-", "").ToLowerInvariant();
            }
        }
    }
}
