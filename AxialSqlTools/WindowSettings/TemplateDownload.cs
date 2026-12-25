using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Threading;

namespace AxialSqlTools
{
    // Keep the reviewed bytes and destination together. A second download could change the file list.
    internal sealed class TemplateDownload
    {
        private const string Prefix = "AxialSqlTools-main/query-library/";
        private sealed class Script
        {
            public string Name;
            public string Path;
            public DateTime? ExistingWriteTime;
            public byte[] Contents;
        }

        private readonly List<Script> scripts = new List<Script>();
        internal string Destination { get; private set; }
        internal int Count => scripts.Count;
        internal int Conflicts => scripts.Count(script => script.ExistingWriteTime.HasValue);
        internal IEnumerable<string> Summary => scripts.Select(script =>
            (script.ExistingWriteTime.HasValue ? "Existing    " : "New          ") + script.Name);

        internal static TemplateDownload Review(Stream zip, string folder, CancellationToken token)
        {
            if (string.IsNullOrWhiteSpace(folder) || !Path.IsPathRooted(folder))
                throw new ArgumentException("Choose a full path for the templates folder.");
            var root = Path.GetFullPath(folder).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            var plan = new TemplateDownload { Destination = root };
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var archive = new ZipArchive(zip, ZipArchiveMode.Read, leaveOpen: true))
            {
                long remaining = 32 * 1024 * 1024;
                foreach (var entry in archive.Entries)
                {
                    token.ThrowIfCancellationRequested();
                    if (!entry.FullName.StartsWith(Prefix, StringComparison.Ordinal)
                        || !entry.FullName.EndsWith(".sql", StringComparison.OrdinalIgnoreCase)) continue;
                    string name = entry.FullName.Substring(Prefix.Length);
                    if (name.Split('/', '\\').Any(part => string.IsNullOrWhiteSpace(part) || part == ".." ||
                        part == "." || part.Contains(":") || part.EndsWith(" ", StringComparison.Ordinal) ||
                        part.EndsWith(".", StringComparison.Ordinal)))
                        throw new InvalidDataException("Invalid template path in the download.");
                    string path = Path.GetFullPath(Path.Combine(root, name));
                    if (!path.StartsWith(root, StringComparison.OrdinalIgnoreCase) || !seen.Add(path))
                        throw new InvalidDataException("Invalid or duplicate template path.");
                    plan.CheckFolders(path);
                    if (entry.Length > remaining) throw new InvalidDataException("Template library exceeds 32 MB.");
                    remaining -= entry.Length;
                    using (var reader = new BinaryReader(entry.Open()))
                    {
                        byte[] bytes = reader.ReadBytes((int)entry.Length);
                        if (bytes.Length != entry.Length) throw new InvalidDataException("Incomplete script in download.");
                        plan.scripts.Add(new Script { Name = name, Path = path, Contents = bytes,
                            ExistingWriteTime = File.Exists(path) ? (DateTime?)File.GetLastWriteTimeUtc(path) : null });
                    }
                }
            }
            if (plan.Count == 0) throw new InvalidDataException("No SQL templates found in the download.");
            return plan;
        }

        private void CheckFolders(string path)
        {
            var directory = new FileInfo(path).Directory;
            while (directory != null && directory.FullName.Length >= Destination.Length)
            {
                if (directory.Exists && (directory.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("A template subfolder is a symbolic link or junction. Choose another destination.");
                directory = directory.Parent;
            }
        }

        internal int Install(bool replaceReviewed, IProgress<int> progress, CancellationToken token)
        {
            int written = 0;
            foreach (var script in scripts)
            {
                token.ThrowIfCancellationRequested();
                CheckFolders(script.Path);
                bool replace = script.ExistingWriteTime.HasValue;
                if (replace && (!replaceReviewed || File.GetLastWriteTimeUtc(script.Path) != script.ExistingWriteTime)) continue;
                if (!replace && File.Exists(script.Path)) continue;
                string folder = Path.GetDirectoryName(script.Path);
                Directory.CreateDirectory(folder);
                string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    File.WriteAllBytes(temp, script.Contents);
                    token.ThrowIfCancellationRequested();
                    if (replace) File.Replace(temp, script.Path, null);
                    else File.Move(temp, script.Path);
                    written++;
                    progress?.Report(written);
                }
                finally { File.Delete(temp); }
            }
            return written;
        }
    }
}
