using System;
using System.Collections.Generic;
using System.IO;
using System.Security;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace AxialSqlTools
{
    // A filesystem snapshot, independent of the SSMS command bars. Read it before
    // reconciling a working menu so an unavailable templates root does not erase it.
    internal sealed class QueryTemplateCatalog
    {
        private QueryTemplateCatalog(QueryTemplateFolder root, List<string> warnings)
        {
            Root = root;
            Warnings = warnings.AsReadOnly();
            FileCount = root.FileCount;
        }

        public QueryTemplateFolder Root { get; }
        public IReadOnlyList<string> Warnings { get; }
        public int FileCount { get; }

        public static QueryTemplateCatalog Load(string folderPath, CancellationToken cancellationToken)
        {
            return Load(folderPath, cancellationToken, new QueryTemplateFileSystem());
        }

        internal static QueryTemplateCatalog Load(string folderPath, CancellationToken cancellationToken,
            IQueryTemplateFileSystem fileSystem)
        {
            if (string.IsNullOrWhiteSpace(folderPath))
                throw new ArgumentException("A templates folder must be configured.", nameof(folderPath));
            if (fileSystem == null)
                throw new ArgumentNullException(nameof(fileSystem));

            cancellationToken.ThrowIfCancellationRequested();
            string fullPath = Path.GetFullPath(folderPath);
            string rootPath = Path.GetPathRoot(fullPath);
            if (fullPath.Length > rootPath.Length)
                fullPath = fullPath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

            var warnings = new List<string>();
            // Do not catch failure here: the caller must retain the old menu when
            // the configured root itself could not be read.
            // Discovery is serial. Reuse one hash provider for this snapshot,
            // without sharing it with any concurrent discovery.
            using (var sha = SHA256.Create())
            {
                var root = ReadFolder(fullPath, cancellationToken, fileSystem, warnings, sha);
                return new QueryTemplateCatalog(root, warnings);
            }
        }

        private static QueryTemplateFolder ReadFolder(string path, CancellationToken cancellationToken,
            IQueryTemplateFileSystem fileSystem, List<string> warnings, SHA256 sha)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // One listing supplies both entry types and the directory attributes.
            // Finish it before descending so no ancestor search handles stay open.
            var directories = new List<DirectoryInfo>();
            var templates = new List<QueryTemplateFile>();
            foreach (var entry in fileSystem.EnumerateEntries(path))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (entry is DirectoryInfo directory)
                    directories.Add(directory);
                else
                    templates.Add(new QueryTemplateFile(entry.FullName, sha));
            }
            cancellationToken.ThrowIfCancellationRequested();
            templates.Sort((left, right) => CompareNames(left.Name, right.Name));

            var folders = new List<QueryTemplateFolder>(directories.Count);
            foreach (var entry in directories)
            {
                cancellationToken.ThrowIfCancellationRequested();
                string directory = entry.FullName;
                try
                {
                    // Junctions and symlinks can lead back to an ancestor or out
                    // to an unexpectedly large tree. Do not recurse through them.
                    if ((fileSystem.GetAttributes(entry) & FileAttributes.ReparsePoint) != 0)
                    {
                        warnings.Add("Skipped linked templates folder: " + directory);
                        continue;
                    }
                    folders.Add(ReadFolder(directory, cancellationToken, fileSystem, warnings, sha));
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is SecurityException)
                {
                    // Preserve the identity of an unreadable branch. Its absence
                    // from a partial snapshot must not be mistaken for deletion.
                    folders.Add(new QueryTemplateFolder(directory, new List<QueryTemplateFolder>(),
                        new List<QueryTemplateFile>(), false, sha));
                    warnings.Add("Could not read templates folder '" + directory + "': " + ex.Message);
                }
            }

            folders.Sort((left, right) => CompareNames(left.Name, right.Name));
            cancellationToken.ThrowIfCancellationRequested();
            return new QueryTemplateFolder(path, folders, templates, sha: sha);
        }

        private static int CompareNames(string left, string right)
        {
            int comparison = StringComparer.OrdinalIgnoreCase.Compare(left, right);
            return comparison != 0 ? comparison : StringComparer.Ordinal.Compare(left, right);
        }

        internal static string GetCommandName(string fullPath, bool isFolder, SHA256 sha = null)
        {
            if (sha == null)
            {
                using (var single = SHA256.Create())
                    return GetCommandName(fullPath, isFolder, single);
            }
            // Windows paths are case insensitive. Naming by path keeps command
            // identities stable when another file is added, removed, or reordered.
            string normalized = Path.GetFullPath(fullPath).Replace('\\', '/').TrimEnd('/').ToUpperInvariant();
            string hash = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(normalized))).Replace("-", string.Empty);
            return (isFolder ? "AxialSqlTools_Folder_" : "AxialSqlTools_Template_") + hash;
        }
    }

    internal sealed class QueryTemplateFolder
    {
        public QueryTemplateFolder(string fullPath, List<QueryTemplateFolder> folders, List<QueryTemplateFile> files,
            bool isAvailable = true, SHA256 sha = null)
        {
            FullPath = fullPath;
            Name = Path.GetFileName(fullPath);
            CommandName = QueryTemplateCatalog.GetCommandName(fullPath, true, sha);
            Folders = folders.AsReadOnly();
            Files = files.AsReadOnly();
            IsAvailable = isAvailable;
            HasUnavailableFolder = !isAvailable;
            FileCount = files.Count;
            foreach (var child in folders)
            {
                HasUnavailableFolder |= child.HasUnavailableFolder;
                FileCount += child.FileCount;
            }
        }

        public string FullPath { get; }
        public string Name { get; }
        public string CommandName { get; }
        public bool IsAvailable { get; }
        public bool HasUnavailableFolder { get; }
        public int FileCount { get; }
        public IReadOnlyList<QueryTemplateFolder> Folders { get; }
        public IReadOnlyList<QueryTemplateFile> Files { get; }
    }

    internal sealed class QueryTemplateFile
    {
        public QueryTemplateFile(string fullPath, SHA256 sha = null)
        {
            FullPath = fullPath;
            Name = Path.GetFileName(fullPath);
            CommandName = QueryTemplateCatalog.GetCommandName(fullPath, false, sha);
        }

        public string FullPath { get; }
        public string Name { get; }
        public string CommandName { get; }
    }

    internal interface IQueryTemplateFileSystem
    {
        IEnumerable<FileSystemInfo> EnumerateEntries(string path);
        FileAttributes GetAttributes(DirectoryInfo directory);
    }

    internal sealed class QueryTemplateFileSystem : IQueryTemplateFileSystem
    {
        public IEnumerable<FileSystemInfo> EnumerateEntries(string path)
            => new DirectoryInfo(path).EnumerateFileSystemInfos();
        public FileAttributes GetAttributes(DirectoryInfo directory) => directory.Attributes;
    }
}
