using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace AxialSqlTools
{
    internal enum EmailDelivery
    {
        ExcelWithPreview,
        Excel,
        Inline,
        Csv,
        Zip
    }

    internal static class EmailAttachment
    {
        private static readonly string TempRoot = Path.Combine(Path.GetTempPath(), "AxialSQL", "GridToEmail");
        private static readonly Regex ReservedName = new Regex(
            @"^(CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|COM[1-9¹²³]|LPT[1-9¹²³]) *(?:\.|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static string Extension(EmailDelivery mode, int resultCount)
        {
            switch (mode)
            {
                case EmailDelivery.ExcelWithPreview:
                case EmailDelivery.Excel: return ".xlsx";
                case EmailDelivery.Csv: return resultCount > 1 ? ".zip" : ".csv";
                case EmailDelivery.Zip: return ".zip";
                case EmailDelivery.Inline: return string.Empty;
                default: throw new ArgumentOutOfRangeException(nameof(mode));
            }
        }

        internal static string GetName(string baseName, EmailDelivery mode, int resultCount)
        {
            if (mode == EmailDelivery.Inline)
                return string.Empty;

            string stem = Regex.Replace((baseName ?? string.Empty).Trim(), @"\.(xlsx|csv|zip)$", "",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).TrimEnd();
            if (stem.Length == 0 || stem.EndsWith(".", StringComparison.Ordinal) ||
                Regex.IsMatch(stem, @"[<>:""/\\|?*\x00-\x1F\u202A-\u202E\u2066-\u2069]") ||
                ReservedName.IsMatch(stem))
                throw new ArgumentException("Enter a valid attachment name without a folder path.");

            return stem + Extension(mode, resultCount);
        }

        // Each build owns one folder. Renames, retries and concurrent previews cannot overwrite other files.
        internal static string Build(List<DataTable> tables, EmailDelivery mode, string sourceQuery,
            SettingsManager.ExcelExportSettings settings, string fileName, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (mode == EmailDelivery.Inline)
                return null;
            if (tables == null || tables.Count == 0)
                throw new InvalidOperationException("Select at least one result set.");

            string directory = Path.Combine(TempRoot, Guid.NewGuid().ToString("N"));
            string path = Path.Combine(directory, GetName(fileName, mode, tables.Count));
            Directory.CreateDirectory(directory);
            try
            {
                if (mode == EmailDelivery.Csv)
                {
                    WriteCsvFiles(path, tables, token);
                }
                else
                {
                    foreach (DataTable table in tables)
                    {
                        // The header occupies the first Excel row.
                        if (table.Rows.Count > 1048575 || table.Columns.Count > 16384)
                            throw new InvalidOperationException("The results exceed Excel worksheet limits. Choose CSV instead.");
                    }

                    string workbook = mode == EmailDelivery.Zip ? Path.ChangeExtension(path, ".xlsx") : path;
                    try
                    {
                        ExcelExport.WriteWorkbook(tables, workbook, sourceQuery, settings, token, emailExport: true);
                        if (mode == EmailDelivery.Zip)
                        {
                            token.ThrowIfCancellationRequested();
                            using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
                                archive.CreateEntryFromFile(workbook, Path.GetFileName(workbook));
                        }
                    }
                    finally
                    {
                        if (mode == EmailDelivery.Zip)
                            File.Delete(workbook);
                    }
                }
                token.ThrowIfCancellationRequested();
                return path;
            }
            catch
            {
                Delete(path);
                throw;
            }
        }

        internal static void Delete(string path)
        {
            if (string.IsNullOrEmpty(path))
                return;

            try
            {
                string directory = Path.GetDirectoryName(Path.GetFullPath(path));
                if (!string.Equals(Path.GetDirectoryName(directory), TempRoot, StringComparison.OrdinalIgnoreCase)
                    || !Guid.TryParseExact(Path.GetFileName(directory), "N", out _))
                    return;

                File.Delete(path);
                Directory.Delete(directory);
            }
            // A locked file must not hide a send error or trigger recursive deletion.
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static void WriteCsvFiles(string path, List<DataTable> tables, CancellationToken token)
        {
            if (tables.Count == 1)
            {
                using (var file = File.Create(path))
                    WriteCsv(file, tables[0], token);
                return;
            }

            using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                foreach (DataTable table in tables)
                {
                    token.ThrowIfCancellationRequested();
                    var entry = archive.CreateEntry(GetName(table.TableName, EmailDelivery.Csv, 1));
                    using (var file = entry.Open())
                        WriteCsv(file, table, token);
                }
            }
        }

        private static void WriteCsv(Stream file, DataTable table, CancellationToken token)
        {
            // The BOM lets Excel identify non-ASCII text when opening a CSV directly.
            using (var writer = new StreamWriter(file, new UTF8Encoding(true)))
            {
                foreach (DataColumn column in table.Columns)
                {
                    var heading = column.ExtendedProperties["columnName"] as string ?? column.ColumnName;
                    WriteField(writer, heading, column.Ordinal);
                }
                writer.Write("\r\n");
                foreach (DataRow row in table.Rows)
                {
                    token.ThrowIfCancellationRequested();
                    foreach (DataColumn column in table.Columns)
                        WriteField(writer, row[column], column.Ordinal);
                    writer.Write("\r\n");
                }
            }
        }

        private static void WriteField(TextWriter writer, object value, int ordinal)
        {
            if (ordinal > 0)
                writer.Write(',');

            string text = Convert.ToString(value, CultureInfo.InvariantCulture);
            writer.Write('"');
            // CSV quoting alone does not prevent Excel from interpreting a text cell as a formula.
            // Keep typed negative numbers numeric and apply the same protection to column headings.
            if (value is string || value is char)
            {
                int index = 0;
                while (index < text.Length && (char.IsWhiteSpace(text[index]) || text[index] == '\uFEFF'))
                    index++;
                if (index < text.Length && "=+-@＝＋－＠".IndexOf(text[index]) >= 0)
                    writer.Write('\'');
            }
            writer.Write(text.Replace("\"", "\"\""));
            writer.Write('"');
        }
    }
}
