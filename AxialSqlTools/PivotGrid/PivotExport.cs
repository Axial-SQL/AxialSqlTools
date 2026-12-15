using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace AxialSqlTools.PivotGrid
{
    internal sealed class PivotExportRow
    {
        public object[] Cells { get; }
        public int OutlineLevel { get; }
        public bool Subtotal { get; }
        public bool GrandTotal { get; }

        public PivotExportRow(object[] cells, int outlineLevel = 0, bool subtotal = false, bool grandTotal = false)
        {
            Cells = cells;
            OutlineLevel = outlineLevel;
            Subtotal = subtotal;
            GrandTotal = grandTotal;
        }
    }

    internal static class PivotExport
    {
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

        // The caller supplies only the visible, ordered projection, including its pinned total.
        // Write beside the destination so failure or cancellation cannot truncate a previous export.
        internal static void Save(string filePath, string[] headers, int labelColumns,
            IEnumerable<PivotExportRow> rows, CancellationToken token, bool percent = false)
        {
            token.ThrowIfCancellationRequested();
            string path = Path.GetFullPath(filePath);
            string extension = Path.GetExtension(path);
            bool csv = extension.Equals(".csv", StringComparison.OrdinalIgnoreCase);
            if (!csv && !extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Choose an .xlsx or .csv file.");
            if (headers.Length == 0 || labelColumns < 0 || labelColumns > headers.Length)
                throw new InvalidOperationException("Invalid pivot export columns.");

            bool replace = File.Exists(path);
            string temporary = Path.Combine(Path.GetDirectoryName(path), Path.GetRandomFileName());
            bool created = false;
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
                {
                    created = true;
                    var records = CheckedRows(rows, headers.Length, token);
                    if (csv) WriteCsv(stream, headers, labelColumns, records, percent);
                    else WriteWorkbook(stream, headers, labelColumns, records, percent);
                }
                token.ThrowIfCancellationRequested();
                if (replace) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
                created = false;
            }
            finally
            {
                if (created) File.Delete(temporary);
            }
        }

        private static IEnumerable<PivotExportRow> CheckedRows(IEnumerable<PivotExportRow> rows, int columns,
            CancellationToken token)
        {
            foreach (var row in rows)
            {
                token.ThrowIfCancellationRequested();
                if (row.Cells.Length != columns)
                    throw new InvalidOperationException("A pivot row does not match the exported columns.");
                yield return row;
            }
        }

        private static bool IsNumber(object value) => value is decimal || value is int || value is uint ||
            value is long || value is ulong || value is short || value is byte || value is double || value is float;

        private static string Label(object value, bool grouping) => value == null || value == DBNull.Value
            ? (grouping ? "(NULL)" : "") : Convert.ToString(value, Invariant);

        private static void WriteCsv(Stream stream, string[] headers, int labelColumns,
            IEnumerable<PivotExportRow> rows, bool percent)
        {
            using (var writer = new StreamWriter(stream, new UTF8Encoding(true, true)))
            {
                void WriteLine(object[] cells)
                {
                    for (int i = 0; i < cells.Length; i++)
                    {
                        if (i != 0) writer.Write(',');
                        object value = cells[i];
                        if (i >= labelColumns && IsNumber(value))
                        {
                            writer.Write(percent
                                ? Convert.ToDecimal(value, Invariant).ToString("0.############################%", Invariant)
                                : Convert.ToString(value, Invariant));
                            continue;
                        }

                        string text = Label(value, i < labelColumns);
                        writer.Write('"');
                        if (LooksLikeFormula(text)) writer.Write('\'');
                        writer.Write(text.Replace("\"", "\"\""));
                        writer.Write('"');
                    }
                    writer.Write("\r\n");
                }
                WriteLine(headers);
                foreach (var row in rows) WriteLine(row.Cells);
            }
        }

        // Quoting alone does not prevent spreadsheets evaluating untrusted labels or field names.
        private static bool LooksLikeFormula(string text)
        {
            foreach (char c in text)
            {
                if ("=+-@\t\r\n＝＋－＠".IndexOf(c) >= 0) return true;
                if (!char.IsWhiteSpace(c) && !char.IsControl(c) &&
                    char.GetUnicodeCategory(c) != UnicodeCategory.Format) return false;
            }
            return false;
        }

        private static void WriteWorkbook(Stream stream, string[] headers, int labelColumns,
            IEnumerable<PivotExportRow> rows, bool percent)
        {
            using (var document = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook))
            {
                var book = document.AddWorkbookPart();
                var sheet = book.AddNewPart<WorksheetPart>();
                book.Workbook = new Workbook(new BookViews(new WorkbookView()),
                    new Sheets(new Sheet { Id = book.GetIdOfPart(sheet), SheetId = 1U, Name = "Pivot" }));
                book.AddNewPart<WorkbookStylesPart>().Stylesheet = CreateStyles();

                // Stream individual cells, avoiding an in-memory copy of the entire worksheet.
                using (var writer = OpenXmlWriter.Create(sheet))
                {
                    writer.WriteStartElement(new Worksheet());
                    writer.WriteElement(new SheetProperties(new OutlineProperties { SummaryBelow = false }));
                    var pane = new Pane
                    {
                        State = PaneStateValues.Frozen, VerticalSplit = 1, TopLeftCell = ColumnName(labelColumns) + "2",
                        ActivePane = labelColumns > 0 ? PaneValues.BottomRight : PaneValues.BottomLeft
                    };
                    if (labelColumns > 0) pane.HorizontalSplit = labelColumns;
                    writer.WriteElement(new SheetViews(new SheetView(pane) { WorkbookViewId = 0U }));
                    var names = new string[headers.Length];
                    var columns = new Columns();
                    int headerLines = 2;
                    for (int i = 0; i < headers.Length; i++)
                    {
                        names[i] = ColumnName(i);
                        headerLines = Math.Max(headerLines, (headers[i].Length + 39) / 40);
                        columns.Append(new Column
                        {
                            Min = (uint)i + 1, Max = (uint)i + 1, CustomWidth = true,
                            Width = Math.Min(44, Math.Max(i < labelColumns ? 24 : 18, headers[i].Length + 3))
                        });
                    }
                    writer.WriteElement(columns);
                    writer.WriteStartElement(new SheetData());
                    writer.WriteStartElement(new Row { RowIndex = 1U, Height = 18 * Math.Min(6, headerLines), CustomHeight = true });
                    for (int i = 0; i < headers.Length; i++)
                        writer.WriteElement(TextCell(names[i] + "1", headers[i], 6U));
                    writer.WriteEndElement();

                    uint index = 1;
                    foreach (var row in rows)
                    {
                        var current = new Row { RowIndex = ++index };
                        if (row.OutlineLevel > 0) current.OutlineLevel = checked((byte)row.OutlineLevel);
                        writer.WriteStartElement(current);
                        string rowNumber = index.ToString(Invariant);
                        uint style = row.GrandTotal ? 2U : row.Subtotal ? 1U : 0U;
                        for (int i = 0; i < row.Cells.Length; i++)
                        {
                            string address = names[i] + rowNumber;
                            object value = row.Cells[i];
                            bool grouping = i < labelColumns;
                            string text = Label(value, grouping);
                            if (!grouping && (value == null || value == DBNull.Value))
                                writer.WriteElement(new Cell { CellReference = address, StyleIndex = style });
                            else if (!grouping && IsNumber(value) && (percent || FitsExcelPrecision(text)))
                                writer.WriteElement(new Cell(new CellValue(text))
                                {
                                    CellReference = address, StyleIndex = percent ? style + 3 : style,
                                    DataType = CellValues.Number
                                });
                            else writer.WriteElement(TextCell(address, text, style));
                        }
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement(); // sheetData
                    writer.WriteEndElement(); // worksheet
                }
            }
        }

        // Excel retains 15 significant decimal digits. Preserve larger values as literal text.
        private static bool FitsExcelPrecision(string text) =>
            text.Replace(".", "").TrimStart('-', '0').TrimEnd('0').Length <= 15;

        private static string ColumnName(int index)
        {
            string name = "";
            for (int n = index + 1; n > 0; n = (n - 1) / 26)
                name = (char)('A' + (n - 1) % 26) + name;
            return name;
        }

        private static readonly Regex ExcelEscape = new Regex("_(?=x[0-9A-Fa-f]{4}_)");

        private static Cell TextCell(string address, string text, uint style)
        {
            if (text.Length > 32767)
                throw new InvalidOperationException("Cell " + address + " exceeds Excel's 32,767 character limit. Choose CSV.");
            // Preserve literal SpreadsheetML escapes, carriage returns and XML-invalid SQL text.
            string encoded = ExcelEscape.Replace(text, "_x005F_");
            var buffer = new StringBuilder(encoded.Length);
            for (int i = 0; i < encoded.Length; i++)
            {
                char c = encoded[i];
                if (c != '\r' && XmlConvert.IsXmlChar(c)) buffer.Append(c);
                else if (char.IsSurrogatePair(encoded, i)) buffer.Append(c).Append(encoded[++i]);
                else buffer.Append("_x").Append(((int)c).ToString("X4", Invariant)).Append('_');
            }
            var content = new Text(buffer.ToString()) { Space = SpaceProcessingModeValues.Preserve };
            return new Cell(new InlineString(content))
            {
                CellReference = address, StyleIndex = style, DataType = CellValues.InlineString
            };
        }

        private static Stylesheet CreateStyles()
        {
            Font Bold(string rgb) => new Font(new Bold(), new Color { Rgb = rgb });
            Fill Solid(string rgb) => new Fill(new PatternFill(new ForegroundColor { Rgb = rgb })
                { PatternType = PatternValues.Solid });
            CellFormat Format(uint font, uint fill, uint number = 0) => new CellFormat
            {
                FontId = font, FillId = fill, BorderId = 0U, FormatId = 0U, NumberFormatId = number,
                ApplyFont = true, ApplyFill = true, ApplyNumberFormat = true
            };
            var header = Format(2, 3);
            header.Alignment = new Alignment { WrapText = true, Vertical = VerticalAlignmentValues.Center };
            header.ApplyAlignment = true;

            return new Stylesheet(
                new Fonts(new Font(new FontSize { Val = 11 }, new FontName { Val = "Calibri" }),
                    Bold("FF153A5D"), Bold("FFFFFFFF")),
                new Fills(new Fill(new PatternFill { PatternType = PatternValues.None }),
                    new Fill(new PatternFill { PatternType = PatternValues.Gray125 }),
                    Solid("FFE3EFF8"), Solid("FF17486F")),
                new Borders(new Border()),
                new CellStyleFormats(new CellFormat { FontId = 0U, FillId = 0U, BorderId = 0U, NumberFormatId = 0U }),
                // Body, subtotal, grand total. Repeat with Excel's built-in 0.00% format, then header.
                new CellFormats(Format(0, 0), Format(1, 2), Format(2, 3),
                    Format(0, 0, 10), Format(1, 2, 10), Format(2, 3, 10), header),
                new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U }));
        }
    }
}
