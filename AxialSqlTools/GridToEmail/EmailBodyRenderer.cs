using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Documents;
using EmailList = System.Windows.Documents.List;

namespace AxialSqlTools
{
    internal static class EmailBodyRenderer
    {
        public static string ToHtml(FlowDocument message, List<DataTable> inlineTables, int rowLimit,
            bool hasAttachment, string server, string database)
        {
            var content = new EmailBodyContent(inlineTables, rowLimit, hasAttachment, server, database);
            return content.ToHtml(html => WriteBlocks(message.Blocks, html, null));
        }

        public static FlowDocument Preview(FlowDocument message, List<DataTable> inlineTables, int rowLimit,
            bool hasAttachment, string server, string database)
        {
            var content = new EmailBodyContent(inlineTables, rowLimit, hasAttachment, server, database);
            var document = new FlowDocument
            {
                FontFamily = message.FontFamily,
                FontSize = message.FontSize,
                PagePadding = new Thickness(0)
            };
            document.SetResourceReference(FlowDocument.ForegroundProperty, "AxialThemeForegroundBrush");
            WriteBlocks(message.Blocks, null, document.Blocks);

            foreach (var result in content.Results)
            {
                // Let the viewer scroll wide grids instead of wrapping each character.
                document.MinPageWidth = Math.Max(document.MinPageWidth, result.ColumnCount * 88.0);
                document.Blocks.Add(new Paragraph(new Run(result.Title))
                {
                    FontWeight = FontWeights.SemiBold,
                    Margin = new Thickness(0, 12, 0, 8)
                });
                document.Blocks.Add(PreviewTable(result));
                if (result.Notice != null)
                    document.Blocks.Add(new Paragraph(new Run(result.Notice)) { FontSize = 12, Margin = new Thickness(0, 6, 0, 4) });
            }
            if (content.Footer.Length > 0)
            {
                var footer = new Paragraph(new Run(content.Footer))
                {
                    FontSize = 12,
                    Margin = new Thickness(0, 14, 0, 0),
                    Padding = new Thickness(0, 10, 0, 0),
                    BorderThickness = new Thickness(0, 1, 0, 0)
                };
                footer.SetResourceReference(Block.BorderBrushProperty, "AxialThemeSubtleBorderBrush");
                document.Blocks.Add(footer);
            }
            return document;
        }

        // Project the same allowlist into either HTML or a detached document.
        // Never load draft text as markup or copy embedded objects/links into preview.
        private static void WriteBlocks(BlockCollection blocks, StringBuilder html, BlockCollection preview)
        {
            if (blocks.Count == 1 && blocks.FirstBlock is Paragraph empty && empty.Inlines.Count == 0)
                return;

            foreach (Block block in blocks)
            {
                if (block is Paragraph paragraph)
                {
                    html?.Append("<p style='margin:0 0 10px;white-space:pre-wrap'>");
                    int start = html?.Length ?? 0;
                    var copy = preview == null ? null : new Paragraph { Margin = new Thickness(0, 0, 0, 10) };
                    WriteInlines(paragraph.Inlines, html, copy?.Inlines, Underlined(paragraph.TextDecorations));
                    if (html?.Length == start) html.Append("<br>");
                    html?.Append("</p>");
                    preview?.Add(copy);
                }
                else if (block is EmailList list)
                {
                    bool ordered = list.MarkerStyle != TextMarkerStyle.Disc
                        && list.MarkerStyle != TextMarkerStyle.Circle && list.MarkerStyle != TextMarkerStyle.Square
                        && list.MarkerStyle != TextMarkerStyle.Box && list.MarkerStyle != TextMarkerStyle.None;
                    html?.Append(ordered ? $"<ol start='{list.StartIndex}'>" : "<ul>");
                    var copy = preview == null ? null : new EmailList
                    {
                        MarkerStyle = ordered ? TextMarkerStyle.Decimal : TextMarkerStyle.Disc,
                        StartIndex = list.StartIndex
                    };
                    foreach (ListItem item in list.ListItems)
                    {
                        html?.Append("<li>");
                        var itemCopy = copy == null ? null : new ListItem();
                        WriteBlocks(item.Blocks, html, itemCopy?.Blocks);
                        copy?.ListItems.Add(itemCopy);
                        html?.Append("</li>");
                    }
                    preview?.Add(copy);
                    html?.Append(ordered ? "</ol>" : "</ul>");
                }
                else if (block is Section section)
                {
                    WriteBlocks(section.Blocks, html, preview);
                }
            }
        }

        private static bool Underlined(TextDecorationCollection decorations)
        {
            return decorations != null && decorations.Any(d => d.Location == TextDecorationLocation.Underline);
        }

        private static void WriteInlines(InlineCollection inlines, StringBuilder html, InlineCollection preview, bool underline)
        {
            foreach (Inline inline in inlines)
            {
                bool line = underline || Underlined(inline.TextDecorations);
                if (inline is Run run && !string.IsNullOrEmpty(run.Text))
                {
                    bool bold = run.FontWeight.ToOpenTypeWeight() >= 600;
                    bool italic = run.FontStyle == FontStyles.Italic || run.FontStyle == FontStyles.Oblique;
                    if (html != null)
                        EmailBodyContent.AppendRun(html, run.Text, bold, italic, line);
                    if (preview != null)
                    {
                        var copy = new Run(run.Text);
                        if (bold) copy.FontWeight = FontWeights.Bold;
                        if (italic) copy.FontStyle = FontStyles.Italic;
                        if (line) copy.TextDecorations = TextDecorations.Underline;
                        preview.Add(copy);
                    }
                }
                else if (inline is LineBreak)
                {
                    html?.Append("<br>");
                    preview?.Add(new LineBreak());
                }
                else if (inline is Span span)
                {
                    WriteInlines(span.Inlines, html, preview, line);
                }
            }
        }

        private static Table PreviewTable(EmailBodyContent.Result result)
        {
            var table = new Table { CellSpacing = 0, FontSize = 13, Margin = new Thickness(0) };
            var group = new TableRowGroup();
            table.RowGroups.Add(group);
            for (int r = -1; r < result.VisibleRows; r++)
            {
                var row = new TableRow();
                group.Rows.Add(row);
                bool header = r < 0;
                if (header)
                    row.SetResourceReference(TextElement.ForegroundProperty, "AxialThemeGridHeaderForegroundBrush");
                if (header || r % 2 == 1)
                    row.SetResourceReference(TextElement.BackgroundProperty,
                        header ? "AxialThemeGridHeaderBackgroundBrush" : "AxialThemeGridAlternateRowBrush");
                for (int c = 0; c < result.ColumnCount; c++)
                {
                    string text = header ? result.Header(c) : result.Value(r, c);
                    var value = new Paragraph(new Run(text))
                    {
                        Margin = new Thickness(0),
                        TextAlignment = result.IsNumeric(c) ? TextAlignment.Right : TextAlignment.Left,
                        FontWeight = header ? FontWeights.SemiBold : FontWeights.Normal
                    };
                    var cell = new TableCell(value)
                    {
                        Padding = new Thickness(9, 6, 9, 6),
                        BorderThickness = new Thickness(0, 0, 0, 1)
                    };
                    cell.SetResourceReference(TableCell.BorderBrushProperty, "AxialThemeSubtleBorderBrush");
                    row.Cells.Add(cell);
                }
            }
            return table;
        }
    }
}
