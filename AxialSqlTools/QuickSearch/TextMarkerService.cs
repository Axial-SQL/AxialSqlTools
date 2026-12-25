using ICSharpCode.AvalonEdit.Document;
using ICSharpCode.AvalonEdit.Rendering;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Media;
using ICSharpCode.AvalonEdit;
using System.Windows;

public class TextMarkerService : DocumentColorizingTransformer, IBackgroundRenderer
{
    private readonly TextSegmentCollection<TextMarker> markers;
    private readonly TextEditor editor;
    private Color backgroundColor = SystemColors.HighlightColor;
    private Color foregroundColor = SystemColors.HighlightTextColor;

    public TextMarkerService(TextEditor editor)
    {
        this.editor = editor;
        markers = new TextSegmentCollection<TextMarker>(editor.Document);

        editor.TextArea.TextView.BackgroundRenderers.Add(this);
        editor.TextArea.TextView.LineTransformers.Add(this);
    }

    public KnownLayer Layer => KnownLayer.Selection;

    public TextMarker Create(int startOffset, int length)
    {
        var marker = new TextMarker(startOffset, length)
        {
            BackgroundColor = backgroundColor,
            ForegroundColor = foregroundColor
        };
        markers.Add(marker);
        editor.TextArea.TextView.Redraw();
        return marker;
    }

    public void RemoveAll()
    {
        markers.Clear();
        editor.TextArea.TextView.Redraw();
    }

    public void SetColors(Color background, Color foreground)
    {
        backgroundColor = background;
        foregroundColor = foreground;
        foreach (var marker in markers)
        {
            marker.BackgroundColor = background;
            marker.ForegroundColor = foreground;
        }
        editor.TextArea.TextView.Redraw();
    }

    public void Draw(TextView textView, DrawingContext drawingContext)
    {
        if (markers == null || !markers.Any())
            return;

        foreach (var marker in markers)
        {
            foreach (var rect in BackgroundGeometryBuilder.GetRectsForSegment(textView, marker))
            {
                var brush = new SolidColorBrush(marker.BackgroundColor);
                drawingContext.DrawRectangle(brush, null, rect);
            }
        }
    }

    protected override void ColorizeLine(DocumentLine line)
    {
        foreach (var marker in markers.FindOverlappingSegments(line))
        {
            if (marker.StartOffset >= line.EndOffset || marker.EndOffset <= line.Offset) continue;
            ChangeLinePart(
                Math.Max(line.Offset, marker.StartOffset),
                Math.Min(line.EndOffset, marker.EndOffset),
                element =>
                {
                    if (marker.ForegroundColor.HasValue)
                        element.TextRunProperties.SetForegroundBrush(
                            new SolidColorBrush(marker.ForegroundColor.Value));
                });
        }
    }

    public class TextMarker : TextSegment
    {
        public TextMarker(int startOffset, int length)
        {
            StartOffset = startOffset;
            Length = length;
        }

        public Color BackgroundColor { get; set; } = SystemColors.HighlightColor;
        public Color? ForegroundColor { get; set; }
    }
}
