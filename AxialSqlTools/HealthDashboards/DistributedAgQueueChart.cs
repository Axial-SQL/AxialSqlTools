using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Media;

namespace AxialSqlTools
{
    /// <summary>Draws the observed queue on an elapsed-time axis, leaving unsampled periods blank.</summary>
    public sealed class DistributedAgQueueChart : FrameworkElement
    {
        private static readonly Typeface Font = new Typeface("Segoe UI");
        private static readonly string[] Units = { "KB", "MB", "GB", "TB", "PB", "EB" };
        private IReadOnlyList<DistributedAgQueuePoint> points = Array.Empty<DistributedAgQueuePoint>();
        private DateTime endUtc;

        public DistributedAgQueueChart()
        {
            ClipToBounds = true;
            ToolTip = "Session samples in local time. Gaps indicate missing observations.";
        }

        internal void SetSeries(IReadOnlyList<DistributedAgQueuePoint> series, DateTime utcNow)
        {
            endUtc = utcNow;
            points = series ?? Array.Empty<DistributedAgQueuePoint>();
            var latest = points.LastOrDefault().ValueKb;
            AutomationProperties.SetName(this, latest.HasValue
                ? "Latest queue size " + latest.Value.ToString("N0", CultureInfo.CurrentCulture) + " KB"
                : "Latest queue size unavailable");
            InvalidateVisual();
        }

        protected override Size MeasureOverride(Size availableSize) =>
            new Size(Math.Min(availableSize.Width, 245), Math.Min(availableSize.Height, 100));

        private FormattedText Label(string text, Brush brush) =>
            new FormattedText(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, Font, 11,
                brush, VisualTreeHelper.GetDpi(this).PixelsPerDip);

        protected override void OnRender(DrawingContext dc)
        {
            if (ActualWidth < 140 || ActualHeight < 60) return;

            var muted = TryFindResource("AxialThemeMutedForegroundBrush") as Brush ?? SystemColors.WindowTextBrush;
            var accent = TryFindResource("AxialThemeChartBrush") as Brush ?? SystemColors.WindowTextBrush;
            var border = TryFindResource("AxialThemeBorderBrush") as Brush ?? SystemColors.WindowTextBrush;
            var window = DistributedAgQueueHistory.Window;
            var samples = points.Where(p => endUtc >= p.TimestampUtc && endUtc - p.TimestampUtc <= window).ToList();
            var peak = samples.Max(p => p.ValueKb);
            if (!peak.HasValue)
            {
                var message = Label("No queue samples available", muted);
                dc.DrawText(message, new Point((ActualWidth - message.Width) / 2, (ActualHeight - message.Height) / 2));
                return;
            }

            double divisor = 1;
            int unit = 0;
            while (unit < Units.Length - 1 && peak.Value >= divisor * 1024)
            {
                divisor *= 1024;
                unit++;
            }
            double max = Math.Max(1, peak.Value / divisor);
            double magnitude = Math.Pow(10, Math.Floor(Math.Log10(max)));
            max = Math.Ceiling(max / magnitude) * magnitude;
            var labels = new[]
            {
                Label("0", muted),
                Label((max / 2).ToString("0.#") + " " + Units[unit], muted),
                Label(max.ToString("0.#") + " " + Units[unit], muted)
            };
            double left = labels.Max(l => l.Width) + 8;
            double right = ActualWidth - 5;
            double bottom = ActualHeight - 22;
            double height = bottom - 9;

            var dashed = new Pen(border, 1) { DashStyle = DashStyles.Dash };
            for (int i = 0; i < labels.Length; i++)
            {
                double y = bottom - i * height / 2;
                var text = labels[i];
                dc.DrawLine(i == 0 ? new Pen(border, 1) : dashed, new Point(left, y), new Point(right, y));
                dc.DrawText(text, new Point(left - text.Width - 8, y - text.Height / 2));
            }

            // Keep time spacing proportional when the user changes the refresh interval.
            int divisions = right - left >= 160 ? 3 : 1;
            for (int i = 0; i <= divisions; i++)
            {
                double fraction = (double)i / divisions;
                var clock = endUtc.AddSeconds((fraction - 1) * window.TotalSeconds).ToLocalTime();
                var label = Label(clock.ToString("HH:mm", CultureInfo.InvariantCulture), muted);
                double x = left + fraction * (right - left);
                if (i == divisions) x -= label.Width;
                else if (i != 0) x -= label.Width / 2;
                dc.DrawText(label, new Point(x, bottom + 5));
            }

            var stroke = new Pen(accent, 2) { LineJoin = PenLineJoin.Round };
            Brush fill = null;
            if (!SystemParameters.HighContrast && accent is SolidColorBrush series)
            {
                var color = series.Color;
                fill = new LinearGradientBrush(color, Color.FromArgb(0, color.R, color.G, color.B), 90) { Opacity = 0.2 };
            }
            var segment = new List<Point>();
            foreach (var point in samples)
            {
                if (point.BreakBefore || !point.ValueKb.HasValue)
                {
                    DrawSegment(dc, segment, bottom, stroke, fill);
                    segment.Clear();
                }
                if (!point.ValueKb.HasValue) continue;
                double age = (endUtc - point.TimestampUtc).TotalSeconds / window.TotalSeconds;
                segment.Add(new Point(right - age * (right - left), bottom - point.ValueKb.Value / divisor / max * height));
            }
            DrawSegment(dc, segment, bottom, stroke, fill);
            if (samples.Count(p => p.ValueKb.HasValue) == 1 && samples.Last().ValueKb.HasValue)
            {
                var hint = Label("Waiting for next sample", muted);
                dc.DrawText(hint, new Point((left + right - hint.Width) / 2, bottom - height * 0.8));
            }
        }

        private static void DrawSegment(DrawingContext dc, List<Point> segment, double bottom, Pen stroke, Brush fill)
        {
            if (segment.Count == 0) return;
            var last = segment[segment.Count - 1];
            if (segment.Count > 1)
            {
                var curve = new StreamGeometry();
                using (var path = curve.Open())
                {
                    path.BeginFigure(new Point(segment[0].X, bottom), true, false);
                    path.LineTo(segment[0], false, false);
                    for (int i = 1; i < segment.Count; i++) path.LineTo(segment[i], true, false);
                    path.LineTo(new Point(last.X, bottom), false, false);
                }
                curve.Freeze();
                dc.DrawGeometry(fill, stroke, curve);
            }
            dc.DrawEllipse(stroke.Brush, null, last, 3.5, 3.5);
        }
    }
}
