using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;

namespace AxialSqlTools
{
    // Draw each chart as one WPF visual. The data is a fixed set of equal-duration
    // buckets, including explicit NaNs for periods when no measurement was made.
    internal sealed class HealthChart : FrameworkElement
    {
        // The legend, stacked bars and hover readout use the same brushes in wait group order.
        private static readonly string[] SeriesKeys =
        {
            "AxialThemeStatusWarningBrush", "AxialThemeChartBrush",
            "AxialThemeChartSecondaryBrush", "AxialThemeMutedForegroundBrush"
        };
        private Brush[] series;
        private static readonly Typeface Font = new Typeface("Segoe UI");
        private static readonly Typeface Bold = new Typeface("Segoe UI Semibold");
        private IReadOnlyList<DateTime> times = Array.Empty<DateTime>();
        private IReadOnlyList<double[]> values = Array.Empty<double[]>();
        private string[] labels = Array.Empty<string>();
        private string unit;
        private bool stacked, sparkline, alert;
        private readonly HashSet<int> hidden = new HashSet<int>();
        private DrawingGroup drawing;
        private Rect area = Rect.Empty;
        private int hover = -1;
        private DateTime? pinned;
        private int Count => Math.Min(times.Count, values.Count);

        public HealthChart()
        {
            ClipToBounds = true;
        }

        internal void RefreshTheme()
        {
            series = null;
            Redraw();
        }

        internal Brush SeriesBrush(int index)
        {
            if (series == null) series = CreateSeriesBrushes();
            return series[index % series.Length];
        }

        private Brush[] CreateSeriesBrushes()
        {
            var brushes = Array.ConvertAll(SeriesKeys, key => TryFindResource(key) as Brush ?? Foreground);
            var distinct = new HashSet<Color>();
            if (!SystemParameters.HighContrast &&
                Array.TrueForAll(brushes, brush => brush is SolidColorBrush solid && distinct.Add(solid.Color)))
                return brushes;

            // High Contrast and monochrome themes can produce four identical solid fills.
            // Keep the first solid and cut stripes, diagonals and dots out of the others.
            var background = TryFindResource("AxialThemeBackgroundBrush") as Brush ?? SystemColors.WindowBrush;
            var tile = new Rect(0, 0, 6, 6);
            var stroke = new Pen(background, 2);
            for (int i = 1; i < brushes.Length; i++)
            {
                var pattern = new DrawingGroup();
                using (var dc = pattern.Open())
                {
                    dc.DrawRectangle(brushes[i], null, tile);
                    if (i == 1) dc.DrawLine(stroke, new Point(0, 3), new Point(6, 3));
                    else if (i == 2) dc.DrawLine(stroke, tile.BottomLeft, tile.TopRight);
                    else dc.DrawEllipse(background, null, new Point(3, 3), 1.75, 1.75);
                }
                brushes[i] = new DrawingBrush(pattern)
                {
                    TileMode = TileMode.Tile, Viewport = tile, Viewbox = tile,
                    ViewportUnits = BrushMappingMode.Absolute, ViewboxUnits = BrushMappingMode.Absolute
                };
            }
            return brushes;
        }

        internal bool IsVisibleSeries(int index) => !hidden.Contains(index);

        internal void ToggleSeries(int index)
        {
            if (index < 0 || index >= SeriesKeys.Length) return;
            if (!hidden.Add(index)) hidden.Remove(index);
            // Clicking the last visible category restores the complete stack.
            if (hidden.Count == SeriesKeys.Length) hidden.Clear();
            Redraw();
        }

        internal void Plot(IReadOnlyList<DateTime> times, IReadOnlyList<double[]> values, string[] labels,
            bool stacked, bool sparkline, string unit, bool alert = false)
        {
            if (this.stacked != stacked || this.labels.Length != labels.Length ||
                (labels.Length > 0 && this.labels[0] != labels[0]))
                pinned = null;

            bool measureChanged = this.sparkline != sparkline;
            this.times = times;
            this.values = values;
            this.labels = labels;
            this.stacked = stacked;
            this.sparkline = sparkline;
            this.unit = unit ?? string.Empty;
            this.alert = alert;
            IsHitTestVisible = Focusable = !sparkline;
            Cursor = sparkline ? null : Cursors.Cross;

            // Keep the selected timestamp, not its old column, as the window advances.
            hover = -1;
            if (pinned.HasValue)
            {
                // Polls can shift the bin boundaries. Select the bucket containing the pinned time.
                for (int i = 0; i < Count; i++)
                    if (times[i] >= pinned.Value && times[i] - pinned.Value < Interval) { hover = i; break; }
                if (hover < 0) pinned = null;
            }
            if (IsMouseOver && !pinned.HasValue) hover = IndexAt(Mouse.GetPosition(this));
            if (measureChanged) InvalidateMeasure();
            Redraw();
        }

        private void Redraw()
        {
            drawing = null;
            InvalidateVisual();
        }

        private TimeSpan Interval => Count < 2 ? TimeSpan.FromTicks(1) : times[1] - times[0];

        protected override Size MeasureOverride(Size availableSize) =>
            new Size(Math.Min(availableSize.Width, sparkline ? 70 : 350), Math.Min(availableSize.Height, sparkline ? 28 : 186));

        protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
        {
            Redraw();
            base.OnDpiChanged(oldDpi, newDpi);
        }

        protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
        {
            drawing = null;
            base.OnRenderSizeChanged(sizeInfo);
        }

        private double Value(int i, int j)
        {
            double[] row = values[i];
            return row != null && j < row.Length && row[j] >= 0 && !double.IsInfinity(row[j]) ? row[j] : double.NaN;
        }

        private double Total(int i)
        {
            if (!stacked) return Value(i, 0);
            double total = 0;
            for (int j = 0; j < labels.Length; j++)
                if (IsVisibleSeries(j)) total += Value(i, j);
            return total;
        }

        private static double Ceiling(double peak)
        {
            if (peak <= 0) return 1;
            double order = Math.Pow(10, Math.Floor(Math.Log10(peak)));
            foreach (double step in new[] { 1, 1.2, 1.6, 2, 2.4, 3, 4, 5, 6, 8, 10 })
                if (order * step >= peak) return order * step;
            return peak;
        }

        private FormattedText Text(string text, Brush brush, bool bold = false) =>
            new FormattedText(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, bold ? Bold : Font,
                12, brush, VisualTreeHelper.GetDpi(this).PixelsPerDip);

        private Brush Foreground => TryFindResource("AxialThemeForegroundBrush") as Brush ?? SystemColors.WindowTextBrush;
        private Brush Rule => TryFindResource("AxialThemeSubtleBorderBrush") as Brush ?? SystemColors.ActiveBorderBrush;

        protected override void OnRender(DrawingContext dc)
        {
            if (ActualWidth < 6 || ActualHeight < 6) return;
            // Mouse movement only redraws the guide and tooltip, not every bar and axis.
            if (drawing == null)
            {
                drawing = new DrawingGroup();
                using (DrawingContext plot = drawing.Open()) DrawPlot(plot);
            }
            dc.DrawDrawing(drawing);
            if (!sparkline && !area.IsEmpty && hover >= 0 && hover < Count)
                DrawHover(dc, hover);
        }

        private void DrawPlot(DrawingContext dc)
        {
            area = Rect.Empty;
            if (Count == 0 || labels.Length == 0) return;
            double min = double.PositiveInfinity, max = 0;
            var totals = new double[Count];
            for (int i = 0; i < Count; i++)
            {
                double value = totals[i] = Total(i);
                if (double.IsNaN(value)) continue;
                min = Math.Min(min, value);
                max = Math.Max(max, value);
            }
            if (double.IsPositiveInfinity(min))
            {
                if (!sparkline)
                {
                    var empty = Text("No samples in this window", Foreground);
                    dc.DrawText(empty, new Point(Math.Max(0, (ActualWidth - empty.Width) / 2), (ActualHeight - empty.Height) / 2));
                }
                return;
            }

            bool blocked = labels[0].StartsWith("Blocked", StringComparison.OrdinalIgnoreCase);
            string lineKey = alert ? "AxialThemeStatusErrorBrush" :
                sparkline && blocked ? "AxialThemeStatusSuccessBrush" : "AxialThemeChartBrush";
            var line = TryFindResource(lineKey) as Brush ?? Foreground;
            if (sparkline)
            {
                area = new Rect(1, 2, ActualWidth - 2, ActualHeight - 4);
                if (blocked) min = 0;
                DrawLine(dc, totals, min, Math.Max(max, min + 1), line);
                return;
            }

            double top = unit == "%" ? Math.Max(100, max) : Ceiling(max * 1.02);
            DrawAxes(dc, top);
            if (area.IsEmpty) return;
            if (stacked)
            {
                double width = area.Width / Count;
                for (int i = 0; i < Count; i++)
                {
                    if (double.IsNaN(totals[i])) continue;
                    double bottom = area.Bottom;
                    for (int j = labels.Length - 1; j >= 0; j--)
                    {
                        if (!IsVisibleSeries(j)) continue;
                        double height = Value(i, j) / top * area.Height;
                        bottom -= height;
                        if (height > 0)
                            dc.DrawRectangle(SeriesBrush(j), null, new Rect(area.Left + (i + .09) * width, bottom, .82 * width, height));
                    }
                }
            }
            else DrawLine(dc, totals, 0, top, line);
        }

        private double X(int index) => area.Left + (index + (stacked || Count == 1 ? .5 : 1)) * area.Width / Count;

        private void DrawLine(DrawingContext dc, double[] data, double min, double max, Brush color)
        {
            var pen = new Pen(color, sparkline ? 1.55 : 2) { LineJoin = PenLineJoin.Round };
            Brush fill = null;
            if (!SystemParameters.HighContrast)
            {
                fill = color.CloneCurrentValue();
                fill.Opacity = .09;
            }
            double Y(int i) => area.Bottom - (data[i] - min) / (max - min) * area.Height;

            // Each contiguous run gets its own area. Never draw a bridge over missing data.
            for (int first = 0; first < data.Length; first++)
            {
                if (double.IsNaN(data[first])) continue;
                int last = first;
                while (last + 1 < data.Length && !double.IsNaN(data[last + 1])) last++;
                if (last == first)
                {
                    dc.DrawEllipse(color, null, new Point(X(first), Y(first)), 2, 2);
                    continue;
                }
                var geometry = new StreamGeometry();
                using (var path = geometry.Open())
                {
                    path.BeginFigure(new Point(X(first), area.Bottom), true, false);
                    for (int i = first; i <= last; i++)
                        path.LineTo(new Point(X(i), Y(i)), i != first, false);
                    path.LineTo(new Point(X(last), area.Bottom), false, false);
                }
                geometry.Freeze();
                dc.DrawGeometry(fill, pen, geometry);
                first = last;
            }
        }

        private void DrawAxes(DrawingContext dc, double top)
        {
            var ticks = new FormattedText[5];
            var text = Foreground;
            double left = 0;
            for (int i = 0; i < ticks.Length; i++)
            {
                ticks[i] = Text((top * i / 4).ToString("#,0.####") + (unit == "%" ? "%" : ""), text);
                left = Math.Max(left, ticks[i].Width + 7);
            }
            if (ActualWidth < left + 70 || ActualHeight < 90) return;
            area = new Rect(left, 9, ActualWidth - left - 4, ActualHeight - 34);
            dc.DrawRectangle(Brushes.Transparent, null, area);
            var grid = new Pen(Rule, 1);
            if (SystemParameters.HighContrast) grid.DashStyle = DashStyles.Dot;
            for (int i = 0; i < ticks.Length; i++)
            {
                var label = ticks[i];
                double y = area.Bottom - i * area.Height / 4;
                dc.DrawLine(grid, new Point(left, y), new Point(area.Right, y));
                dc.DrawText(label, new Point(left - 6 - label.Width, y - label.Height / 2));
            }

            // HealthWindow timestamps are the ends of intervals, not their starts.
            int marks = Math.Min(Count - 1, Math.Min(5, (int)(area.Width / 96)));
            DateTime end = times[Count - 1];
            for (int i = 0; i <= marks; i++)
            {
                double position = marks == 0 ? 1 : (double)i / marks;
                DateTime when = end.AddTicks(-(long)(Interval.Ticks * Count * (1 - position))).ToLocalTime();
                var label = Text(when.ToString(when.Second == 0 ? "HH:mm" : "HH:mm:ss"), text);
                double x = Math.Max(left, Math.Min(area.Right - label.Width, left + area.Width * position - label.Width / 2));
                dc.DrawText(label, new Point(x, area.Bottom + 6));
            }
        }

        private int IndexAt(Point point)
        {
            if (area.IsEmpty || !area.Contains(point) || Count == 0) return -1;
            double position = (point.X - area.Left) / area.Width;
            int index = stacked ? (int)(position * Count) : (int)Math.Round(position * Count) - 1;
            return Math.Max(0, Math.Min(Count - 1, index));
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!pinned.HasValue) Select(IndexAt(e.GetPosition(this)));
        }

        protected override void OnMouseLeave(MouseEventArgs e)
        {
            base.OnMouseLeave(e);
            if (!pinned.HasValue) Select(-1);
        }

        protected override void OnMouseLeftButtonDown(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonDown(e);
            int index = IndexAt(e.GetPosition(this));
            if (index < 0) return;
            Focus();
            Select(pinned.HasValue && index == hover ? -1 : index, true);
            e.Handled = true;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Key == Key.Escape) Select(-1, true);
            else if (Count > 0 && (e.Key == Key.Left || e.Key == Key.Right))
                Select(hover < 0 ? Count - 1 : Math.Max(0, Math.Min(Count - 1, hover + (e.Key == Key.Left ? -1 : 1))), true);
            else return;
            e.Handled = true;
        }

        private void Select(int index, bool pin = false)
        {
            if (pin) pinned = index < 0 ? (DateTime?)null : times[index];
            if (hover == index) return;
            hover = index;
            InvalidateVisual();
        }

        private void DrawHover(DrawingContext dc, int index)
        {
            double x = X(index);
            if (SystemParameters.HighContrast)
                dc.DrawLine(new Pen(SystemColors.WindowBrush, 3), new Point(x, area.Top), new Point(x, area.Bottom));
            dc.DrawLine(new Pen(Foreground, 1), new Point(x, area.Top), new Point(x, area.Bottom));
            var text = TryFindResource("AxialThemeToolTipForegroundBrush") as Brush ?? SystemColors.InfoTextBrush;
            var background = TryFindResource("AxialThemeToolTipBackgroundBrush") as Brush ?? SystemColors.InfoBrush;
            double total = Total(index);
            bool missing = double.IsNaN(total);
            int rows = stacked && !missing ? labels.Length - hidden.Count : 0;
            double width = Math.Min(ActualWidth, 185);
            double rowHeight = Math.Min(18, (ActualHeight - 34) / (rows + 1));
            double height = 33 + (rows + 1) * rowHeight;
            double left = x + width + 12 <= ActualWidth ? x + 10 : Math.Max(0, x - width - 10);
            var box = new Rect(left, 3, width, height);
            dc.DrawRoundedRectangle(background, new Pen(text, 1), box, 4, 4);
            dc.DrawText(Text(times[index].ToLocalTime().ToString("HH:mm:ss"), text, true), new Point(left + 9, 9));

            double y = 28;
            void Row(string label, string value, Brush color)
            {
                var number = Text(value, text, color == null);
                var name = Text(label, text);
                double start = left + 9;
                if (color != null)
                {
                    dc.DrawRectangle(color, new Pen(text, 1), new Rect(start, y + 3, 11, 11));
                    start += 16;
                }
                double end = box.Right - number.Width - 9;
                name.MaxTextWidth = Math.Max(1, end - start - 5);
                name.MaxLineCount = 1;
                name.Trimming = TextTrimming.CharacterEllipsis;
                dc.DrawText(name, new Point(start, y));
                dc.DrawText(number, new Point(end, y));
                y += rowHeight;
            }

            if (missing) dc.DrawText(Text("No sample", text), new Point(left + 9, y));
            else
            {
                if (stacked)
                    for (int j = 0; j < labels.Length; j++)
                        if (IsVisibleSeries(j)) Row(labels[j], Value(index, j).ToString("N2"), SeriesBrush(j));
                string suffix = unit.Length > 0 && char.IsLetter(unit[0]) ? " " + unit : unit;
                Row(stacked ? "Shown" : labels[0], total.ToString("#,0.##") + suffix, null);
            }
        }
    }
}
