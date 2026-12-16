using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;
using Level = AxialSqlTools.DistributedAgHealthLevel;
using Member = AxialSqlTools.DistributedAgMemberHealth;

namespace AxialSqlTools
{
    /// <summary>One connection's view of data movement. Each edge uses its receiving replica's own rows.</summary>
    public sealed class DistributedAgTopology : ContentControl
    {
        internal event Action<Member> MemberSelected;
        internal event Action<Member> PathSelected;

        public DistributedAgTopology()
        {
            HorizontalContentAlignment = HorizontalAlignment.Stretch;
            Focusable = false;
        }

        internal void ShowSnapshot(DistributedAgHealthSnapshot snapshot, Member target)
        {
            if (snapshot == null) { Content = null; return; }

            var strip = new Grid { Height = 70 };
            var group = snapshot.Members.Where(m => m.GroupName == snapshot.GroupName &&
                m.IsDistributedGroup == snapshot.IsDistributed).ToList();
            var local = group.FirstOrDefault(m => m.IsLocal == true);
            if (snapshot.IsDistributed && (local?.RoleCode == 1 || local?.RoleCode == 2))
            {
                // The distributed AG member is an AG name. Only the matching AG's actual
                // local primary can stand in for that member in the physical server diagram.
                var underlying = snapshot.Members.Where(m => !m.IsDistributedGroup && m.GroupName == local.Name).ToList();
                var primary = underlying.FirstOrDefault(m => m.IsLocal == true && m.RoleCode == 1);
                var secondary = primary == null ? null : Preferred(snapshot,
                    underlying.Where(m => m.RoleCode == 2 && m.AvailabilityMode != "CONFIGURATION_ONLY"));
                var peer = group.FirstOrDefault(m => m != local);
                bool inbound = local.RoleCode == 2;
                var receiver = inbound ? local : target ?? peer;
                if (inbound)
                {
                    Node(strip, peer, "Global primary");
                    Edge(strip, snapshot, receiver, false);
                }
                else if (secondary != null)
                {
                    Node(strip, secondary, showGroup: true);
                    Edge(strip, snapshot, secondary, true);
                }
                Node(strip, primary ?? local, showGroup: true);
                if (!inbound)
                {
                    Edge(strip, snapshot, receiver, false);
                    Node(strip, peer, "Forwarder");
                }
                else if (secondary != null)
                {
                    Edge(strip, snapshot, secondary, false);
                    Node(strip, secondary, showGroup: true);
                }
                More(strip, underlying.Count(m => m != primary && m != secondary));
            }
            else if (snapshot.IsDistributed)
            {
                // A regular AG secondary can see its own local state without observing
                // either distributed role. Never draw a distributed arrow to that server.
                var physical = snapshot.Members.FirstOrDefault(m => !m.IsDistributedGroup && m.IsLocal == true);
                if (physical != null)
                    Regular(strip, snapshot, snapshot.Members.Where(m => !m.IsDistributedGroup &&
                        m.GroupName == physical.GroupName).ToList(), physical, null);
                Add(strip, Command("Inspect distributed replicas", Text("Local DAG role not visible", "AxialThemeMutedForegroundBrush", 12),
                    () => MemberSelected?.Invoke(null)), .8);
            }
            else
                Regular(strip, snapshot, group, local, target);

            Content = strip;
        }

        private void Regular(Grid strip, DistributedAgHealthSnapshot snapshot, List<Member> group, Member local, Member target)
        {
            var primary = group.FirstOrDefault(m => m.RoleCode == 1);
            if (primary == null && local?.RoleCode != 2)
            {
                Node(strip, local, "Replica");
                More(strip, group.Count(m => m != local));
                return;
            }

            // Without a primary identity the unobserved members can include the primary
            // itself. List them separately rather than drawing them as known secondaries.
            var peers = group.Where(m => m != primary && (primary != null || m == local) &&
                m.AvailabilityMode != "CONFIGURATION_ONLY").ToList();
            var selected = peers.Contains(local) ? local : peers.Contains(target) ? target : Preferred(snapshot, peers);
            // Place the primary between two peers so that secondary-to-secondary flow
            // is never implied. In larger groups the replica list exposes all paths.
            if (selected != null && (peers.Count == 2 || selected.IsLocal == true))
            {
                Node(strip, selected);
                Edge(strip, snapshot, selected, true);
                Node(strip, primary, "Primary");
                if (peers.Count == 2)
                {
                    var other = peers.First(m => m != selected);
                    Edge(strip, snapshot, other, false);
                    Node(strip, other);
                }
            }
            else
            {
                Node(strip, primary, "Primary");
                if (selected != null)
                {
                    Edge(strip, snapshot, selected, false);
                    Node(strip, selected);
                }
            }
            int shown = (primary != null ? 1 : 0) + (peers.Count == 2 ? 2 : selected != null ? 1 : 0);
            More(strip, group.Count - shown);
        }

        private static Member Preferred(DistributedAgHealthSnapshot snapshot, IEnumerable<Member> members)
        {
            return members.OrderBy(m => Math.Min(AgSignal.Priority(m.StatusLevel),
                Rows(snapshot, m).Select(d => AgSignal.Priority(d.StatusLevel)).DefaultIfEmpty(3).Min()))
                .ThenBy(m => m.Name).FirstOrDefault();
        }

        private static IEnumerable<DistributedAgDatabaseHealth> Rows(DistributedAgHealthSnapshot snapshot, Member receiver)
        {
            return snapshot.Databases.Where(d => d.GroupName == receiver.GroupName &&
                d.IsDistributedGroup == receiver.IsDistributedGroup && d.MemberName == receiver.Name);
        }

        private void More(Grid strip, int count)
        {
            if (count > 0)
                Add(strip, Command("View all replicas", Text("+" + count + " more", "AxialThemeLinkBrush", 12, true),
                    () => MemberSelected?.Invoke(null)), .36, 70);
        }

        private void Node(Grid strip, Member member, string unavailableName = null, bool showGroup = false)
        {
            var local = member?.IsLocal == true;
            var name = member?.Name ?? unavailableName;
            var role = member?.Role ?? "Not visible";
            if (member != null && !member.HasState && member.RoleCode.HasValue) role += " · State unavailable";
            var detail = showGroup && member != null && !member.IsDistributedGroup && member.GroupName != null
                ? member.GroupName + " · " + role : role;
            var icon = new Path
            {
                Data = Geometry.Parse(member?.IsDistributedGroup == true
                    ? "M10,1 H18 V8 H10 Z M14,8 V14 M5,19 V14 H23 V19 M1,19 H9 V26 H1 Z M19,19 H27 V26 H19 Z"
                    : "M1,2 H27 V12 H1 Z M1,17 H27 V27 H1 Z M6,7 H7 M12,7 H21 M6,22 H7 M12,22 H21"),
                StrokeThickness = 2, StrokeLineJoin = PenLineJoin.Round, StrokeStartLineCap = PenLineCap.Round,
                StrokeEndLineCap = PenLineCap.Round, VerticalAlignment = VerticalAlignment.Center,
                Width = 30, Height = 30, Margin = new Thickness(0, 0, 11, 0)
            };
            icon.SetResourceReference(Shape.StrokeProperty, local ? "AxialThemeLinkBrush" : "AxialThemeMutedForegroundBrush");
            var body = new DockPanel { Margin = new Thickness(10, 0, 10, 0), VerticalAlignment = VerticalAlignment.Center };
            body.Children.Add(icon);
            var lines = new StackPanel();
            var title = new DockPanel();
            var badge = Text("THIS NODE", "AxialThemeLinkBrush", 10, true);
            if (local)
            {
                DockPanel.SetDock(badge, Dock.Right);
                badge.Margin = new Thickness(5, 0, 0, 0);
                title.Children.Add(badge);
            }
            var caption = Text(name, "AxialThemeForegroundBrush", 14, true);
            caption.TextAlignment = TextAlignment.Left;
            title.Children.Add(caption);
            lines.Children.Add(title);
            var subtitle = Text(detail, "AxialThemeMutedForegroundBrush", 12);
            subtitle.TextAlignment = TextAlignment.Left;
            subtitle.Margin = new Thickness(0, 3, 0, 0);
            lines.Children.Add(subtitle);
            body.Children.Add(lines);
            body.SizeChanged += (s, e) =>
            {
                bool compact = e.NewSize.Width < (local ? 225 : 165);
                icon.Visibility = compact ? Visibility.Collapsed : Visibility.Visible;
                caption.FontSize = compact ? 12 : 14;
                if (local)
                {
                    DockPanel.SetDock(badge, compact ? Dock.Bottom : Dock.Right);
                    badge.TextAlignment = TextAlignment.Left;
                    badge.Margin = compact ? new Thickness(0, 2, 0, 0) : new Thickness(5, 0, 0, 0);
                }
                subtitle.Text = compact ? role : detail;
            };
            string hint = name + (local ? " · This node" : "") + Environment.NewLine + detail;
            if (member != null) hint += Environment.NewLine + member.DisplayHealth;
            var button = Command(hint, body, () => MemberSelected?.Invoke(member),
                "AxialThemeBackgroundBrush", local ? "AxialThemeLinkBrush" : "AxialThemeBorderBrush");
            Add(strip, button, local ? 1.2 : 1);
        }

        private void Edge(Grid strip, DistributedAgHealthSnapshot snapshot, Member receiver, bool pointsLeft)
        {
            if (receiver == null)
            {
                Add(strip, Text("Not visible", "AxialThemeMutedForegroundBrush", 12), .8);
                return;
            }
            string mode = receiver.AvailabilityMode == "SYNCHRONOUS_COMMIT" ? "Sync commit"
                : receiver.AvailabilityMode == "ASYNCHRONOUS_COMMIT" ? "Async commit"
                : "Mode unknown";
            var rows = Rows(snapshot, receiver).ToList();
            int paused = rows.Count(d => d.IsSuspended == true);
            int failed = rows.Count(d => d.StatusLevel == Level.Critical);
            int partial = rows.Count(d => d.StatusLevel == Level.Warning);
            string color = "AxialThemeMutedForegroundBrush", status = "Not visible", symbol = "\uE897";
            if (receiver.ConnectedStateCode == 0)
            {
                color = "AxialThemeStatusErrorBrush"; status = "Disconnected"; symbol = "\uE711";
            }
            else if (paused > 0 && paused == failed)
            {
                color = "AxialThemeStatusErrorBrush"; status = paused + " suspended"; symbol = "\uE769";
            }
            else if (failed > 0 || receiver.StatusLevel == Level.Critical)
            {
                color = "AxialThemeStatusErrorBrush"; status = failed == 0 ? "Needs attention" : failed + " unhealthy"; symbol = "\uE711";
            }
            else if (partial > 0 || receiver.StatusLevel == Level.Warning)
            {
                color = "AxialThemeStatusWarningBrush"; symbol = "\uE7BA";
                status = partial > 0 && rows.Where(r => r.StatusLevel == Level.Warning).All(r => r.SynchronizationStateCode == 1)
                    ? partial + " catching up" : "Partial health";
            }
            else if (receiver.StatusLevel == Level.Healthy && receiver.RoleCode == 2 && rows.Count > 0)
            {
                var reported = new HashSet<string>(rows.Select(d => d.DatabaseName), StringComparer.Ordinal);
                if (snapshot.LocalDatabases.Any(d => !reported.Contains(d.DatabaseName)) || rows.Any(d => d.StatusLevel == Level.Unknown))
                    status = "Partial visibility";
                else
                {
                    color = "AxialThemeStatusSuccessBrush"; symbol = "\uE73E";
                    status = rows.All(d => d.SynchronizationStateCode == 2) ? "Synchronized" : "Synchronizing";
                }
            }

            var panel = new StackPanel { VerticalAlignment = VerticalAlignment.Center };
            panel.Children.Add(Text(mode, "AxialThemeMutedForegroundBrush", 12));
            var rail = new Grid { Height = 24 };
            var line = new Line { X2 = 1, StrokeThickness = 1.6, Height = 2, VerticalAlignment = VerticalAlignment.Center,
                Stretch = Stretch.Fill };
            line.SetResourceReference(Shape.StrokeProperty, color);
            if (color == "AxialThemeStatusErrorBrush" || color == "AxialThemeMutedForegroundBrush") line.StrokeDashArray = new DoubleCollection { 4, 3 };
            rail.Children.Add(line);
            if (receiver.RoleCode == 2)
            {
                var arrow = new Path
                {
                    Data = Geometry.Parse(pointsLeft ? "M8,0 L0,5 L8,10 Z" : "M0,0 L8,5 L0,10 Z"),
                    HorizontalAlignment = pointsLeft ? HorizontalAlignment.Left : HorizontalAlignment.Right,
                    VerticalAlignment = VerticalAlignment.Center
                };
                arrow.SetResourceReference(Shape.FillProperty, color);
                rail.Children.Add(arrow);
            }
            var glyph = Text(symbol, "AxialThemeBackgroundBrush", 11);
            glyph.FontFamily = new FontFamily("Segoe MDL2 Assets");
            var mark = new Border { CornerRadius = new CornerRadius(10), Width = 18, Height = 18, Child = glyph };
            mark.SetResourceReference(Border.BackgroundProperty, color);
            rail.Children.Add(mark);
            panel.Children.Add(rail);
            panel.Children.Add(Text(status, color, 12, true));
            var hint = receiver.Name + " · " + mode + Environment.NewLine +
                "Connection  " + AgSignal.Format(receiver.ConnectionState) + " · " + status;
            if (rows.Count > 0)
                hint += Environment.NewLine + paused + " suspended · " + (failed - paused) +
                    " other failures · " + partial + " partially healthy";
            Add(strip, Command(hint, panel, () =>
            {
                if (receiver.RoleCode == 2 || rows.Count > 0) PathSelected?.Invoke(receiver);
                else MemberSelected?.Invoke(receiver);
            }), .85, 106);
        }

        private static TextBlock Text(string value, string brush, double size, bool bold = false)
        {
            var text = new TextBlock
            {
                Text = value, FontSize = size, FontWeight = bold ? FontWeights.SemiBold : FontWeights.Normal,
                VerticalAlignment = VerticalAlignment.Center, TextAlignment = TextAlignment.Center,
                TextTrimming = TextTrimming.CharacterEllipsis
            };
            text.SetResourceReference(TextBlock.ForegroundProperty, brush);
            return text;
        }

        private Button Command(string hint, UIElement content, Action click, string fill = null, string outline = null)
        {
            var card = new Border { Child = content, CornerRadius = new CornerRadius(6) };
            if (fill != null) card.SetResourceReference(Border.BackgroundProperty, fill);
            var button = new Button { Content = card, ToolTip = hint, Cursor = Cursors.Hand, Padding = new Thickness(0) };
            button.SetResourceReference(TemplateProperty, "AgTopologyButton");
            AutomationProperties.SetName(button, hint);
            void Highlight()
            {
                bool highlight = button.IsMouseOver || button.IsKeyboardFocused;
                card.BorderThickness = new Thickness(highlight ? 2 : 1);
                card.Padding = new Thickness(highlight ? 0 : 1);
                if (highlight) card.SetResourceReference(Border.BorderBrushProperty, "AxialThemeLinkBrush");
                else if (outline != null) card.SetResourceReference(Border.BorderBrushProperty, outline);
                else card.ClearValue(Border.BorderBrushProperty);
            }
            Highlight();
            button.MouseEnter += (s, e) => Highlight();
            button.MouseLeave += (s, e) => Highlight();
            button.IsKeyboardFocusedChanged += (s, e) => Highlight();
            button.Click += (s, e) => click();
            return button;
        }

        private static void Add(Grid strip, UIElement control, double weight, double minWidth = 0)
        {
            Grid.SetColumn(control, strip.ColumnDefinitions.Count);
            strip.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(weight, GridUnitType.Star), MinWidth = minWidth });
            strip.Children.Add(control);
        }
    }
}
