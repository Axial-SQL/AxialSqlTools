using System;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Level = AxialSqlTools.DistributedAgHealthLevel;
using Replica = AxialSqlTools.DistributedAgMemberHealth;

namespace AxialSqlTools
{
    public partial class DistributedAgDashboardControl
    {
        private readonly StringBuilder detailText = new StringBuilder();

        private void ApplyTheme()
        {
            ToolWindowThemeResources.ApplySharedTheme(this);
            // The queue is drawn directly into a DrawingContext, outside WPF brush bindings.
            Chart.InvalidateVisual();
        }

        private void RenderDetails()
        {
            var row = Rows.SelectedItem as AgDashboardRow;
            Inspector.Visibility = VisibleIf(detailsOpen && row != null);
            OpenDetails.Visibility = VisibleIf(!detailsOpen && row != null);
            if (!detailsOpen || row == null || snapshot == null) return;
            detailText.Clear();
            Sections.Children.Clear();
            Extra.Children.Clear();
            DetailIcon.ContentTemplate = (DataTemplate)FindResource(Members ? "ServerIcon" : "DatabaseIcon");
            DetailName.Text = row.Name;
            DetailName.ToolTip = row.Name;
            Trend.Visibility = Advanced.Visibility = InspectMember.Visibility = Visibility.Collapsed;
            if (Members) RenderMember(row.Member);
            else RenderDatabase(row);
        }

        private void RenderMember(Replica member)
        {
            string reason = !member.HasState ? "This instance has no current replica state for this member." :
                member.ConnectedStateCode == 0 && member.RoleCode != 1 ? "SQL Server reports this replica as disconnected." :
                member.OperationalStateCode.HasValue && member.OperationalStateCode != 2 ?
                    "Operational state is " + AgSignal.Format(member.OperationalState) + "." :
                member.RoleCode == 0 ? "The replica is resolving its role." :
                member.StatusLevel == Level.Unknown ? "The current replica report is incomplete." :
                "Synchronization health is " + AgSignal.Format(member.SynchronizationHealth) + ".";
            Alert(member.StatusLevel, member.DisplayHealth, reason);
            Section("Replica details", member.GroupName);
            Field("Role", member.Role);
            Field("Scope", member.LocationLabel);
            Field("Commit mode", AgSignal.Mode(member.AvailabilityMode));
            Field("Operational state", AgSignal.Format(member.OperationalState));
            Field("Connection", AgSignal.Format(member.ConnectionState));
            Field("Synchronization", member.SynchronizationHealth);
            Field("Endpoint", member.EndpointUrl);
            Section("Connection history", "");
            Field("Last error", member.LastError);
            InspectMember.Visibility = VisibleIf(snapshot.Databases.Any(d =>
                d.MemberName == member.Name && d.GroupName == member.GroupName));
        }

        private void RenderDatabase(AgDashboardRow row)
        {
            var copy = row.Copy;
            var metrics = row.Metrics;
            bool paired = Local && view.HasPath;
            bool localProblem = paired && row.First.IsIssue && row.First.Rank <= row.State.Rank;
            var signal = localProblem ? row.First : row.State;
            var source = localProblem ? copy : metrics;
            string path = paired ? (snapshot.IsDistributed ? view.StatusHeader : "Secondary replica") :
                Local ? "Secondary metrics" : copy.ScopeLabel;
            string title = signal.Text;
            string reason = "";
            if (paired && row.Member?.ConnectedStateCode == 0 && !row.HasIssue)
            {
                title = "Replica disconnected";
                signal = new AgSignal(title, Level.Critical);
                reason = "The last database report may be out of date. Select the replica for connection details.";
            }
            else if (signal.Level == Level.Unknown)
            {
                title = paired && !localProblem ? "Link state not visible" : "State not visible";
                reason = "No complete report for this " + (paired ? "path" : "copy") + " is available on " + snapshot.ServerName + ".";
            }
            else if (source?.IsSuspended == true)
            {
                title = (localProblem ? "Local" : paired ? path.Replace(" link", "") : "Database") + " data movement suspended";
                reason = string.IsNullOrWhiteSpace(source.SuspendReason) ? "SQL Server did not return a suspension reason." : source.SuspendReason;
            }
            else if (signal.IsIssue)
                reason = (source?.MemberName ?? snapshot.ServerName) + "   ·   " + AgSignal.Format(source?.SynchronizationState);
            else if (paired && row.First.Level == Level.Unknown)
            {
                signal = row.First;
                title = "Local state not visible";
                reason = "The link status is reported separately below.";
            }
            else if (Local && !paired && row.First.Level == Level.Unknown)
            {
                signal = row.First;
                title = "Database state not visible";
            }
            else if (signal.Level == Level.Healthy)
                reason = "The reported synchronization state meets the configured target.";
            Alert(signal.Level, title, reason);

            Section(Local ? "Local copy" : "Replica copy", copy.GroupName);
            if (!Local)
            {
                Field("Replica", copy.MemberName);
                Field("Role", copy.Role);
                Field("Location", copy.LocationLabel);
            }
            Field("Database state", AgSignal.State(copy).Text, status: AgSignal.State(copy));
            Field("Synchronization", AgSignal.Format(copy.SynchronizationState), status: AgSignal.Sync(copy));
            if (copy.IsSuspended == true) Field("Suspension", copy.SuspendReason);
            if (paired || !Local || copy.RoleCode != 1)
            {
                string route = paired ? view.Target?.Name : copy.MemberName;
                if (paired && snapshot.IsDistributed && view.Target != null)
                {
                    var origin = snapshot.Members.FirstOrDefault(m => m.IsDistributedGroup && m.RoleCode == 1);
                    if (origin != null) route = origin.Name + " → " + route;
                }
                Section(path, route);
                if (paired)
                {
                    Field("Status", row.State.Text, status: row.State);
                    if (localProblem && metrics?.IsSuspended == true) Field("Suspension", metrics.SuspendReason);
                }
                Field("Reported lag", metrics?.IsSuspended == true ? "N/A (suspended)" : row.LagText);
                Field(row.QueueType + " queue", row.QueueText);
                Field("Last hardened", Stamp(metrics?.LastHardenedTime));
                Field("Last redone", Stamp(metrics?.LastRedoneTime));
                if (metrics != null)
                {
                    var points = history.Get(metrics, row.Redo);
                    if (points.Any(p => p.ValueKb.HasValue))
                    {
                        Trend.Visibility = Visibility.Visible;
                        TrendTitle.Text = row.QueueType + " queue";
                        Chart.SetSeries(points, sampleUtc);
                    }
                }
            }
            if (metrics != null)
            {
                detailText.AppendLine().AppendLine("Additional metrics");
                Advanced.Visibility = Visibility.Visible;
                Field("Source group", metrics.GroupName, true);
                Field("Member", metrics.MemberName, true);
                Field("Role", metrics.Role, true);
                Field("Synchronization", AgSignal.Format(metrics.SynchronizationState), true);
                Field("Health", metrics.SynchronizationHealth, true);
                Field("Send queue", Exact(metrics.SendQueueKb), true);
                Field("Send rate", Exact(metrics.SendRateKb, "/s"), true);
                Field("Redo queue", Exact(metrics.RedoQueueKb), true);
                Field("Redo rate", Exact(metrics.RedoRateKb, "/s"), true);
                Field("Last commit", Stamp(metrics.LastCommitTime), true);
            }
        }

        private static string Exact(long? kb, string suffix = "") =>
            kb.HasValue ? kb.Value.ToString("N0") + " KB" + suffix : "N/A";

        private static string Stamp(DateTime? value) => value?.ToString("yyyy-MM-dd HH:mm:ss") ?? "N/A";

        private static string StatusBrushKey(Level level)
        {
            switch (level)
            {
                case Level.Critical: return "AxialThemeStatusErrorBrush";
                case Level.Warning: return "AxialThemeStatusWarningBrush";
                case Level.Healthy: return "AxialThemeStatusSuccessBrush";
                default: return "AxialThemeMutedForegroundBrush";
            }
        }

        private void Alert(Level level, string title, string reason)
        {
            string color = StatusBrushKey(level);
            DetailAlert.SetResourceReference(Border.BorderBrushProperty, color);
            DetailTitle.SetResourceReference(TextBlock.ForegroundProperty, color);
            DetailTitle.Text = title;
            DetailReason.Text = reason;
            DetailReason.Visibility = VisibleIf(!string.IsNullOrEmpty(reason));
            detailText.AppendLine(title);
            if (!string.IsNullOrEmpty(reason)) detailText.AppendLine(reason);
        }

        private void Section(string caption, string label)
        {
            var panel = new DockPanel { Margin = new Thickness(0, 10, 0, 4) };
            panel.Children.Add(new TextBlock { Text = caption, FontWeight = FontWeights.SemiBold });
            panel.Children.Add(new TextBlock
            {
                Text = label, ToolTip = label, TextAlignment = TextAlignment.Right, Margin = new Thickness(8, 0, 0, 0),
                Style = (Style)FindResource("Muted")
            });
            Sections.Children.Add(panel);
            detailText.AppendLine().AppendLine(caption + "   " + label);
        }

        private void Field(string caption, string value, bool extra = false, AgSignal status = null)
        {
            value = string.IsNullOrEmpty(value) ? "N/A" : value;
            var panel = new Grid { MinHeight = 21 };
            panel.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(0.42, GridUnitType.Star) });
            panel.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(0.58, GridUnitType.Star) });
            panel.Children.Add(new TextBlock { Text = caption, Style = (Style)FindResource("Muted"), ToolTip = caption });
            var text = new TextBlock
            {
                Text = value, TextWrapping = TextWrapping.Wrap, TextAlignment = TextAlignment.Right,
                VerticalAlignment = VerticalAlignment.Center, FontSize = 12, Margin = new Thickness(4, 1, 0, 1)
            };
            if (status != null)
                text.SetResourceReference(TextBlock.ForegroundProperty,
                    status.Tone == "Accent" ? "AxialThemeLinkBrush" : StatusBrushKey(status.Level));
            Grid.SetColumn(text, 1);
            panel.Children.Add(text);
            (extra ? Extra : Sections).Children.Add(panel);
            detailText.AppendLine(caption + "   " + value);
        }

        private void CopyClick(object sender, RoutedEventArgs e)
        {
            if (snapshot == null || Rows.SelectedItem == null) return;
            try
            {
                Clipboard.SetText((stale ? "STALE   " : "") + snapshot.GroupName + "   |   " + snapshot.ServerName +
                    "   |   " + snapshot.CollectedAt.ToString("G") + " (local time)" + Environment.NewLine +
                    DetailName.Text + Environment.NewLine + detailText);
                Feedback.Text = "Details copied";
            }
            catch (System.Runtime.InteropServices.ExternalException)
            {
                Feedback.Text = "Clipboard busy. Try again.";
            }
        }
    }
}
