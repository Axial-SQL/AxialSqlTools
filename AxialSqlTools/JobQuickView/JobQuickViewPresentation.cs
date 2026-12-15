using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace AxialSqlTools.JobQuickView
{
    // These projections only use data already requested for the job or the selected execution.
    internal static class JobQuickViewPresentation
    {
        internal static JobQuickViewExecutionRow[] RecentRuns(IEnumerable<JobQuickViewExecutionRow> rows)
            => rows.Where(row => !row.IsActive).Take(24).Reverse().ToArray();

        internal static bool MatchesStep(JobQuickViewStep step, string search)
        {
            if (string.IsNullOrWhiteSpace(search)) return true;
            string query = search.Trim();
            return new[] { step.StepId.ToString(CultureInfo.InvariantCulture), step.Name, step.DatabaseName,
                           step.Subsystem, step.IsSql ? "T-SQL" : null }
                .Any(value => value != null && value.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        // Agent history has no step_uid. Never use a recycled ordinal or a name alone to navigate.
        internal static JobQuickViewStep FindDefinition(IEnumerable<JobQuickViewStep> steps, JobQuickViewHistoryItem entry)
        {
            if (entry == null || entry.StepId <= 0 || string.IsNullOrWhiteSpace(entry.StepName)) return null;
            return steps.FirstOrDefault(step => step.StepId == entry.StepId &&
                string.Equals(step.Name, entry.StepName, StringComparison.Ordinal));
        }

        internal static JobQuickViewHistoryItem SelectAttempt(JobQuickViewHistoryRun run, int? previousInstanceId)
        {
            // Retried steps can appear many times with the same step number.
            var previous = run.Steps.FirstOrDefault(s => s.InstanceId == previousInstanceId);
            if (previous != null) return previous;
            if (run.RunStatus == 0) return run.Steps.LastOrDefault(s => s.RunStatus == 0);
            return run.Steps.LastOrDefault();
        }

        internal static string RunTitle(JobQuickViewHistoryRun run)
        {
            var last = run.Steps.LastOrDefault();
            if (run.RunStatus == 0 && last?.RunStatus == 0)
                return "Failed at step " + last.StepId;
            return "Job " + (run.Outcome ?? "Unknown").ToLowerInvariant();
        }

        // sp_help_job can see a newer completion while sysjobhistory still has the
        // previous run. Display the new outcome, but never link it to the old details.
        internal static bool HasPendingSummary(JobQuickViewSnapshot snapshot)
        {
            if (!snapshot.LastRunStarted.HasValue) return false;
            var retained = snapshot.History.FirstOrDefault()?.StartedAt;
            // Agent history only records whole seconds.
            return !retained.HasValue || snapshot.LastRunStarted.Value.Ticks / TimeSpan.TicksPerSecond >
                retained.Value.Ticks / TimeSpan.TicksPerSecond;
        }

        internal static string RunTimeRange(JobQuickViewHistoryItem run)
        {
            if (!run.StartedAt.HasValue) return "Unknown start time";
            var start = run.StartedAt.Value;
            string time = start.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            if (!run.Duration.HasValue || run.Duration.Value.Ticks < 0 ||
                run.Duration.Value.Ticks > DateTime.MaxValue.Ticks - start.Ticks) return time;
            var end = start.Add(run.Duration.Value);
            return time + " - " + (start.Date == end.Date
                ? end.ToString("HH:mm:ss", CultureInfo.InvariantCulture)
                : end.ToString("d MMM yyyy, HH:mm:ss", CultureInfo.CurrentCulture));
        }

        internal static string MessageDetails(JobQuickViewHistoryItem entry)
        {
            var fields = new List<string>();
            if (entry.SqlMessageId != 0)
                fields.Add((entry.SqlSeverity > 10 ? "Error " : "SQL message ") + entry.SqlMessageId);
            if (entry.SqlSeverity != 0) fields.Add("Severity " + entry.SqlSeverity);
            var state = Regex.Match(entry.Message ?? string.Empty, @"\[SQLSTATE ([0-9A-Z]{5})\]", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            if (state.Success) fields.Add("SQLSTATE " + state.Groups[1].Value);
            return string.Join("    |    ", fields);
        }

        internal static string ServerTime(DateTime? value, DateTime? serverNow, string fallback)
        {
            if (!value.HasValue) return fallback;
            if (value.Value.Date == serverNow?.Date)
                return "Today, " + value.Value.ToString("HH:mm:ss", CultureInfo.CurrentCulture);
            return value.Value.ToString("d MMM yyyy, HH:mm:ss", CultureInfo.CurrentCulture);
        }

        internal static string Duration(TimeSpan? value)
            => value.HasValue ? ((long)value.Value.TotalHours).ToString("00", CultureInfo.InvariantCulture) +
                value.Value.ToString(@"\:mm\:ss", CultureInfo.InvariantCulture) : "--:--:--";

        internal static double DurationShare(TimeSpan? duration, TimeSpan? total)
        {
            if (!duration.HasValue || !total.HasValue || total.Value.Ticks <= 0) return 0;
            return Math.Max(0, Math.Min(1, (double)duration.Value.Ticks / total.Value.Ticks));
        }
    }
}
