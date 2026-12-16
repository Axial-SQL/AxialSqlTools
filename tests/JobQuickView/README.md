# Quick Manage checks

Run the dependency-free regression suite with the .NET 10 SDK.

```sh
dotnet run --project tests/JobQuickView/JobQuickViewExecutionHistoryTests.csproj
```

The suite compiles the production history and presentation models using C# 7.3.
It covers live rows, selection stability, completion lag, Agent sessions, server
aliases, stale samples, the recent-run strip, failure and retry selection, step
matching, duration bars, timestamps and SQL error metadata.

## Windows and SSMS smoke checks

Use a disposable SQL Agent job with several steps and a test failure. The
automated tests do not operate SQL Server or render WPF.

1. Open Quick Manage from Object Explorer. Check the server, owner, enablement,
   starting flag and next scheduled time. Verify that no step history is fetched
   before selecting an execution.
2. Select a failed run using the recent-run strip. Check the failed attempt,
   duration bar, message and copy action. Switch between Step output and Job
   outcome. Select an earlier retry and press F5 to verify it stays selected.
3. Use Open step, edit two commands, search by database and clear the filter.
   Refresh, then use Back to run. Check that both drafts survive and that Save
   step writes only the selected command. Verify that a renamed step cannot be
   opened by its former number after refresh.
4. Start a saved step using the split button and confirm the warning for drafts.
   Verify that the configured starting step stays unchanged. Filter history to
   failed runs and check that the active row stays pinned. Select it and let
   the job finish. Verify that the final entry replaces the live selection.
5. Check Stop and Disable confirmations, a job with no retained history, and a
   lost connection. The elapsed timer must freeze when status is unknown.
6. Leave an unsaved draft open. Switch between Light, Dark, Blue and a custom
   SSMS theme, then turn Windows High Contrast on and off. Check the current
   draft, caret and undo history after each switch. Verify T-SQL, PowerShell
   and CmdExec syntax, line numbers, selected text and Ctrl+F match outlines.
7. In both wide and split document groups, check the step filter, both action
   menus, the active run, completed runs and selected attempt. Hover selected
   and unselected rows. The outcome icons and duration bars must remain visible.
   In High Contrast confirm the recent-run strip distinguishes success (tall),
   failure (short) and other outcomes (medium) and exposes the outcome via
   keyboard focus and the screen reader. Reopen the document after a switch.
