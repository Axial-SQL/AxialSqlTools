# Server Health

Open Server Health on a connected instance in Object Explorer. Each document keeps its original connection. Opening another query or selecting a different server leaves the dashboard on its original target. The header identifies the SQL instance and the footer shows the connection name, which may be an alias or listener.

## Investigate an incident

1. Read the top finding on **Overview**. Select SQL CPU, batch rate, active requests, blocked requests or waits to change the timeline. Select a category in the wait legend to hide it. Click a chart to pin the guide and use the arrow keys to move it.
2. Use **Activity** to inspect the blocking chain or the highest CPU requests. A sleeping session can own an open transaction while running no request. Select it and choose **Show last batch**. Last input alone does not establish which statement acquired a lock.
3. Choose a time under **Snapshot** to review captured readings. Collection continues in the background. Select **Live** to return to current readings.
4. Open **Incident summary** to review and copy a timestamped report. The report omits statement text, login names, file paths and Agent output. It can include instance names, session IDs and volume names.
5. Diagnostic SQL buttons open a new editor targeted at the captured connection, or a local preview when SSMS cannot confirm the editor. Review the connection before running SQL. Diagnostics query the current instance, even while viewing a historical snapshot. The optional sp_WhoIsActive script assumes the procedure is already installed in master.

## Theme and accessibility

Server Health follows the active SSMS theme. Switching themes updates the dashboard, chart labels, sparklines and legend while keeping the selected snapshot and pinned chart time. In Windows High Contrast or when a theme repeats chart colors, the wait chart and its legend distinguish categories with solid, striped, diagonal and dotted fills. Use the legend to isolate a category or the arrow keys on the chart to read exact values.

## What the readings mean

- **Activity** captures up to 500 sessions in blocking chains and 50 other high-CPU sessions when blocking is present or Activity is open. With multiple active requests on a session, the list prioritizes blocked requests. Counts refer to requests. Text is fetched on demand and limited to 16,384 characters. A changed login or request invalidates the lookup.
- **Waits** measures non-idle wait seconds per elapsed second. Concurrent requests can accumulate more than one second of waits per second. Category totals cover the selected period even when a category is hidden. CPU and batch plots use bucket averages. Request plots use bucket peaks. The first rate sample, counter resets and gaps over 15 seconds have no rate value.
- **Storage** shows space on volumes containing online SQL data and log files. Read and write latency use changes in file stalls divided by changes in completed I/O since the last volume sample. Inspect the files for log reuse waits. Instance lists log allocation and usage per database. Volume free space is separate from space inside a file.
- **Always On** uses locally visible state. Select a replica for per-database queues in KB, suspension details and reported secondary lag when available. The view is hidden when the server returns no groups.
- **Jobs & backups** shows the latest completed run and last failure or cancellation per job in the past 24 hours. Backup targets default to 24 hours for full and 15 minutes for log. Changes apply to this window and future windows for the current user. Coverage uses local msdb history for user databases and excludes copy-only and damaged backups. Missing or inconclusive history, including an old local backup on an availability group, is unknown. Log backups do not apply to SIMPLE recovery. Job and backup times use SQL Server local time.
- **Overview** flags user databases outside ONLINE state, blocking, replica problems, volumes below 10% free, pending grants, sustained SQL CPU of at least 85% for two minutes, job failures or cancellations, and confirmed backup target misses. These are triage indicators. Review the affected objects before acting.

## Collection and access

The dashboard reads metadata through the selected connection to master. It installs no objects or services. The login needs access to the relevant server DMVs. A missing source or insufficient access can limit the data visible to the login. Check **Details** on a partial or failed sample. SQL errors are displayed locally and omitted from the copied summary.

The next poll is scheduled about three seconds after the previous poll finishes, or nine seconds for a hidden document. CPU and availability refresh about every 15 seconds, storage every 30 seconds, database and job lists every minute, and backups every five minutes. SQL CPU uses the latest scheduler monitor reading and can repeat between polls. The footer duration measures data collection time. After a connection failure the dashboard marks the last sample stale and retries automatically.

History is in memory for up to one hour while the document is open. Busy instances can retain fewer detailed snapshots to limit memory. The chart series have a separate one-hour window. A server change, SQL restart or clock reversal resets history. Close the document to stop collection.
