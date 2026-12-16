# AG Health Dashboard

Use the dashboard in SSMS 22 to check the databases on the connected SQL Server instance and trace data movement through a regular or distributed availability group (AG).

## Open a dashboard

Right-click a group in **Object Explorer > Always On High Availability > Availability Groups** and choose **AG Health Dashboard**. You can also select a connected server or one of its nodes, open **Axial SQL Tools > Tools > AG Health Dashboard** and choose a group in the upper left.

Each document uses the Object Explorer connection captured when you opened it, independently of the active query editor. Selecting a different group changes the document caption and clears the previous observations. To see the view from another instance, open a dashboard from that instance.

## Investigate a problem

1. Find **THIS NODE** in the topology. The heading identifies the connected instance and its role. On a distributed AG forwarder, it can also identify the instance as the primary of its underlying AG.
2. Select a node to see its replica details. Select a connection to inspect its databases or, for a disconnected member, its connection details. **More** opens the full replica list.
3. Start with **Local databases**. Rows with issues appear first, followed by unavailable reports. Select a status count to filter. Select it again to clear that filter. Use **Ctrl+F** to search and click a column heading to sort.
4. Select a database to inspect its state, suspension reason, lag, last hardened and redone times, and queue history. **Additional metrics** includes the source, both queues in KB, rates in KB/s and last commit time when reported. The copy button copies the selected details, source and observation time.
5. Press **Esc** to clear a search, remove filters or close details. Select another row, double-click the same row or choose **Details** to reopen the pane.

| View | What it reports |
| --- | --- |
| **Local databases** | One row per local database. The local copy and the selected data movement path are evaluated separately. |
| **Database replicas** | All visible database reports, including the group and replica for each row. A database can appear separately for its underlying AG and the distributed link. |
| **Replicas** | Configured AG members, roles, mode, reported connection and operational state, endpoint and last connection error. **View database replicas** filters to one member. |

Issue counts on the last two tabs include rows outside the selected path. Database and link counts on the first tab can overlap. For example, a forwarder can show all eight local copies healthy and one inbound link suspended. Select the affected row to see the suspension reason and the local state together.

## Which metrics am I seeing?

| Connected role | Source in Local databases |
| --- | --- |
| Regular primary | The selected secondary's reported status, lag and send queue. When several secondaries exist, the most severe reported path is selected initially. Use the selector below the grid to switch. |
| Regular secondary | This instance's own reported lag and redo queue. The primary's name can be visible even when its current health is unavailable. |
| Global primary | Outbound distributed reports for the forwarder and the send queue. |
| Forwarder | The physical copy comes from the participating local AG. The inbound distributed row supplies the link state, lag and redo queue. |
| Participating AG secondary without a visible distributed role | Local secondary metrics, explicitly labeled as local. |

The group name in the distributed configuration identifies each participating AG. The dashboard keeps the underlying and distributed reports separate. A missing physical report remains unknown even if the distributed row is healthy. A configured regular database without a local DMV row remains visible. Configuration-only replicas do not supply a database copy.

**Not visible** means the current connection cannot establish that state. **N/A** means a metric is unavailable or inapplicable. Lag uses only a reported `secondary_lag_seconds` from a non-suspended secondary. SQL Server can report zero during a suspension. Last redo time represents activity and is never used to estimate lag. A healthy asynchronous replica can be synchronizing. The queue bars show relative size within the view and do not imply a failure threshold.

## Refresh and history

**Refresh** or **F5** reloads the group list and selected snapshot. Automatic refresh defaults to 30 seconds and supports 15, 30, 60 seconds or **Off**. Hiding or closing a pane cancels outstanding reads. A failed refresh marks the last successful snapshot stale and offers **Retry**.

The chart uses up to 15 minutes of observations collected in this dashboard session. A new dashboard starts without historical samples. Missing reports, failed reads and long pauses leave gaps. The history has a memory limit, so very large groups or rapid manual refreshes can shorten the displayed interval. Refresh and chart times use the workstation clock. DMV timestamps are shown as returned by SQL Server.

The dashboard follows the current SSMS theme, including Light, Dark, Blue and custom themes. Theme and Windows High Contrast changes also update open dashboards, including the topology and queue chart. Status icons and text identify health when colors are unavailable.

## Access and scope

- SSMS 22 with Axial SQL Tools and SQL Server 2016 or later with Always On enabled.
- Metadata access through `VIEW ANY DEFINITION` and server state access through `VIEW SERVER STATE` for SQL Server 2016-2019 or `VIEW SERVER PERFORMANCE STATE` for SQL Server 2022 and later.
- Read-only access through the selected Object Explorer connection in `master`. The dashboard does not connect to replica endpoints, alter replication, resume movement or initiate failover.

Remote state reflects the latest report available to the connected instance. For the broadest view, check the primary or global primary. A healthy view alone cannot establish failover readiness or zero data loss.

## Validation

Run the self-contained health, path-selection and queue-history regression scenarios with .NET 8.

```shell
dotnet run --project tests/DistributedAgHealth.Tests
```

For integration testing, build the VSIX on Windows and open it in SSMS 22.

- Check the context menu and toolbar when the active query targets another server. Open two independent dashboards and switch groups.
- Check regular primary and secondary views, multiple secondaries, a global primary, a forwarder and a participating AG secondary. Compare the displayed role, queue and lag with the exact DMV row.
- Verify local health during an inbound suspension, a missing physical report, a disconnection and a role reversal. Check the detail reason, copy action and issue counts.
- Verify the automatic and manual refresh controls, filters, sort order, stale indicators, permissions errors, visibility changes and disposal. Confirm the chart never connects samples across groups.
- Switch between Light, Dark, Blue and a custom theme with a row selected and queue history visible. Toggle Windows High Contrast. Check the topology, selected row, filters, status icons, details and chart without refreshing or reopening the dashboard.
- Check keyboard navigation, high DPI, narrow panes and long instance names.

Microsoft references include [distributed availability groups](https://learn.microsoft.com/en-us/sql/database-engine/availability-groups/windows/distributed-availability-groups), [replica state](https://learn.microsoft.com/en-us/sql/relational-databases/system-dynamic-management-objects/sys-dm-hadr-availability-replica-states-transact-sql) and [database replica state](https://learn.microsoft.com/en-us/sql/relational-databases/system-dynamic-management-objects/sys-dm-hadr-database-replica-states-transact-sql).
