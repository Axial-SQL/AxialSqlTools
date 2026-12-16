# Query Templates regression checks

These standalone checks require the .NET 10 SDK and do not require SSMS or NuGet test packages. They compile the production sources with C# 7.3.

From the repository root:

```sh
dotnet run --project tests/QueryTemplates/QueryTemplateCatalogTests.csproj
dotnet run --project tests/QueryTemplates/CommandRegistration/CommandRegistrationTests.csproj
dotnet run --project tests/QueryTemplates/RefreshScheduling/QueryTemplateRefreshCoordinatorTests.csproj
dotnet run --project tests/QueryTemplates/PackageOrchestration/PackageOrchestrationTests.csproj
```

The catalog checks cover sorting, root and nested files, all file extensions, stable identities, additions/renames/deletions, unavailable folders, links, and cancellation. Each directory is listed once for both files and folders. The parent enumerator closes before descent, including on cancellation. Unreadable descendants remain identifiable in the snapshot so reconciliation can preserve their existing controls and registered handlers. An unreadable root aborts refresh before any menu mutation.

Registration and menu checks use a stub host with persistent native GUID/ID bindings, empty tags, and one-based control positions. Reconciliation preserves native object identities, removes obsolete/duplicate controls, and inserts missing controls around retained neighbors. Existing items retain their relative order. An unchanged refresh must perform zero native control/command additions or deletions, zero property/icon/style writes, and zero named-command lookups once the session registry is populated. A restart resolves the persisted commands and reconnects handlers while retaining valid controls and icons. A content-only edit requires no menu changes because clicks read the current file.

Incremental checks cover root/nested clicks, individual additions/removals, renames/moves, duplicate popups sharing a retained child bar, unreadable branches, failed operations and recovery, and protection of both built-in actions. The host rejects global command enumeration. Older registration and cleanup helper checks remain to guard their native attachment and ownership contracts. Operation counts describe the fake host, not measured SSMS timing.

The performance check exercises the same reconciliation and registry cleanup path as the package, with 512 scripts, two built-in actions and a fixed clock. It excludes the package's final deferred status request. Earlier counts are from main at `0fd84ab`.

| Scenario | Previous UI checkpoints | Current UI checkpoints | Previous batch yields | Current batch yields |
| --- | ---: | ---: | ---: | ---: |
| Empty menu on startup | 1,030 | 516 | 32 | 16 |
| Unchanged refresh | 2,054 | 1,028 | 64 | 32 |
| Restart with persisted controls | 2,054 | 1,028 | 64 | 32 |
| Add one script | 2,056 | 1,030 | 64 | 32 |

On a fresh load, converting the script icon once per plugin replaces 512 conversions. Initializing each new button directly avoids 3,072 reads of its six properties. Existing controls still need their identities, presentation and enabled state checked. Cases exercise a same-count substitution, missing icon, missing callback, conflicting ID, failed callback publication and partial cancellation followed by retry. Tests click the root scripts before the first nested command is registered, both on startup and with persisted controls.

Scheduling checks exercise the production refresh coordinator, UI gate, and batcher: simultaneous and reentrant requests share one run, completed/failed runs can be retried explicitly, duplicate scheduler callbacks cannot repeat work, and modal waits yield and honor cancellation. The gate is checked again after background discovery. Native work is grouped into short batches with a 16 ms target and a maximum of 32 checkpoints, while cancellation and modal state are checked per checkpoint. A single native call can exceed the time target; the next checkpoint then yields. Deterministic tests use a fake clock to check both limits and exclude time spent waiting from the next batch's budget. These tests do not simulate the complete SSMS shell or its COM message pump.

Package orchestration checks compile the actual templates package partial and rendering code. The test host pumps normal work and simulates input-priority dispatcher posts on the same UI queue. It withholds all idle work and never opens a menu. Startup must still create the complete root/nested tree and make it usable. The host also withholds the deferred global command-status invalidation, so the test verifies direct control state. An unchanged package refresh must retain every native control and registration, issue no native writes, and skip global command-status invalidation. Unavailable-root recovery must also retain the existing menu. Tests open a modal window during a batch handoff, cancel during that handoff, and exercise the fallback when WPF is unavailable. This models the scheduling contract without reproducing native WPF queue arbitration or SSMS COM latency.

## SSMS 22 validation

Build and install the VSIX using the manual build workflow or a local Windows build, then verify:

1. Install over the previous build with its existing menu customizations intact. Configure a folder with seven root scripts and four nested folders. Start SSMS repeatedly and verify one copy of every folder/script, icons on root and nested scripts, and no dead entries. The first successful refresh should remove old duplicated entries automatically.
2. Select a root script and a nested script. Verify normal insertion and Shift-click opening a new query.
3. Refresh an unchanged tree repeatedly and check the log reports zero added/removed/repaired items. Add one script and verify only one item is added; remove it and verify only one item is removed. Repeat with folder additions/deletions, renames, and moves. Check ordering, labels, inserted content, and absence of duplicates. Change only a script's contents and verify its button is retained and inserts the new content.
4. Temporarily make the root folder unavailable and refresh. The existing menu should remain, with a failure message. Restore access and refresh without restarting SSMS.
5. Make one nested folder inaccessible. Its existing menu and current-session handlers should remain, while available root/sibling scripts still load, with a warning in the status bar and details in the extension log. Restore access and refresh to reconcile that branch. After a restart, an unreadable branch's controls can be retained, but its handlers cannot be reconstructed until its paths are discovered successfully.
6. Open Templates Folder and confirm it opens Explorer without rebuilding the menu. Refresh success should appear in the SSMS status bar rather than a completion dialog.
7. Start SSMS with the Connect dialog open. Leave it open, type in it, move it, and cancel or connect. Discovery may finish in the background while the dialog is open. Menu mutation and status publication must wait until it closes. Repeat with a large templates folder, an empty folder and an unavailable folder.
8. Open a modal dialog while a large refresh is running. Menu work must pause and resume after it closes. Click Refresh repeatedly while loading and verify one reconciliation, no duplicate controls, and responsive input. Close SSMS during a refresh and verify shutdown completes.
9. Compare first startup and subsequent Refresh with the same large folder, including many sibling subfolders. Put several hundred scripts in the first subfolder and keep the dropdown open for one run. Root buttons should work while the nested scripts are still being registered. Check that folders become usable promptly, root and nested scripts retain their icons and click behavior, and typing/moving windows stays responsive during loading. Compare the log times for discovery, root menu processing, batch waits and completion.
10. Start SSMS without touching Query Templates. Close Connect, wait for the loaded status/log message, and only then open the menu. Every populated root/nested folder should already be usable. Repeat with the SQL Server builds download unavailable; template loading and package initialization must not wait for that download.

The extension log records discovery, reconciliation, retained/added/removed/repaired item counts, completion, and elapsed time. It also records menu-work duration, batch wait count, and total batch wait time to distinguish scheduler delays from native creation cost. If a hang persists, record the last query-template log stage and capture the SSMS process stacks while it is unresponsive. Passing the standalone checks is not proof of live SSMS startup behavior or a measured SSMS speedup.

Logs are under `%LOCALAPPDATA%\AxialSQL\AxialSQLToolsLog\log_YYYY-MM-DD.log`. Package initialization, template startup request, and normal-priority worker start are separate entries. If package initialization itself only starts when a menu is opened, that is host package activation, before the template worker runs. The extension retains supported background auto-loading. Once activated, the worker queues a cancellable input-priority dispatcher operation between batches so painting and input can run. Only the fallback for a missing dispatcher uses a short timer. Modal dialogs still deliberately postpone native menu mutation.

No workflow is triggered automatically by these checks.
