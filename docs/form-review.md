# Axial SQL Tools form review

Use SSMS 22 with scratch databases and a disposable GitHub repository for write tests. Keep a second query window connected to a different server. This makes it easy to spot actions that follow the active tab instead of the selected target.

The boxes below are for manual review on Windows. The portable tests exercise logic and check the markup. They cannot verify how a host renders, docks or interacts with a window.

## Query Safety

- [ ] With warnings enabled, use a scratch table to trigger the warning. Check the target, operation and line. Press Enter at initial focus, then repeat with Escape. Neither should run the statement.
- [ ] Choose Run once. Repeat the statement and check that the warning returns. Test explicit repeat approval, then change the SQL or database and confirm that approval expires.

## Quick Search and object picker

- [ ] Put different definitions of the same object on two servers. Search one, switch the active editor to the other, then script the result. Check the definition, server and database in the new editor.
- [ ] Check the selected database and all-databases scopes. Compare Contains, Whole word and SQL LIKE for overlapping names. Cancel midway and inspect skipped databases.
- [ ] Right-click a different row. Check Copy and Quick Manage on an Agent step. The job should come from the searched server.
- [ ] In the object picker, filter duplicate names, clear the selection, press Enter with a selection and try double-click.

## Query History

- [ ] Test both database and text-file history. Filter by dates, server, database, duration and failures. Move forward and back over multiple pages, including records with the same timestamp.
- [ ] Cancel a load. Resize the preview, wrap long statements, copy SQL and open a new query. Verify that nothing executes.

## Snippet Manager

- [ ] Find a snippet by prefix, description and body. Duplicate it and check the cursor marker position.
- [ ] Try a duplicate prefix with different capitalization and a failed save to a read-only test folder. The draft should remain available.
- [ ] Keep Settings open. Change the trigger to Ctrl+Space in Snippet Manager, then save an unrelated setting. Reopen both forms and verify the trigger.

## Data Transfer and saved connections

- [ ] Exercise SQL Server to SQL Server and both directions between SQL Server and each of PostgreSQL and MySQL. Check saved connection search, test, selection, editing and unsaved change prompts.
- [ ] Use a read-only source query. Preview and transfer each run the entered SQL. Resize the editor, inspect the first 25 rows and edit target names. Keep the destination and action in view while switching tabs.
- [ ] Exercise Append, Create schema only and Replace separately. Try no rows, duplicate mappings, a changed source schema, a conversion error and cancellation. Check existing target rows after each rejected replacement.
- [ ] Check SQL Server identity behavior. For PostgreSQL, verify legacy lowercase column matches, explicit mappings and rejection of writes to sequence-backed IDs.
- [ ] MySQL requires InnoDB and local_infile for writes. Replacement uses transactional DELETE and can fire delete triggers. A newly created table may remain empty if the copy fails because MySQL commits DDL separately.

## Excel import

- [ ] Use the existing registered command in a development host. It remains off the menu. Switch worksheets, review inferred column types and sample rows, and verify that changing the sheet clears the preview.
- [ ] Confirm the workbook, sheet, row count and named target before replacement. Cancel and verify that the table is unchanged.

## Sync to GitHub

- [ ] Use a test branch with selected and unselected databases, disabled server object groups and unrelated files. Try names containing spaces and underscores, bracketed literals, % patterns and exclusions.
- [ ] Preview additions, changes and deletions. Compare the database and file lists to the intended scope. Cancel or induce an extraction error and verify that no commit can be made from an incomplete preview.
- [ ] Check that deletions need separate approval. Advance the branch between preview and commit to verify rejection. Preview again, approve the intended changes and verify a single new commit with no unrelated deletions.

## Direct Excel and Google Sheets exports

- [ ] Try single and multiple result sets. Include cells of 32,767 and 32,768 characters. Check the Excel limit warning and full-text CSV or ZIP fallback. CSV contains results only.
- [ ] Try leading zeroes, text starting with an equals sign and numeric cells in Google Sheets. Verify literal values, counts, cancellation, Open and Copy link. An interrupted online export can leave a partially populated spreadsheet.
- [ ] Check the source-query preference and its Shift override. Switch editors during export and check that the original SQL was used.

## Settings and formatting

- [ ] Search for a setting. Edit two categories, revert one and save the other. Check the change markers and reopen Settings.
- [ ] Change a disabled connection color rule, move it above an overlapping rule and test a sample server and database before saving. Verify the winning rule against live tab and status bar colors.
- [ ] Select a different templates folder and preview a download with conflicting filenames. Check the destination, default skip behavior, explicit overwrite and cancellation.
- [ ] Compare Code Format with Shift+Format. Preview selected SQL, make a one-time change and verify saved defaults remain intact. Filter, refresh and copy the read-only SSMS formatter diagnostics.

## Statistics Summary

- [ ] Capture statistics from one query, pin it and run two more. Check total and per-table reads, CPU and elapsed deltas, including a zero baseline and tables appearing on one side only.
- [ ] Change databases, check the source warning, unpin and verify comparison against the previous capture. Try IO-only and TIME-only results and the CSV, Markdown and JSON copy options.

## SQL Server Builds

- [ ] Paste a build number, KB or CU. Combine terms with a major version and sort by build and date. Clear filters, open and copy an article and verify Copy all as T-SQL.
- [ ] Load a workbook and try a failed refresh. Check source, diagnostics and the last usable results.

## Compare Table Data

- [ ] Use several pages of differences. Jump to the first and last pages by button and Enter, then try an invalid number. Check that existing row selections survive paging.
- [ ] Open long values of unequal lengths. Scroll horizontally and vertically with linking on and off. Check the generated script and target confirmation.

## About

- [ ] Copy diagnostics, check the extension version, SSMS version and process architecture. Open logs and the project links.

## Across forms

- [ ] Try narrow and wide docking, keyboard navigation and 100%, 150% and 200% scaling. Switch between Light, Dark, Blue, a custom theme and High Contrast while the window is open.
- [ ] Check focus, selected rows, disabled actions, empty states and long error messages. Close and reopen while a cancellable operation is active.

The five previously refreshed windows keep their existing layouts. The sample multi-server dashboard and unused standalone SQL connection dialog remain outside the active interface.
