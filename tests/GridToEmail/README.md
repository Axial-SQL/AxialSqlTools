# Grid to Email checks

From the repository root with the .NET 10 SDK, run the portable checks with

```sh
dotnet run --project tests/GridToEmail/GridToEmailTests.csproj -c Release
```

The tests compile the production parsing, export, HTML, workbook and transport code with C# 7.3. They use local temporary files and inspect SMTP messages and SQL parameters without connecting to any mail or SQL server. SSMS editor and settings access are stubbed to fail if the background export tries to read the active query window or its settings.

## SSMS 22 smoke test

Use a test connection and these sample results.

```sql
SELECT v.id, v.note FROM (VALUES (1, N'A & B'), (2, N'<test>'), (3, NULL)) v(id, note);
SELECT TOP (30) object_id, name FROM sys.all_objects ORDER BY object_id;
SELECT N'Exclude this result' AS note;
```

1. Launch Grid to Email on the second result. Check that only the focused grid is selected, or that selection is required if focus is ambiguous. Check the database in the default subject against the editor. Start a second export and verify that its draft is independent.
2. Select the first two results. Switch between Compose and Preview. Verify literal special characters, formatting, a complete first table and the first 20 rows of the second. Verify that changing the inline limit leaves the workbook intact. Use Open to check both sheets and return to Compose.
3. Toggle SQL inclusion with the keyboard and inspect the source sheet. Switch to CSV, then back to Excel. The SQL checkbox should be off. Check the multi-result CSV ZIP, single CSV, Excel ZIP and inline-only paths. The latter should show no attachment.
4. Try pasted To, Cc and Bcc lists, a bad address, recent recipients and duplicate addresses. Rename the attachment, cancel with Escape and then commit with Enter. Toggle server details before and after editing the subject.
5. Check narrow and full-width document groups, both themes, large results, fast selection changes and closing during export. Confirm cleanup under `%TEMP%\AxialSQL\GridToEmail`.
6. For a live delivery test, use only approved test mailboxes. Verify Ctrl+Enter and double-click protection. Confirm an SMTP acceptance or Database Mail queue ID. Verify the received attachment, row counts and Bcc privacy. A failed attempt should retain the draft. Check delivery before retrying after a timeout.

Database Mail uses the existing local attachment mechanism, which needs permission to insert into `msdb.dbo.sysmail_attachments`. Inline-only mail skips this insert.
