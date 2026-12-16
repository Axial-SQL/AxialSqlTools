# Pivot Grid regression checks

From the repository root, run this command with the .NET 8 SDK.

```powershell
dotnet run --project tests/PivotGrid/PivotGrid.Regression.csproj --configuration Release
```

The console harness exits with a nonzero code on failure. It links production C# files and uses NReco.PivotData, Newtonsoft.Json and the Open XML SDK. An in-memory settings stub isolates saved layouts from user settings. No SQL connection or SSMS installation is required.

Coverage includes typed value conversion, filters, precision, grouping, subtotals, calculated views, sorting, drill-down searches, layout storage, export, cancellation and size limits. Use the checks below for the SSMS grid integration and WPF interactions.

## Manual verification on Windows

Build [AxialSqlTools.sln](../../AxialSqlTools/AxialSqlTools.sln) in Visual Studio 2026 and load the extension in SSMS 22. Run this sample with **Results to Grid**.

```sql
SELECT Region, Store, MonthNo, Sales, Customer
FROM (VALUES
    ('East', 'A',  2, 10, 'Alice'),
    ('East', 'A',  2, 20, 'Alice'),
    ('East', 'B', 10, 60, 'Bob'),
    ('West', 'C',  2,  0, NULL),
    ('West', 'C', 10, 50, 'NULL')
) AS sales(Region, Store, MonthNo, Sales, Customer)
```

1. Open **Tools > Export Grid to Pivot Table**. Reset and apply. Expect **Count rows** to show 5. In a typed snapshot, filtering Customer by **Is NULL** should match only West in month 2. Selecting the literal `NULL` should match only West in month 10. Clear filters.
2. Use drag and drop and keyboard shortcuts to group by Region then Store, with MonthNo in Columns. Compare Sales sum and average with distinct Customer count. Expand East and check its totals of 90, 30 and 2. Sort both ways, restore order and drill into the East subtotal. Check that all three rows appear.
3. Keep only Sales sum. Check month 2 precedes 10. For West, expect a running total of 50 in month 10 and a blank percentage change from zero. Collapse East, export both formats and check the visible groups, active calculation and pinned grand total.
4. Apply a filter and reopen the same source. Confirm the layout returns without criteria. Save a filtered named layout, decline the warning first, then accept on a second attempt. Load, apply and delete the layout. Check that a renamed column isolates layouts.
5. With a larger grid, test filter selections across pages, search in underlying rows and copy selected cells. Cancel a recalculation and check the previous result remains usable. Check **Revert**, **Swap axes**, narrow tabs, keyboard focus, scrolling, light and dark themes, and closing a tab during capture.
6. With results open, switch between Light, Dark, Blue and a custom theme with distinct grid headers and selection colors. Check column bands, subtotals, the pinned total, selected fields, both context menus and the source row column in **Underlying rows**. Check the search hints, selected values and counts in **Add filter**.
7. Enable **Heatmap** and select a cell. Toggle Windows High Contrast on and off with the tab open. Emphasis should disappear immediately, including when scrolling to new rows. Check that the emphasis control is disabled, text and focus remain visible, and selection and scroll position are preserved. Turn High Contrast off and confirm the original heatmap returns without pressing **Apply**. Repeat with **Data bars** and with High Contrast already on when opening the tab.
