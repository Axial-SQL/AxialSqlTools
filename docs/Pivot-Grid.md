# Pivot Grid

Run a query with **Results to Grid**. When it finishes, click the grid you want and choose **Tools > Export Grid to Pivot Table** or use the grid's context menu. If no grid has focus, the command uses the first populated grid.

The new SSMS tab captures the entire grid once. Applying a layout never reruns SQL. To analyze updated results, open Pivot Grid again.

## Build a comparison

1. Search **Pivot fields** by name or type. Drag a field to **Rows**, **Columns**, **Values** or **Filters**, or select it and press Alt+R, Alt+C, Alt+V or Alt+F.
2. For example, put Region and Store in **Rows**, Month in **Columns** and Sales in **Values**. Add Sales again to compare Sum and Average. Use Alt+Up or Alt+Down to move a grouping field. **Swap axes** exchanges rows and columns.
3. Choose **Apply** or press Ctrl+Enter. Pending changes, cancellations and errors leave the last successful result in place. **Revert** discards edits. **Reset** prepares an ungrouped row count and clears filters.

**Count rows** includes every matching row. **Count** skips nulls and **Distinct** counts unique non-null values. Numeric fields also support Sum, Average, Minimum and Maximum. Subtotals and grand totals use the underlying records, so a store with more sales contributes more observations to the regional average.

## Filter source rows

All filters must match before aggregation. Click a filter to edit it. To restrict the draft to a cell's row and column groups, right-click the value and choose **Keep only this group**, then **Apply**.

- **Selected values** matches exact values including case. Counts reflect the snapshot before filtering. Search spans all pages and keeps hidden selections. **Select all shown** and **Clear shown** affect only the current page.
- Text comparisons ignore case. Use a period for numeric decimals. Use **Is NULL** or **Is not NULL** to test for missing values.

Check the capture mode in the tab. **Typed snapshot** distinguishes SQL nulls from the text `NULL`. In **Display text** mode, **Treat displayed NULL as null** controls how ambiguous text is interpreted. Numeric nulls always count as missing. SSMS text and binary display limits still apply in both modes.

## Read and export the result

- With two or more row fields, enable **Group rows with expandable subtotals** to explore each level. Click a column header to cycle through ascending, descending and original order. Sorting keeps children with their parent and the grand total pinned.
- Choose raw values or percentages of the row, column or grand total. **Running total**, **Change vs previous** and **% change vs previous** follow successive column groups and require at least two groups. Running totals support only sums and non-distinct counts. Missing comparisons and zero denominators appear blank.
- Choose **Data bars**, **Heatmap** or **Plain** and adjust the displayed decimal places. Hover over a measure for its full value. The grid and dialogs follow the SSMS theme. Windows High Contrast hides bars and heatmaps until you turn it off. Your choice and the pivot data stay intact.
- Double-click a measure or total, or select it and press Enter, to see the filtered source rows for that cell. Calculated views still show the original group. Ctrl+F searches across pages. Ctrl+C copies selected cells on the current page.
- **Export** writes a static Excel workbook or CSV with the applied calculation, visible rows in sort order, full grouping paths and grand total. Collapsed children are omitted. Use CSV for cell text longer than Excel's 32,767-character limit.

## Layouts and privacy

The first layout is an ungrouped row count. Pivot Grid remembers the last applied setup **without filters** for matching column names, order, types and capture mode.

Enter a **Layout** name and choose **Save** to store the current setup, including pending edits. **Load** restores a named setup for review before **Apply**. **Delete** removes it.

Layouts do not store the captured rows. A named layout with filters prompts before saving because the criteria can include sensitive source values in your per-user settings file. Keep exported files and copied cells in an appropriate location for the data.

## Limits

Snapshots accept up to 1,000,000 rows, 5,000,000 cells and 64,000,000 characters. Reduce the source query if capture exceeds these limits. Pivot Grid does not sample.

Use up to six grouping fields across both axes. Output is limited to 200 columns, 500,000 cells and 100,000 aggregation groups across measures. Filter rows or reduce the number of groups or measures if necessary. Cast or round values in SQL if a numeric calculation or comparison exceeds decimal precision.

See [regression checks and Windows verification](../tests/PivotGrid/README.md).
