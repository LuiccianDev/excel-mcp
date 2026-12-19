# Excel MCP Tools Reference

> [!NOTE]
> This document is automatically generated from the registered FastMCP tool signatures.
> Total Canonical Tools: **33**.

## Tool Inventory

| Canonical Tool Name | Type | Description |
| :--- | :--- | :--- |
| [`excel_add_data_validation`](#excel-add-data-validation) | `Write` | Add a data validation rule to a worksheet range. |
| [`excel_append_rows`](#excel-append-rows) | `Write` | Append batch rows of data below the existing content in a worksheet in an atomic operation. |
| [`excel_apply_formula`](#excel-apply-formula) | `Write` | Apply a validated Excel formula to a specific cell in a worksheet. |
| [`excel_batch_write_data`](#excel-batch-write-data) | `Write` | Write a 2D matrix of values or formulas into a worksheet starting from a specific cell in one atomic operation. |
| [`excel_build_workbook`](#excel-build-workbook) | `Destructive` | Build a complete Excel workbook with typography, zebra striping, currency/date formats, formulas, and charts in a single pass. |
| [`excel_configure_page_setup`](#excel-configure-page-setup) | `Write` | Configure the print layout of a worksheet. |
| [`excel_copy_range`](#excel-copy-range) | `Write` | Copy a range of cells, including their values and formatting, to a new location. |
| [`excel_copy_worksheet`](#excel-copy-worksheet) | `Write` | Create a duplicate of an existing worksheet within the same Excel workbook. |
| [`excel_create_chart`](#excel-create-chart) | `Write` | Create a chart in a worksheet based on a specified data range. |
| [`excel_create_pivot_table`](#excel-create-pivot-table) | `Write` | Create a pivot table in a worksheet to summarize and analyze data from a given range. |
| [`excel_create_table`](#excel-create-table) | `Write` | Convert a range of cells into a native, styled Excel Table. |
| [`excel_create_workbook`](#excel-create-workbook) | `Destructive` | Create an empty Excel workbook (.xlsx) in a secure, validated path. |
| [`excel_create_worksheet`](#excel-create-worksheet) | `Write` | Add a new worksheet to an existing Excel workbook. |
| [`excel_delete_range`](#excel-delete-range) | `Destructive` | Delete a range of cells and optionally shift surrounding cells to fill the gap. |
| [`excel_delete_rows_columns`](#excel-delete-rows-columns) | `Destructive` | Delete rows or columns starting at the specified 1-based index in a worksheet. |
| [`excel_delete_worksheet`](#excel-delete-worksheet) | `Destructive` | Permanently delete a worksheet from a workbook. |
| [`excel_find_cells`](#excel-find-cells) | `Read-Only` | Search for cells containing text or regular expression patterns across sheets. |
| [`excel_format_range`](#excel-format-range) | `Write` | Apply visual and data formatting styles to a specified cell range in an existing Excel worksheet. |
| [`excel_format_sheet`](#excel-format-sheet) | `Write` | Configure worksheet-level display settings and layout properties. |
| [`excel_get_workbook_metadata`](#excel-get-workbook-metadata) | `Read-Only` | Retrieve metadata about an Excel workbook, including sheets and optional used ranges. |
| [`excel_get_workbook_outline`](#excel-get-workbook-outline) | `Read-Only` | Inspect structural outline of an Excel workbook without dumping massive cell grids into LLM context. |
| [`excel_insert_rows_columns`](#excel-insert-rows-columns) | `Write` | Insert empty rows or columns at the specified 1-based index in a worksheet. |
| [`excel_list_documents`](#excel-list-documents) | `Read-Only` | List all .xlsx files in the allowed directories. |
| [`excel_merge_cells`](#excel-merge-cells) | `Write` | Merge a rectangular range of cells into a single, larger cell. |
| [`excel_profile_sheet`](#excel-profile-sheet) | `Read-Only` | Generate lightweight column-level profiling and statistical summaries for a worksheet. |
| [`excel_protect_sheet`](#excel-protect-sheet) | `Write` | Protect or unprotect a worksheet, with optional per-action exceptions. |
| [`excel_read_data`](#excel-read-data) | `Read-Only` | Read a specific range of tabular data from an Excel worksheet and return it in a structured format. |
| [`excel_rename_worksheet`](#excel-rename-worksheet) | `Write` | Change the name of an existing worksheet within a workbook. |
| [`excel_sort_range`](#excel-sort-range) | `Write` | Sort a 2D range of cells in-place by a specific key column. |
| [`excel_unmerge_cells`](#excel-unmerge-cells) | `Write` | Unmerge a previously merged cell range, reverting it to individual cells. |
| [`excel_validate_formula_syntax`](#excel-validate-formula-syntax) | `Read-Only` | Validate the syntax of an Excel formula without writing it to a cell. |
| [`excel_validate_range`](#excel-validate-range) | `Read-Only` | Validate that a given cell range is valid within a specific worksheet. |
| [`excel_write_data`](#excel-write-data) | `Write` | Write data to an existing Excel worksheet beginning at the specified cell. |

## Batch & Single-Pass Tools

### `excel_build_workbook`

- **Access Mode:** `Destructive`
- **Signature:** `excel_build_workbook(filename: 'str', sheets: 'list[SheetSpec]', preset: 'str' = 'corporate', auto_fit: 'bool' = True, font_name: 'str | None' = None, font_size: 'float | None' = None) -> 'dict[str, Any]'`

```text
Build a complete Excel workbook with typography, zebra striping, currency/date formats, formulas, and charts in a single pass.

Args:
    filename: Path to the .xlsx file to create or overwrite.
    sheets: List of SheetSpec definitions specifying each worksheet's name, headers, rows, totals, charts, and data validations.
    preset: Visual styling preset ('corporate', 'financial', 'modern', 'compact').
    auto_fit: If True, calculates optimal column widths automatically.
    font_name: Optional uniform font family override across the entire workbook (e.g. 'Calibri', 'Arial').
    font_size: Optional uniform font size override in points (e.g. 11).

Returns:
    Structured result summary including sheets created and total rows.
```

### `excel_get_workbook_outline`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_get_workbook_outline(filename: 'str') -> 'dict[str, Any]'`

```text
Inspect structural outline of an Excel workbook without dumping massive cell grids into LLM context.

Args:
    filename: Path to the target .xlsx file.

Returns:
    Lightweight outline containing sheet names, dimensions (e.g. A1:H45),
    detected header titles, and formula presence.
```

### `excel_batch_write_data`

- **Access Mode:** `Write`
- **Signature:** `excel_batch_write_data(filename: 'str', data_matrix: 'list[list[Any]]', sheet_name: 'str | None' = None, start_cell: 'str' = 'A1') -> 'dict[str, Any]'`

```text
Write a 2D matrix of values or formulas into a worksheet starting from a specific cell in one atomic operation.

Args:
    filename: Path to the target .xlsx file.
    data_matrix: 2D array of values or formula strings to write.
    sheet_name: Worksheet name (defaults to active sheet if omitted).
    start_cell: Top-left coordinate (e.g., 'A1', 'B5').

Returns:
    Summary of updated cell range and row/column counts.
```

### `excel_append_rows`

- **Access Mode:** `Write`
- **Signature:** `excel_append_rows(filename: 'str', rows: 'list[list[Any]]', sheet_name: 'str | None' = None, start_column: 'int' = 1) -> 'dict[str, Any]'`

```text
Append batch rows of data below the existing content in a worksheet in an atomic operation.

Detects the first unoccupied row automatically, validates formulas securely,
and commits changes atomically.

Args:
    filename: Path to the target .xlsx file.
    rows: 2D array of row values to append (e.g. [["val1", 10], ["val2", 20]]).
    sheet_name: Target sheet name (defaults to active sheet).
    start_column: Starting 1-based column index (defaults to 1 = column A).

Returns:
    Structured result with sheet name and appended row boundaries.
```

## Structure & Worksheet Management

### `excel_create_workbook`

- **Access Mode:** `Destructive`
- **Signature:** `excel_create_workbook(filename: 'str') -> 'dict[str, Any]'`

```text
Create an empty Excel workbook (.xlsx) in a secure, validated path.

Note: For new reports or formatted tables, prefer `excel_build_workbook` to create sheets, data, styles, and charts in one call.

Args:
    filename (str): Name or path of the workbook to create (e.g., "data/reporte_diario").

Returns:
    dict[str, Any]: A dictionary with status ("success" or "error"), message, active_sheet, and filepath.
```

### `excel_create_worksheet`

- **Access Mode:** `Write`
- **Signature:** `excel_create_worksheet(filename: 'str', sheet_name: 'str') -> 'dict[str, Any]'`

```text
Add a new worksheet to an existing Excel workbook.

Args:
    filename (str): Path to the existing Excel workbook (e.g., "reports/monthly_report.xlsx").
    sheet_name (str): Name of the new worksheet to add. Must be unique and valid per Excel rules.

Returns:
    dict[str, Any]: Dictionary indicating success or describing the error.
```

### `excel_copy_worksheet`

- **Access Mode:** `Write`
- **Signature:** `excel_copy_worksheet(filename: str, source_sheet: str, target_sheet: str) -> dict[str, typing.Any]`

```text
Create a duplicate of an existing worksheet within the same Excel workbook.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    source_sheet (str): Name of the existing worksheet to duplicate.
    target_sheet (str): Name for the newly created duplicate worksheet.

Returns:
    dict[str, Any]: Status payload describing the copied worksheet.
```

### `excel_delete_worksheet`

- **Access Mode:** `Destructive`
- **Signature:** `excel_delete_worksheet(filename: str, sheet_name: str) -> dict[str, typing.Any]`

```text
Permanently delete a worksheet from a workbook.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the worksheet to delete.

Returns:
    dict[str, Any]: Status payload confirming the deleted worksheet.
```

### `excel_rename_worksheet`

- **Access Mode:** `Write`
- **Signature:** `excel_rename_worksheet(filename: str, old_name: str, new_name: str) -> dict[str, typing.Any]`

```text
Change the name of an existing worksheet within a workbook.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    old_name (str): Current name of the worksheet to rename.
    new_name (str): New name to assign to the worksheet.

Returns:
    dict[str, Any]: Status payload confirming the worksheet rename.
```

### `excel_list_documents`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_list_documents() -> 'dict[str, Any]'`

```text
List all .xlsx files in the allowed directories.

Returns:
    dict[str, Any]: A dictionary with status ("success" or "error"), count, and files metadata list.
```

### `excel_get_workbook_metadata`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_get_workbook_metadata(filename: str, include_ranges: bool = False) -> dict[str, typing.Any]`

```text
Retrieve metadata about an Excel workbook, including sheets and optional used ranges.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    include_ranges (bool, optional): If True, include used cell range metadata per worksheet. Defaults to False.

Returns:
    dict[str, Any]: Status payload containing workbook metadata and worksheet details.
```

### `excel_insert_rows_columns`

- **Access Mode:** `Write`
- **Signature:** `excel_insert_rows_columns(filename: 'str', dimension: "Literal['row', 'column']" = 'row', index: 'int' = 1, amount: 'int' = 1, sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Insert empty rows or columns at the specified 1-based index in a worksheet.

Args:
    filename: Path to the target .xlsx file.
    dimension: 'row' to insert rows, or 'column' to insert columns.
    index: 1-based index where rows or columns should be inserted.
    amount: Number of empty rows or columns to insert (default 1).
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Summary of the dimension inserted.
```

### `excel_delete_rows_columns`

- **Access Mode:** `Destructive`
- **Signature:** `excel_delete_rows_columns(filename: 'str', dimension: "Literal['row', 'column']" = 'row', index: 'int' = 1, amount: 'int' = 1, sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Delete rows or columns starting at the specified 1-based index in a worksheet.

Args:
    filename: Path to the target .xlsx file.
    dimension: 'row' to delete rows, or 'column' to delete columns.
    index: 1-based starting index of rows or columns to delete.
    amount: Number of rows or columns to delete (default 1).
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Summary of the dimension deleted.
```

## Formatting, Tables & Layout

### `excel_format_range`

- **Access Mode:** `Write`
- **Signature:** `excel_format_range(filename: str, sheet_name: str, start_cell: str, end_cell: str | None = None, bold: bool = False, italic: bool = False, underline: bool = False, font_size: int | None = None, font_color: str | None = None, bg_color: str | None = None, border_style: Literal['dashDot', 'dashDotDot', 'dashed', 'dotted', 'double', 'hair', 'medium', 'mediumDashDot', 'mediumDashDotDot', 'mediumDashed', 'slantDashDot', 'thick', 'thin', 'none', None] = None, border_color: str | None = None, number_format: str | None = None, alignment: str | None = None, wrap_text: bool = False, merge_cells: bool = False, protection: excel_mcp.core.formatting.CellProtectionSpec | None = None, conditional_format: excel_mcp.core.formatting.ConditionalFormatSpec | None = None) -> dict[str, typing.Any]`

```text
Apply visual and data formatting styles to a specified cell range in an existing Excel worksheet.

Note: For new workbooks, prefer `excel_build_workbook` (supports presets, headers, zebra striping, number formats, and charts in one call).

Args:
    filename (str): Path to the Excel workbook.
    sheet_name (str): The name of the worksheet to format.
    start_cell (str): The top-left cell of the target range (e.g., "A1").
    end_cell (str | None): The bottom-right cell of the target range (e.g., "B2").
    bold (bool, optional): Apply bold font style. Defaults to False.
    italic (bool, optional): Apply italic font style. Defaults to False.
    underline (bool, optional): Apply underline. Defaults to False.
    font_size (int | None, optional): Set the font size. Defaults to None.
    font_color (str | None, optional): Font color as a hex code (e.g., "#FF0000"). Defaults to None.
    bg_color (str | None, optional): Cell background color as a hex code. Defaults to None.
    border_style (str | None, optional): Border style (e.g., "thin", "thick"). Defaults to None.
    border_color (str | None, optional): Border color as a hex code. Defaults to None.
    number_format (str | None, optional): Number format code (e.g., "0.00%", "YYYY-MM-DD"). Defaults to None.
    alignment (str | None, optional): Horizontal alignment ("left", "center", "right"). Defaults to None.
    wrap_text (bool, optional): Enable text wrapping within cells. Defaults to False.
    merge_cells (bool, optional): Merge the entire specified range into a single cell. Defaults to False.
    protection (CellProtectionSpec | None, optional): Typed cell protection settings (`locked`, `hidden`). Defaults to None.
    conditional_format (ConditionalFormatSpec | None, optional): Typed conditional formatting rule specification (`type` and `params`). Defaults to None.

Returns:
    dict[str, Any]: A dictionary indicating the status ("success" or "error") and a descriptive message.
```

### `excel_format_sheet`

- **Access Mode:** `Write`
- **Signature:** `excel_format_sheet(filename: 'str', sheet_name: 'str | None' = None, freeze_panes: 'str | None' = None, auto_filter: 'bool | str | None' = None, show_grid_lines: 'bool | None' = None, column_widths: 'dict[str, float] | None' = None) -> 'dict[str, Any]'`

```text
Configure worksheet-level display settings and layout properties.

Enables setting freeze panes (e.g. 'A2' to freeze top row), enabling autofilter
on the data range, toggling gridline visibility, and specifying custom column widths.

Args:
    filename: Path to the target .xlsx file.
    sheet_name: Target sheet name (defaults to active sheet).
    freeze_panes: Cell reference to freeze panes below/right (e.g. 'A2', 'B2', or empty to clear).
    auto_filter: True to enable on used range, range string (e.g. 'A1:E50'), or False to clear.
    show_grid_lines: True to display gridlines, False to hide.
    column_widths: Mapping of column letters to widths (e.g. {'A': 18.0, 'B': 25.0}).

Returns:
    Summary of sheet properties updated.
```

### `excel_create_table`

- **Access Mode:** `Write`
- **Signature:** `excel_create_table(filename: 'str', range_string: 'str', table_name: 'str | None' = None, style_name: 'str' = 'TableStyleMedium9', sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Convert a range of cells into a native, styled Excel Table.

Native Excel tables provide automatic filtering drop-downs, structured references,
and banded row formatting.

Args:
    filename: Path to the target .xlsx file.
    range_string: Cell range coordinate (e.g. 'A1:D15').
    table_name: Optional unique table identifier (alphanumeric). Auto-generated if omitted.
    style_name: Built-in Excel table style name (default 'TableStyleMedium9').
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Summary with table name, range, and applied style.
```

### `excel_sort_range`

- **Access Mode:** `Write`
- **Signature:** `excel_sort_range(filename: 'str', range_string: 'str', key_column: 'int | str', ascending: 'bool' = True, has_header: 'bool' = True, sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Sort a 2D range of cells in-place by a specific key column.

Supports numeric, date, and text ordering with type-safe comparator logic.

Args:
    filename: Path to the target .xlsx file.
    range_string: Range of cells to sort (e.g. 'A1:E50').
    key_column: Column index (1-based), column letter (e.g. 'B'), or header name.
    ascending: True for ascending order, False for descending.
    has_header: True if the first row of range contains column headers that should stay in place.
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Summary with sorted row count and key column used.
```

### `excel_merge_cells`

- **Access Mode:** `Write`
- **Signature:** `excel_merge_cells(filename: str, sheet_name: str, start_cell: str, end_cell: str) -> dict[str, typing.Any]`

```text
Merge a rectangular range of cells into a single, larger cell.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the target worksheet.
    start_cell (str): Top-left cell coordinate of the range to merge (e.g., "A1").
    end_cell (str): Bottom-right cell coordinate of the range to merge (e.g., "C3").

Returns:
    dict[str, Any]: Status payload confirming the merged cell range.
```

### `excel_unmerge_cells`

- **Access Mode:** `Write`
- **Signature:** `excel_unmerge_cells(filename: str, sheet_name: str, start_cell: str, end_cell: str) -> dict[str, typing.Any]`

```text
Unmerge a previously merged cell range, reverting it to individual cells.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the target worksheet.
    start_cell (str): Top-left cell coordinate of the merged range (e.g., "A1").
    end_cell (str): Bottom-right cell coordinate of the merged range (e.g., "C3").

Returns:
    dict[str, Any]: Status payload confirming the unmerged cell range.
```

### `excel_copy_range`

- **Access Mode:** `Write`
- **Signature:** `excel_copy_range(filename: str, sheet_name: str, source_start: str, source_end: str, target_start: str, target_sheet: str | None = None) -> dict[str, typing.Any]`

```text
Copy a range of cells, including their values and formatting, to a new location.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the source worksheet.
    source_start (str): Top-left cell coordinate of the source range (e.g., "A1").
    source_end (str): Bottom-right cell coordinate of the source range (e.g., "B5").
    target_start (str): Top-left destination cell coordinate where the copied range starts (e.g., "D1").
    target_sheet (str | None, optional): Destination worksheet name. Defaults to the source worksheet when omitted.

Returns:
    dict[str, Any]: Status payload describing the source and destination ranges.
```

### `excel_delete_range`

- **Access Mode:** `Destructive`
- **Signature:** `excel_delete_range(filename: str, sheet_name: str, start_cell: str, end_cell: str | None = None, shift_direction: str = 'up') -> dict[str, typing.Any]`

```text
Delete a range of cells and optionally shift surrounding cells to fill the gap.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the target worksheet.
    start_cell (str): Top-left cell coordinate of the range to delete (e.g., "A1").
    end_cell (str | None, optional): Bottom-right cell coordinate of the range to delete. Defaults to deleting only start_cell.
    shift_direction (str, optional): Direction to shift remaining cells ("up" or "left"). Defaults to "up".

Returns:
    dict[str, Any]: Status payload confirming the deleted cell range.
```

### `excel_validate_range`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_validate_range(filename: str, sheet_name: str, start_cell: str, end_cell: str | None = None) -> dict[str, typing.Any]`

```text
Validate that a given cell range is valid within a specific worksheet.

Args:
    filename (str): Path to the Excel workbook (.xlsx).
    sheet_name (str): Name of the worksheet to check against.
    start_cell (str): Top-left cell coordinate of the range (e.g., "A1").
    end_cell (str | None, optional): Optional bottom-right cell coordinate of the range (e.g., "D10"). Defaults to None.

Returns:
    dict[str, Any]: Validation status and normalized range boundaries.
```

## Search & Analytical Profiling

### `excel_find_cells`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_find_cells(filename: 'str', query: 'str', sheet_name: 'str | None' = None, match_case: 'bool' = False, exact_match: 'bool' = False, use_regex: 'bool' = False, max_results: 'int' = 100) -> 'dict[str, Any]'`

```text
Search for cells containing text or regular expression patterns across sheets.

Token-efficient: returns only matching cell coordinates, sheet names, and values
without dumping the surrounding grid into LLM context.

Args:
    filename: Path to the target .xlsx file.
    query: String or regex pattern to search for.
    sheet_name: Specific sheet name to search, or None to search all sheets.
    match_case: If True, search is case-sensitive.
    exact_match: If True, cell value must match query exactly.
    use_regex: If True, interprets query as a regular expression.
    max_results: Maximum number of matches to return (default 100).

Returns:
    Structured list of matching cells with coordinates, values, and formula flags.
```

### `excel_profile_sheet`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_profile_sheet(filename: 'str', sheet_name: 'str | None' = None, sample_rows: 'int | None' = None) -> 'dict[str, Any]'`

```text
Generate lightweight column-level profiling and statistical summaries for a worksheet.

Token-efficient: reports detected column data types (numeric, integer, float,
string, datetime, boolean), null counts, min/max for numerics, and distinct samples
without transmitting full row payloads.

Args:
    filename: Path to the target .xlsx file.
    sheet_name: Specific sheet name to profile (defaults to active sheet).
    sample_rows: Maximum data rows to sample (default all rows).

Returns:
    Structured summary with column data types, min/max, nulls, and sample values.
```

## Formulas & Analytics

### `excel_validate_formula_syntax`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_validate_formula_syntax(filename: 'str', sheet_name: 'str', cell: 'str', formula: 'str') -> 'dict[str, Any]'`

```text
Validate the syntax of an Excel formula without writing it to a cell.

Context for AI/LLM:
    Use this as a crucial pre-flight check before applying a formula, especially if the formula is user-supplied or dynamically generated. This prevents writing invalid formulas to the sheet, which could corrupt calculations.

Args:
    filename (str): Path to the Excel workbook.
    sheet_name (str): The worksheet context for the validation.
    cell (str): The cell reference to use as context for the formula.
    formula (str): The Excel formula string to validate (must start with '=').

Returns:
    dict[str, Any]: A dictionary with validation status ("success" or "error") and a message.
```

### `excel_apply_formula`

- **Access Mode:** `Write`
- **Signature:** `excel_apply_formula(filename: 'str', sheet_name: 'str', cell: 'str', formula: 'str') -> 'dict[str, Any]'`

```text
Apply a validated Excel formula to a specific cell in a worksheet.

Context for AI/LLM:
    Use this tool to perform calculations within Excel by programmatically inserting formulas. It's ideal for automating summaries, financial models, or any task requiring dynamic calculations based on other cell values.

Args:
    filename (str): Path to the Excel workbook.
    sheet_name (str): The name of the worksheet where the formula will be applied.
    cell (str): The cell reference to write the formula to (e.g., "A1").
    formula (str): The Excel formula to apply (e.g., "=SUM(A1:A10)").

Returns:
    dict[str, Any]: A status dictionary indicating success or failure, with a descriptive message.
```

### `excel_create_chart`

- **Access Mode:** `Write`
- **Signature:** `excel_create_chart(filename: 'str', sheet_name: 'str', data_range: 'str', chart_type: 'str', target_cell: 'str', title: 'str' = '', x_axis: 'str' = '', y_axis: 'str' = '', style: 'ChartStyleSpec | None' = None) -> 'dict[str, Any]'`

```text
Create a chart in a worksheet based on a specified data range.

Args:
    filename (str): The path to the Excel workbook.
    sheet_name (str): The name of the worksheet where the chart will be created.
    data_range (str): The cell range containing the data for the chart (e.g., "A1:B10").
    chart_type (str): The type of chart to create (e.g., 'bar', 'line', 'pie', 'scatter').
    target_cell (str): The top-left cell where the chart will be anchored.
    title (str, optional): The title of the chart. Defaults to "".
    x_axis (str, optional): The label for the x-axis. Defaults to "".
    y_axis (str, optional): The label for the y-axis. Defaults to "".
    style (ChartStyleSpec | None, optional): Typed chart styling overrides (`show_legend`, `legend_position`, `show_data_labels`, `grid_lines`). Defaults to None.

Returns:
    dict[str, Any]: A status dictionary indicating success or failure, with a descriptive message.
```

### `excel_create_pivot_table`

- **Access Mode:** `Write`
- **Signature:** `excel_create_pivot_table(filename: 'str', sheet_name: 'str', data_range: 'str', rows: 'list[str]', values: 'list[str]', columns: 'list[str] | None' = None, agg_func: 'str' = 'sum') -> 'dict[str, Any]'`

```text
Create a pivot table in a worksheet to summarize and analyze data from a given range.

Args:
    filename (str): The path to the Excel workbook.
    sheet_name (str): The name of the worksheet where the pivot table will be created.
    data_range (str): The source data range for the pivot table (e.g., "A1:D100").
    rows (list[str]): A list of column headers from the data range to use as rows in the pivot table.
    values (list[str]): A list of column headers to use for aggregation in the pivot table.
    columns (list[str] | None, optional): A list of column headers to use as columns. Defaults to None.
    agg_func (str, optional): The aggregation function to apply to the values ('sum', 'average', 'count', 'min', 'max'). Defaults to "sum".

Returns:
    dict[str, Any]: A status dictionary indicating success or failure, with a descriptive message.
```

## Direct Content I/O

### `excel_read_data`

- **Access Mode:** `Read-Only`
- **Signature:** `excel_read_data(filename: 'str', sheet_name: 'str', start_cell: 'str' = 'A1', end_cell: 'str | None' = None, preview_only: 'bool' = False) -> 'dict[str, Any]'`

```text
Read a specific range of tabular data from an Excel worksheet and return it in a structured format.

Note: Call `excel_get_workbook_outline` first on unfamiliar or large workbooks to inspect dimensions and headers without loading full cell matrices.

Args:
    filename (str): Absolute or relative path to the Excel workbook (.xlsx). The extension is enforced automatically.
    sheet_name (str): Name of the worksheet to read from.
    start_cell (str, optional): Top-left cell reference of the range to read. Defaults to "A1".
    end_cell (str | None, optional): Bottom-right cell reference. If None, reads until the first empty row/column. Defaults to None.
    preview_only (bool, optional): If True, returns only a bounded preview subset for quick inspection. Defaults to False.

Returns:
    dict[str, Any]: A dictionary containing status ("success" or "error"), data (2-D list of cell values), and message.
```

### `excel_write_data`

- **Access Mode:** `Write`
- **Signature:** `excel_write_data(filename: 'str', sheet_name: 'str', data: 'list[list[Any]]', start_cell: 'str' = 'A1') -> 'dict[str, Any]'`

```text
Write data to an existing Excel worksheet beginning at the specified cell.

Note: Prefer `excel_build_workbook` for new workbooks or `excel_batch_write_data` for multi-range updates in a single pass.

Args:
    filename (str): Path to the workbook. The .xlsx extension is enforced.
    sheet_name (str): Target worksheet name. Must already exist.
    data (list[list[Any]]): 2-D list where each sub-list represents a row to write.
    start_cell (str, optional): Top-left cell where writing begins (e.g., "A1"). Defaults to "A1".

Returns:
    dict[str, Any]: A status dictionary with status ("success" or "error"), message, active_sheet, and filepath.
```

## Validation & Print Layout

### `excel_add_data_validation`

- **Access Mode:** `Write`
- **Signature:** `excel_add_data_validation(filename: 'str', cell_range: 'str', formula1: 'str', validation_type: "Literal['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom']" = 'list', operator: "Literal['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual']" = 'between', formula2: 'str | None' = None, allow_blank: 'bool' = True, prompt_title: 'str | None' = None, prompt: 'str | None' = None, error_title: 'str | None' = None, error_message: 'str | None' = None, sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Add a data validation rule to a worksheet range.

Restricts what users (or generated templates) may enter in a range: a
dropdown list, a whole/decimal number bound, a date or time window, a text
length limit, or a custom formula.

Args:
    filename: Path to the target .xlsx file.
    cell_range: Target range in A1 notation (e.g. "A2:A100").
    formula1: List source (e.g. '"Open,Closed"'), lower bound or custom formula.
    validation_type: Rule type: list, whole, decimal, date, time, textLength or custom.
    operator: Comparison operator for non-list rules.
    formula2: Upper bound for between/notBetween rules.
    allow_blank: Whether empty cells bypass the validation.
    prompt_title: Optional input-message title.
    prompt: Optional input message shown when the cell is selected.
    error_title: Optional error-dialog title.
    error_message: Optional error-dialog message.
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Structured result with the sheet, range and applied validation type.
```

### `excel_protect_sheet`

- **Access Mode:** `Write`
- **Signature:** `excel_protect_sheet(filename: 'str', enabled: 'bool' = True, password: 'str | None' = None, sheet_name: 'str | None' = None, allow_select_locked_cells: 'bool' = True, allow_select_unlocked_cells: 'bool' = True, allow_format_cells: 'bool' = False, allow_format_columns: 'bool' = False, allow_format_rows: 'bool' = False, allow_insert_columns: 'bool' = False, allow_insert_rows: 'bool' = False, allow_insert_hyperlinks: 'bool' = False, allow_delete_columns: 'bool' = False, allow_delete_rows: 'bool' = False, allow_sort: 'bool' = False, allow_auto_filter: 'bool' = False, allow_pivot_tables: 'bool' = False, allow_edit_objects: 'bool' = False, allow_edit_scenarios: 'bool' = False) -> 'dict[str, Any]'`

```text
Protect or unprotect a worksheet, with optional per-action exceptions.

Use this when delivering a workbook template: lock the sheet so structure
and formulas survive, then open only the cells or actions the recipient
needs (for example, allow sorting and autofilter but not row deletion).

Args:
    filename: Path to the target .xlsx file.
    enabled: True to protect the sheet, False to remove existing protection.
    password: Optional password required to unprotect the sheet.
    sheet_name: Target sheet name (defaults to active sheet).
    allow_select_locked_cells: Allow selecting locked cells.
    allow_select_unlocked_cells: Allow selecting unlocked cells.
    allow_format_cells: Allow formatting cells.
    allow_format_columns: Allow formatting columns.
    allow_format_rows: Allow formatting rows.
    allow_insert_columns: Allow inserting columns.
    allow_insert_rows: Allow inserting rows.
    allow_insert_hyperlinks: Allow inserting hyperlinks.
    allow_delete_columns: Allow deleting columns.
    allow_delete_rows: Allow deleting rows.
    allow_sort: Allow sorting.
    allow_auto_filter: Allow using autofilters.
    allow_pivot_tables: Allow creating or refreshing pivot tables.
    allow_edit_objects: Allow editing embedded objects.
    allow_edit_scenarios: Allow editing scenarios.

Returns:
    Structured result with the sheet name and resulting protection state.
```

### `excel_configure_page_setup`

- **Access Mode:** `Write`
- **Signature:** `excel_configure_page_setup(filename: 'str', orientation: "Literal['portrait', 'landscape']" = 'portrait', paper_size: "Literal['A4', 'A3', 'Letter', 'Legal']" = 'A4', fit_to_width: 'int | None' = 1, fit_to_height: 'int | None' = None, print_area: 'str | None' = None, print_title_rows: 'str | None' = None, header: 'str | None' = None, footer: 'str | None' = None, center_horizontally: 'bool' = False, sheet_name: 'str | None' = None) -> 'dict[str, Any]'`

```text
Configure the print layout of a worksheet.

Sets the page orientation, paper size, fit-to-page scaling, print area,
repeating title rows, centered header and footer, and horizontal centering
so the workbook prints as a publication-ready document.

Args:
    filename: Path to the target .xlsx file.
    orientation: Page orientation: portrait or landscape.
    paper_size: Paper size: A4, A3, Letter or Legal.
    fit_to_width: Pages to fit horizontally (default 1).
    fit_to_height: Pages to fit vertically (default unlimited).
    print_area: Print area in A1 notation (e.g. "A1:H50").
    print_title_rows: Repeating title rows (e.g. "1:2").
    header: Text for the centered odd-page header.
    footer: Text for the centered odd-page footer.
    center_horizontally: Center printed content horizontally.
    sheet_name: Target sheet name (defaults to active sheet).

Returns:
    Structured result with the applied print layout settings.
```
