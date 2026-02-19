# 02 - Keyword Reference

Every keyword the framework supports, with parameters and examples.

> Quick print: `python run_keywords.py --keywords`

---

## File Operations

### OPEN_FILE
Open an Excel file for reading/writing.

| Param | Required | Description |
|---|---|---|
| `file_path` | Yes | Path to the Excel file |
| `visible` | No | `true` to show Excel window (default: `false`) |
| `use_com` | No | `true` to force COM mode (auto for `.xlsb`/`.xlsm`) |

```yaml
- keyword: OPEN_FILE
  params: ["data.xlsx"]

- keyword: OPEN_FILE
  params: ["report.xlsb", "true", "true"]
  description: "Open XLSB visible with COM"
```

### SAVE_FILE
Save the currently open workbook.

| Param | Required | Description |
|---|---|---|
| `output_path` | No | Save to a different path (Save As) |

```yaml
- keyword: SAVE_FILE

- keyword: SAVE_FILE
  params: ["output/final_report.xlsx"]
```

### CLOSE_FILE
Close the current workbook and release resources.

```yaml
- keyword: CLOSE_FILE
```

### CONVERT_FILE
Convert between file formats.

| Param | Required | Description |
|---|---|---|
| `input_path` | Yes | Source file |
| `output_path` | Yes | Destination file (format inferred from extension) |

```yaml
- keyword: CONVERT_FILE
  params: ["legacy.xls", "modern.xlsx"]

- keyword: CONVERT_FILE
  params: ["binary.xlsb", "readable.xlsx"]

- keyword: CONVERT_FILE
  params: ["data.xlsx", "export.csv"]
```

---

## Sheet Operations

### SELECT_SHEET
Switch to a specific sheet.

```yaml
- keyword: SELECT_SHEET
  params: ["Summary"]

- keyword: SELECT_SHEET
  params: ["0"]
  description: "Select first sheet by index"
```

### CREATE_SHEET
Create a new sheet.

```yaml
- keyword: CREATE_SHEET
  params: ["Analysis"]
```

### DELETE_SHEET
Delete a sheet by name.

```yaml
- keyword: DELETE_SHEET
  params: ["TempData"]
```

### LIST_SHEETS
Print all sheet names to the log.

```yaml
- keyword: LIST_SHEETS
```

---

## Cell Read/Write

### WRITE_CELL
Write a value to a specific cell.

| Param | Required | Description |
|---|---|---|
| `row` | Yes | Row number (1-based) |
| `col` | Yes | Column number (1-based) |
| `value` | Yes | The value to write |

```yaml
- keyword: WRITE_CELL
  params: ["1", "1", "Hello World"]

- keyword: WRITE_CELL
  params: ["5", "3", "${calculated_total}"]
  description: "Write variable value"
```

### READ_CELL
Read a cell value, optionally store in a variable.

| Param | Required | Description |
|---|---|---|
| `row` | Yes | Row number |
| `col` | Yes | Column number |
| `variable_name` | No | Store result in this variable |

```yaml
- keyword: READ_CELL
  params: ["1", "1", "header_text"]
  description: "Read cell A1 into ${header_text}"

- keyword: LOG
  params: ["Header says: ${header_text}"]
```

### READ_RANGE
Read a rectangular range of cells.

```yaml
- keyword: READ_RANGE
  params: ["1", "1", "10", "5", "table_data"]
  description: "Read A1:E10 into variable"
```

### WRITE_ROW
Write multiple values across a row.

```yaml
- keyword: WRITE_ROW
  params: ["1", "ID", "Name", "Amount", "Date", "Status"]
```

### WRITE_COLUMN
Write multiple values down a column.

```yaml
- keyword: WRITE_COLUMN
  params: ["1", "January", "February", "March", "April"]
```

---

## Formulas & Styling

### ADD_FORMULA
Write a formula into a cell.

```yaml
- keyword: ADD_FORMULA
  params: ["11", "3", "=SUM(C2:C10)"]

- keyword: ADD_FORMULA
  params: ["11", "4", "=AVERAGE(D2:D10)"]
```

### STYLE_CELL
Apply formatting to a cell.

| Param | Required | Description |
|---|---|---|
| `row` | Yes | Row number |
| `col` | Yes | Column number |
| `bold` | No | `true` or `false` |
| `bg_color` | No | Hex color (e.g., `4472C4`) |
| `font_color` | No | Hex color (e.g., `FFFFFF`) |

```yaml
- keyword: STYLE_CELL
  params: ["1", "1", "true", "4472C4", "FFFFFF"]
  description: "Bold white text on blue background"
```

### AUTO_SIZE
Auto-fit all column widths to content.

```yaml
- keyword: AUTO_SIZE
```

---

## Bulk Operations

### MERGE_FILES
Merge multiple Excel files into one.

```yaml
- keyword: MERGE_FILES
  params: ["jan.xlsx", "feb.xlsx", "mar.xlsx", "q1_combined.xlsx"]
```

### SPLIT_FILE
Split a file into multiple files based on a column's unique values.

```yaml
- keyword: SPLIT_FILE
  params: ["sales.xlsx", "Region", "output/by_region"]
```

### FIND_REPLACE
Find and replace text across an entire file.

```yaml
- keyword: FIND_REPLACE
  params: ["data.xlsx", "OLD_VALUE", "NEW_VALUE", "data_updated.xlsx"]
```

### TO_CSV
Convert an Excel file to CSV.

```yaml
- keyword: TO_CSV
  params: ["report.xlsx", "export.csv"]
```

---

## Popup Handling (for COM mode)

### POPUP_CLICK
Add a rule to auto-click a button when a popup appears.

```yaml
- keyword: POPUP_CLICK
  params: ["OK"]

- keyword: POPUP_CLICK
  params: ["Enable Content"]
```

### POPUP_FILL
Fill a text field in a popup dialog.

```yaml
- keyword: POPUP_FILL
  params: ["Username", "admin"]
```

### POPUP_SELECT
Select an item from a dropdown in a popup.

```yaml
- keyword: POPUP_SELECT
  params: ["Department", "Finance"]
```

### POPUP_CHECK / POPUP_UNCHECK
Toggle checkboxes in popups.

```yaml
- keyword: POPUP_CHECK
  params: ["I agree to terms"]

- keyword: POPUP_UNCHECK
  params: ["Send notifications"]
```

### POPUP_SEND_KEYS
Send raw keystrokes to a popup (last resort).

```yaml
- keyword: POPUP_SEND_KEYS
  params: ["{ENTER}"]

- keyword: POPUP_SEND_KEYS
  params: ["{TAB}{TAB}admin{TAB}password123{ENTER}"]
```

---

## Fallback Actions (Unidentifiable Controls)

### CLICK_AT
Click at fixed coordinates relative to a dialog's top-left corner.
Use when a button has no readable text (VB UserForms, ActiveX controls).

```yaml
- keyword: CLICK_AT
  params: ["150", "85", "Security Warning"]
  description: "Click at (150,85) on 'Security Warning' dialog"
```

### IMAGE_CLICK
Click a control by matching a reference screenshot image.

```yaml
- keyword: IMAGE_CLICK
  params: ["debug_screenshots/ok_button.png", "Custom Dialog"]
```

### WAIT_POPUP
Pause execution until a specific popup appears.

```yaml
- keyword: WAIT_POPUP
  params: ["Enter Password", "30"]
  description: "Wait up to 30s for password dialog"
```

### SCREENSHOT
Save screenshots of all visible dialog windows (for debugging).

```yaml
- keyword: SCREENSHOT
  params: ["debug_output"]
```

### INSPECT_POPUP
Print the full control tree of all visible dialogs to the log.

```yaml
- keyword: INSPECT_POPUP
```

---

## Variables & Control Flow

### SET_VARIABLE
Store a named value for use in later steps.

```yaml
- keyword: SET_VARIABLE
  params: ["base_path", "C:\\Data\\Reports"]

- keyword: OPEN_FILE
  params: ["${base_path}\\quarterly.xlsb", "true", "true"]
```

### LOG
Print a message to the console and log file.

```yaml
- keyword: LOG
  params: ["Processing complete. Revenue = ${total_revenue}"]
```

### WAIT
Pause for a specified number of seconds.

```yaml
- keyword: WAIT
  params: ["3"]
  description: "Wait for Excel to finish calculating"
```

### RUN_MACRO
Execute a VBA macro (COM mode required).

```yaml
- keyword: RUN_MACRO
  params: ["RefreshAllPivots"]

- keyword: RUN_MACRO
  params: ["ProcessData", "2024", "Q4"]
  description: "Run macro with arguments"
```

---

## Report Generation

### GENERATE_REPORT
Create a formatted report from source data.

```yaml
- keyword: GENERATE_REPORT
  params: ["raw_data.xlsx", "formatted_report.xlsx", "Q4 Sales Report"]
```
