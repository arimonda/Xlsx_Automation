# XL Automation — User Manual

Comprehensive reference manual covering every feature of the XL Automation
framework. For a quicker, task-oriented walkthrough, see [USER_GUIDE.md](USER_GUIDE.md).

---

## Table of Contents

1. [System Requirements](#1-system-requirements)
2. [Installation and Setup](#2-installation-and-setup)
3. [Project Layout](#3-project-layout)
4. [Command-Line Interface](#4-command-line-interface)
5. [Configuration Files](#5-configuration-files)
6. [Keyword Reference — All 111 Keywords](#6-keyword-reference)
7. [Popup Rule Reference](#7-popup-rule-reference)
8. [Recorder Reference](#8-recorder-reference)
9. [Dialog Inspector Reference](#9-dialog-inspector-reference)
10. [Interactive Menu Reference](#10-interactive-menu-reference)
11. [Python API Reference](#11-python-api-reference)
12. [File Format Support Matrix](#12-file-format-support-matrix)
13. [Settings Reference](#13-settings-reference)
14. [Variable System](#14-variable-system)
15. [Execution Reports](#15-execution-reports)
16. [Logging](#16-logging)
17. [Security Considerations](#17-security-considerations)
18. [Performance Tuning](#18-performance-tuning)
19. [Limitations and Known Issues](#19-limitations-and-known-issues)

---

## 1. System Requirements

| Requirement | Minimum | Recommended |
|---|---|---|
| Operating System | Windows 10 | Windows 10/11 |
| Python | 3.8 | 3.10+ |
| Microsoft Excel | 2016 | 2019 / Microsoft 365 |
| RAM | 4 GB | 8 GB+ |
| Disk space | 100 MB | 500 MB (including Excel files) |

### Feature availability by platform

| Feature | Windows + Excel | Windows (no Excel) | macOS / Linux |
|---|---|---|---|
| .xlsx read/write | Yes | Yes | Yes |
| .xls read/write | Yes | Yes | Yes |
| .xlsb read (data only) | Yes | Yes | Yes |
| .xlsb read/write (full) | Yes | No | No |
| .xlsm read/write | Yes | No | No |
| COM automation | Yes | No | No |
| VBA macro execution | Yes | No | No |
| Popup handling | Yes | No | No |
| Action recording | Yes | No | No |
| Dialog inspection | Yes | No | No |
| Bulk operations | Yes | Yes | Yes |
| Report generation | Yes | Yes | Yes |

---

## 2. Installation and Setup

### 2.1 Install dependencies

```
pip install -r requirements.txt
```

### 2.2 Verify installation

```
python run_keywords.py --help
```

### 2.3 Post-install for pywin32 (if needed)

```
python -m pywin32_postinstall -install
```

### 2.4 Verify COM connectivity

```
python -c "import win32com.client; app = win32com.client.Dispatch('Excel.Application'); print('COM OK:', app.Version); app.Quit()"
```

### 2.5 Generate sample configs

```
python run_keywords.py --create-template
```

Creates `templates/sample_config.yaml` and `templates/sample_config.xlsx`.

---

## 3. Project Layout

```
Xlsx_Automation/
├── main.py                 ← Interactive CLI menu
├── run_keywords.py         ← Keyword runner, recorder, inspector CLI
├── requirements.txt        ← Python dependencies
│
├── xl_automation/           ← Core library package
│   ├── __init__.py         ← Public API
│   ├── core.py             ← ExcelAutomation, BulkOps, Reporter
│   ├── popup_handler.py    ← PopupHandler, rules, actions
│   ├── keyword_engine.py   ← KeywordEngine, config loaders
│   ├── recorder.py         ← ExcelRecorder, trackers
│   └── inspector.py        ← Dialog inspector utilities
│
├── examples/                ← Example scripts
├── tools/                   ← Setup and utility scripts
├── templates/               ← Config file templates
├── doc/                     ← Documentation
├── learning/                ← Tutorials and sample configs
├── input/                   ← Input files (user)
├── output/                  ← Output files (generated)
└── reports/                 ← Execution reports and logs
```

---

## 4. Command-Line Interface

### 4.1 run_keywords.py

Primary CLI for all automation tasks.

#### Run a config

```
python run_keywords.py <config_file>
```

Supported formats: `.yaml`, `.yml`, `.xlsx`, `.xls`

#### Record actions

```
python run_keywords.py --record <output_path> [--file <excel_file>]
```

| Flag | Required | Description |
|---|---|---|
| `--record <path>` | Yes | Output config path (.yaml or .xlsx) |
| `--file <path>` | No | Open this file when recording starts |

#### Inspect dialogs

```
python run_keywords.py --inspect [--excel] [--pid N] [--watch] [--screenshot]
```

| Flag | Description |
|---|---|
| `--excel` | Auto-find and attach to running Excel |
| `--pid N` | Attach to a specific process ID |
| `--watch` | Continuously poll for new dialogs |
| `--screenshot` | Save PNG screenshots of all dialogs |

#### Other options

```
python run_keywords.py --keywords          Print all 36 keywords
python run_keywords.py --create-template   Generate sample configs
python run_keywords.py --help              Show full help
```

### 4.2 main.py

Interactive menu with 15 options:

| # | Action |
|---|---|
| 1 | Create new Excel file |
| 2 | Read Excel file |
| 3 | Modify Excel file |
| 4 | Merge files |
| 5 | Split file by column |
| 6 | Convert XLS to XLSX |
| 7 | Convert to CSV |
| 8 | Find and Replace |
| 9 | Generate Report |
| 10 | Convert XLSB to XLSX |
| 11 | Run Keyword Config |
| 12 | Record Excel Actions |
| 13-15 | Run example scripts |
| 0 | Exit |

---

## 5. Configuration Files

### 5.1 YAML format

```yaml
settings:
  log_file: "reports/run_log.txt"
  report_file: "reports/run_report.xlsx"
  stop_on_failure: "true"
  debug: "false"

popup_rules:
  - rule_type: security_ok
    name: handle_security
  - rule_type: catch_all
    name: fallback

steps:
  - keyword: OPEN_FILE
    params: ["data.xlsb", "true", "true"]
    description: "Open the file"
  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

### 5.2 Excel format

Three sheets:

**Sheet: settings** (2 columns, no header)

| A | B |
|---|---|
| log_file | reports/run_log.txt |
| report_file | reports/run_report.xlsx |
| stop_on_failure | true |

**Sheet: popup_rules** (6 columns with header)

| rule_type | title_pattern | match_text | button | field_values | name |
|---|---|---|---|---|---|
| security_ok | | | | | handle_security |

**Sheet: steps** (header + data rows)

| Step | Keyword | Param1 | Param2 | Param3 | Param4 | Param5 | Param6 | Description |
|---|---|---|---|---|---|---|---|---|
| 1 | OPEN_FILE | data.xlsb | true | true | | | | Open file |
| 2 | SAVE_FILE | | | | | | | |
| 3 | CLOSE_FILE | | | | | | | |

### 5.3 Config loading rules

- Lines starting with `#` in the Keyword column are treated as comments
- Empty rows are skipped
- Parameter columns beyond the last non-empty one are ignored
- Sheet names are case-sensitive: `settings`, `steps`, `popup_rules`

---

## 6. Keyword Reference — All 111 Keywords

> Every step now supports two optional fields:
>
> | Field | Description |
> |---|---|
> | `assert` | Assertion expression to validate the step's return value (see [§6.8](#68-assertions--evidence)) |
> | `retry` | Per-step retry count (overrides global `retry_count` setting) |

### 6.1 File Operations

#### OPEN_FILE

Open an Excel file for processing.

| Param | Position | Required | Description |
|---|---|---|---|
| file_path | 1 | Yes | Path to the file |
| visible | 2 | No | `true`/`false` — show Excel window (default: `false`) |
| use_com | 3 | No | `true`/`false` — force COM mode (auto for .xlsb/.xlsm) |

```yaml
- keyword: OPEN_FILE
  params: ["data.xlsx"]

- keyword: OPEN_FILE
  params: ["report.xlsb", "true", "true"]
```

Engine selection logic:
- `.xlsx` / `.xlsm` → openpyxl (unless `use_com=true`)
- `.xls` → xlrd / xlwt
- `.xlsb` → COM (always)
- New file (doesn't exist) → openpyxl (creates `.xlsx`)

#### SAVE_FILE

Save the open workbook.

| Param | Position | Required | Description |
|---|---|---|---|
| output_path | 1 | No | Save As to a new path |

```yaml
- keyword: SAVE_FILE

- keyword: SAVE_FILE
  params: ["output/final.xlsx"]
```

#### CLOSE_FILE

Close the workbook and release all resources. Always pair with `OPEN_FILE`.

```yaml
- keyword: CLOSE_FILE
```

#### CONVERT_FILE

Convert between file formats.

| Param | Position | Required | Description |
|---|---|---|---|
| input_path | 1 | Yes | Source file |
| output_path | 2 | Yes | Destination file |

Supported conversions: `.xls→.xlsx`, `.xlsb→.xlsx`, `any→.csv`

```yaml
- keyword: CONVERT_FILE
  params: ["legacy.xls", "modern.xlsx"]
```

### 6.2 Sheet Operations

#### SELECT_SHEET

| Param | Position | Required | Description |
|---|---|---|---|
| sheet_name or index | 1 | Yes | Sheet name (string) or 0-based index (integer) |

```yaml
- keyword: SELECT_SHEET
  params: ["Summary"]

- keyword: SELECT_SHEET
  params: ["0"]
```

#### CREATE_SHEET

| Param | Position | Required | Description |
|---|---|---|---|
| sheet_name | 1 | Yes | Name for the new sheet |

#### DELETE_SHEET

| Param | Position | Required | Description |
|---|---|---|---|
| sheet_name | 1 | Yes | Name of sheet to delete |

#### LIST_SHEETS

No parameters. Prints all sheet names to the log.

### 6.3 Cell Operations

#### WRITE_CELL

| Param | Position | Required | Description |
|---|---|---|---|
| row | 1 | Yes | Row number (1-based) |
| col | 2 | Yes | Column number (1-based) |
| value | 3 | Yes | Value to write |

Values are auto-typed: `"123"` becomes integer, `"12.5"` becomes float,
`"true"` becomes boolean, everything else stays as string.

```yaml
- keyword: WRITE_CELL
  params: ["1", "1", "Hello"]

- keyword: WRITE_CELL
  params: ["5", "3", "${calculated_value}"]
```

#### READ_CELL

| Param | Position | Required | Description |
|---|---|---|---|
| row | 1 | Yes | Row number |
| col | 2 | Yes | Column number |
| variable_name | 3 | No | Store the result in this variable |

```yaml
- keyword: READ_CELL
  params: ["5", "3", "total"]
```

#### READ_RANGE

| Param | Position | Required | Description |
|---|---|---|---|
| start_row | 1 | Yes | First row |
| start_col | 2 | Yes | First column |
| end_row | 3 | Yes | Last row |
| end_col | 4 | Yes | Last column |
| variable_name | 5 | No | Store result in variable |

#### WRITE_ROW

| Param | Position | Required | Description |
|---|---|---|---|
| row | 1 | Yes | Row number |
| value1..N | 2+ | Yes | Values to write across columns |

```yaml
- keyword: WRITE_ROW
  params: ["1", "Name", "Age", "City", "Salary"]
```

#### WRITE_COLUMN

| Param | Position | Required | Description |
|---|---|---|---|
| col | 1 | Yes | Column number |
| value1..N | 2+ | Yes | Values to write down rows |

### 6.4 Formula and Styling

#### ADD_FORMULA

| Param | Position | Required | Description |
|---|---|---|---|
| row | 1 | Yes | Row number |
| col | 2 | Yes | Column number |
| formula | 3 | Yes | Excel formula (must start with `=`) |

```yaml
- keyword: ADD_FORMULA
  params: ["11", "3", "=SUM(C2:C10)"]
```

#### STYLE_CELL

| Param | Position | Required | Description |
|---|---|---|---|
| row | 1 | Yes | Row number |
| col | 2 | Yes | Column number |
| bold | 3 | No | `true` or `false` |
| bg_color | 4 | No | Hex color without `#` (e.g., `4472C4`) |
| font_color | 5 | No | Hex color without `#` (e.g., `FFFFFF`) |

```yaml
- keyword: STYLE_CELL
  params: ["1", "1", "true", "4472C4", "FFFFFF"]
```

#### AUTO_SIZE

No parameters. Auto-fits all column widths to their content.

### 6.5 Bulk Operations

#### MERGE_FILES

| Param | Position | Required | Description |
|---|---|---|---|
| file1..N | 1..N-1 | Yes | Files to merge |
| output_path | last | Yes | Output file path |

```yaml
- keyword: MERGE_FILES
  params: ["jan.xlsx", "feb.xlsx", "mar.xlsx", "q1.xlsx"]
```

#### SPLIT_FILE

| Param | Position | Required | Description |
|---|---|---|---|
| file_path | 1 | Yes | Source file |
| column_name | 2 | Yes | Column to split by |
| output_dir | 3 | Yes | Output directory |

#### FIND_REPLACE

| Param | Position | Required | Description |
|---|---|---|---|
| file_path | 1 | Yes | Source file |
| find_value | 2 | Yes | Value to find |
| replace_value | 3 | Yes | Replacement value |
| output_path | 4 | No | Output file (modifies in-place if omitted) |

#### TO_CSV

| Param | Position | Required | Description |
|---|---|---|---|
| file_path | 1 | Yes | Source Excel file |
| csv_path | 2 | No | Output CSV path |

#### GENERATE_REPORT

| Param | Position | Required | Description |
|---|---|---|---|
| source_file | 1 | Yes | Data source |
| output_file | 2 | Yes | Report output path |
| title | 3 | No | Report title (default: "Report") |

### 6.6 Popup Keywords (inline, during execution)

#### POPUP_CLICK

Adds a runtime rule to click a button when any popup appears.

| Param | Position | Required | Description |
|---|---|---|---|
| button_text | 1 | Yes | Button label to click |

#### POPUP_FILL

| Param | Position | Required | Description |
|---|---|---|---|
| field_label | 1 | Yes | Field label/name |
| value | 2 | Yes | Value to type |

#### POPUP_SELECT

| Param | Position | Required | Description |
|---|---|---|---|
| combo_label | 1 | Yes | Dropdown label |
| item_text | 2 | Yes | Item to select |

#### POPUP_CHECK

| Param | Position | Required | Description |
|---|---|---|---|
| checkbox_label | 1 | Yes | Checkbox label to check |

#### POPUP_UNCHECK

| Param | Position | Required | Description |
|---|---|---|---|
| checkbox_label | 1 | Yes | Checkbox label to uncheck |

#### POPUP_SEND_KEYS

| Param | Position | Required | Description |
|---|---|---|---|
| keys | 1 | Yes | Keystroke string |

Key codes: `{ENTER}`, `{TAB}`, `{ESC}`, `{DELETE}`, `{BACKSPACE}`,
`{F1}`-`{F12}`, `%` (Alt), `^` (Ctrl), `+` (Shift).

#### POPUP_RADIO_SELECT

Select a radio button (option button) in a popup dialog.

| Param | Position | Required | Description |
|---|---|---|---|
| radio_label | 1 | Yes | Radio button label text |

#### POPUP_LIST_SELECT

Select an item in a ListBox control (common in VBA UserForms).

| Param | Position | Required | Description |
|---|---|---|---|
| list_label | 1 | Yes | ListBox control label or automation ID |
| item_text | 2 | Yes | Text of the item to select |

#### POPUP_TAB_SELECT

Switch to a specific tab in a tab control (common in multi-page dialogs).

| Param | Position | Required | Description |
|---|---|---|---|
| tab_name | 1 | Yes | Tab control label or automation ID |
| tab_index | 2 | Yes | Zero-based index of the tab to select |

### 6.7 Extended Excel Operations

#### SELECT_RANGE

Select a cell range in the active worksheet.

| Param | Position | Required | Description |
|---|---|---|---|
| range_address | 1 | Yes | Range like `$A$1:$D$10` or `A1:D10` |

#### SWITCH_WORKBOOK

Switch the active workbook when multiple workbooks are open.

| Param | Position | Required | Description |
|---|---|---|---|
| workbook_name | 1 | Yes | Name of the workbook (e.g. `Book1.xlsx`) |

#### RENAME_SHEET

Rename a worksheet.

| Param | Position | Required | Description |
|---|---|---|---|
| old_name | 1 | Yes | Current sheet name |
| new_name | 2 | Yes | New sheet name |

#### AUTOFILTER

Toggle AutoFilter on a range, or remove it.

| Param | Position | Required | Description |
|---|---|---|---|
| range_or_off | 1 | Yes | Range address (e.g. `A1:D100`) or `off` |

#### FREEZE_PANES

Freeze or unfreeze panes in the active window.

| Param | Position | Required | Description |
|---|---|---|---|
| row_or_off | 1 | Yes | Row number or `off` to unfreeze |
| col | 2 | No | Column number (required when freezing) |

### 6.8 New Excel Operations (COM-backed)

| Keyword | Description | Params |
|---|---|---|
| `NEW_WORKBOOK` | Create empty workbook | `[visible]` |
| `SAVE_AS` | Save with new name/format | `output_path [, file_format]` |
| `COPY_SHEET` | Copy sheet | `sheet_name [, new_name] [, target_wb]` |
| `MOVE_SHEET` | Move sheet position | `sheet_name, position` |
| `HIDE_SHEET` | Hide a sheet | `sheet_name` |
| `UNHIDE_SHEET` | Unhide a sheet | `sheet_name` |
| `PROTECT_SHEET` | Protect sheet | `[password]` |
| `UNPROTECT_SHEET` | Unprotect sheet | `[password]` |
| `PROTECT_WORKBOOK` | Protect workbook structure | `[password]` |
| `UNPROTECT_WORKBOOK` | Unprotect workbook | `[password]` |
| `CLEAR_CELL` | Clear cell content | `row, col` or `range_address` |
| `CLEAR_RANGE` | Clear range | `range_address [, contents\|formats\|all]` |
| `COPY_RANGE` | Copy to clipboard | `range_address` |
| `PASTE_RANGE` | Paste clipboard | `row, col [, paste_type]` |
| `FILL_DOWN` | Fill formula down | `range_address` |
| `FILL_RIGHT` | Fill formula right | `range_address` |
| `FILL_SERIES` | Auto-fill series | `source_range, dest_range` |
| `INSERT_ROW` | Insert rows | `row_number [, count]` |
| `DELETE_ROW` | Delete rows | `row_number [, count]` |
| `INSERT_COLUMN` | Insert columns | `col_number [, count]` |
| `DELETE_COLUMN` | Delete columns | `col_number [, count]` |
| `HIDE_ROW` | Hide rows | `row_number [, count]` |
| `UNHIDE_ROW` | Unhide rows | `row_number [, count]` |
| `HIDE_COLUMN` | Hide columns | `col_number [, count]` |
| `UNHIDE_COLUMN` | Unhide columns | `col_number [, count]` |
| `SET_ROW_HEIGHT` | Set row height | `row_number, height` |
| `SET_COLUMN_WIDTH` | Set column width | `col_number, width` |
| `SET_FONT` | Set font properties | `range, font_name [, size] [, bold] [, italic] [, underline] [, color]` |
| `SET_NUMBER_FORMAT` | Set number format | `range, format_code` |
| `SET_ALIGNMENT` | Set alignment | `range, horizontal, vertical [, wrap_text]` |
| `SET_BORDER` | Set borders | `range, style [, color] [, edges]` |
| `MERGE_CELLS` | Merge cells | `range_address` |
| `UNMERGE_CELLS` | Unmerge cells | `range_address` |
| `CONDITIONAL_FORMAT` | Add conditional format | `range, rule_type, value [, format_json]` |
| `APPLY_FILTER` | Filter by column value | `col_number, criteria [, operator]` |
| `CLEAR_FILTER` | Clear all filters | (none) |
| `SORT_RANGE` | Sort a range | `range_address, sort_col [, ascending]` |
| `REMOVE_DUPLICATES` | Remove duplicates | `range_address [, col_numbers]` |
| `DATA_VALIDATION` | Add validation | `range, type, formula1 [, formula2]` |
| `SET_ZOOM` | Set zoom level | `percent (10-400)` |
| `NAMED_RANGE` | Create named range | `name, range_address [, scope]` |
| `DELETE_NAMED_RANGE` | Delete named range | `name` |
| `ADD_COMMENT` | Add cell comment | `row, col, text` |
| `DELETE_COMMENT` | Delete cell comment | `row, col` |
| `ADD_HYPERLINK` | Add hyperlink | `row, col, url [, display_text]` |
| `ADD_CHART` | Insert chart | `data_range, chart_type [, title]` |
| `ADD_IMAGE` | Insert image | `image_path, cell_address [, width] [, height]` |
| `SET_PRINT_AREA` | Set print area | `range_address` |
| `SET_PAGE_SETUP` | Page setup | `orientation [, paper_size] [, fit_wide] [, fit_tall]` |
| `PRINT_PREVIEW` | Show print preview | (none) |

### 6.9 New Popup/UI Operations

| Keyword | Description | Params |
|---|---|---|
| `POPUP_DOUBLE_CLICK` | Double-click a control | `control_name [, title_pattern]` |
| `POPUP_RIGHT_CLICK` | Right-click a control | `control_name [, title_pattern]` |
| `POPUP_TREE_SELECT` | Select TreeView node | `node_path (Root\|Child\|Leaf) [, title_pattern]` |
| `POPUP_SLIDER` | Set slider/trackbar value | `slider_name, value [, title_pattern]` |
| `POPUP_DATE_PICK` | Pick date from date picker | `picker_name, date_value [, title_pattern]` |
| `POPUP_SCROLL` | Scroll in scrollable area | `direction (up\|down\|left\|right), amount [, title_pattern]` |
| `POPUP_CLOSE` | Close a popup window | `[title_pattern] [, method: close\|escape\|alt_f4]` |
| `POPUP_MENU_SELECT` | Select from context menu | `menu_item_text [, submenu_text]` |
| `POPUP_GET_TEXT` | Read text from control | `control_name, variable_name [, title_pattern]` |
| `POPUP_WAIT_CLOSE` | Wait for popup to close | `title_pattern [, timeout_secs]` |
| `POPUP_DRAG` | Drag within dialog | `from_x, from_y, to_x, to_y [, title_pattern]` |
| `FILE_DIALOG_SELECT` | Handle Open/Save dialog | `file_path [, title_pattern]` |

### 6.10 Flow Control

| Keyword | Description | Params |
|---|---|---|
| `IF_CELL_EQUALS` | Conditional branch | `row, col, expected, goto_step` |
| `LOOP_RANGE` | Loop over rows | `start_row, end_row [, step_label]` |
| `END_LOOP` | End of loop block | (none) |

### 6.11 Fallback and Debug Keywords

#### CLICK_AT

Click at pixel coordinates relative to a dialog window's top-left corner.

| Param | Position | Required | Description |
|---|---|---|---|
| x_offset | 1 | Yes | X pixels from dialog left edge |
| y_offset | 2 | Yes | Y pixels from dialog top edge |
| title_pattern | 3 | No | Regex to match dialog title (default: `.*`) |

#### IMAGE_CLICK

Click a control by matching a reference screenshot.

| Param | Position | Required | Description |
|---|---|---|---|
| image_path | 1 | Yes | Path to reference PNG image |
| title_pattern | 2 | No | Regex to match dialog title |

Requires `Pillow`. `opencv-python` optional for better matching.

#### WAIT_POPUP

Block execution until a popup with a matching title appears.

| Param | Position | Required | Description |
|---|---|---|---|
| title_pattern | 1 | Yes | Regex to match dialog title |
| timeout_secs | 2 | No | Max wait seconds (default: 30) |

Raises `TimeoutError` if the popup doesn't appear within the timeout.

#### SCREENSHOT

Save screenshots of all visible dialog windows.

| Param | Position | Required | Description |
|---|---|---|---|
| output_dir | 1 | No | Directory to save PNGs (default: `debug_screenshots`) |

#### INSPECT_POPUP

No parameters. Prints every visible dialog's controls to the log, including
type, text, automation ID, and coordinate offsets. Also generates YAML
rule snippets.

### 6.8 Control Flow Keywords

#### SET_VARIABLE

| Param | Position | Required | Description |
|---|---|---|---|
| name | 1 | Yes | Variable name |
| value | 2 | No | Value (default: empty string) |

#### LOG

| Param | Position | Required | Description |
|---|---|---|---|
| message | 1+ | Yes | Message (all params joined with space) |

Supports variable substitution: `"Total: ${total}"`

#### WAIT

| Param | Position | Required | Description |
|---|---|---|---|
| seconds | 1 | Yes | Duration to pause |

#### RUN_MACRO

| Param | Position | Required | Description |
|---|---|---|---|
| macro_name | 1 | Yes | VBA macro name |
| arg1..N | 2+ | No | Arguments to pass to the macro |

Requires COM mode. Returns the macro's return value in the step detail.

#### ASSERT

Explicitly assert a stored variable's value.

| Param | Position | Required | Description |
|---|---|---|---|
| variable_name | 1 | Yes | Variable to check |
| assertion_expr | 2 | No | Expression (default: `not_empty`) |

```yaml
- keyword: ASSERT
  params: ["total", "greater_than:1000"]
  description: "Verify total exceeds 1000"
```

#### TAKE_SCREENSHOT

Capture a full-screen screenshot as evidence.

| Param | Position | Required | Description |
|---|---|---|---|
| tag | 1 | No | Label for the screenshot file (default: `manual`) |

```yaml
- keyword: TAKE_SCREENSHOT
  params: ["after_data_write"]
```

### 6.8 Assertions & Evidence

#### Inline assertions

Any step can include an `assert` field. The engine evaluates it against the step's return value.

```yaml
- keyword: READ_CELL
  params: ["1", "1", "header"]
  assert: "equals:Revenue"
```

#### Assertion expressions

| Expression | Description | Example |
|---|---|---|
| `equals:<value>` | Exact string match | `equals:Revenue` |
| `not_empty` | Not None or empty string | `not_empty` |
| `contains:<text>` | Substring present | `contains:Total` |
| `not_contains:<text>` | Substring absent | `not_contains:Error` |
| `greater_than:<n>` | Numeric > n | `greater_than:100` |
| `less_than:<n>` | Numeric < n | `less_than:0.05` |
| `matches:<regex>` | Regex match | `matches:^[A-Z]{3}$` |
| `true` | Truthy | `true` |
| `false` | Falsy | `false` |

When an assertion fails, the step is marked FAIL, a screenshot is captured (if enabled), and the retry logic activates (if configured).

#### Per-step retry

Override the global retry count for critical steps:

```yaml
- keyword: RUN_MACRO
  params: ["RefreshConnection"]
  retry: 5
  description: "Retry up to 5 times if macro fails"
```

---

## 7. Popup Rule Reference

### 7.1 Rule types

| rule_type | Purpose | Key Fields |
|---|---|---|
| `security_ok` | Click OK on security/macro warnings | — |
| `enable_editing` | Click "Enable Editing" on Protected View | — |
| `update_links` | Handle "Update Links?" dialog | `button` |
| `readonly_edit` | Click "Edit" on read-only prompt | — |
| `save_prompt` | Handle "Save changes?" dialog | `button` |
| `click_button` | Click a specific button on any dialog | `title_pattern`, `button` |
| `form_fill` | Fill fields and submit a form | `title_pattern`, `field_values`, `button` |
| `click_at` | Click at coordinates (unnamed controls) | `title_pattern`, `x_offset`, `y_offset` |
| `image_click` | Click by matching screenshot image | `title_pattern`, `image_path` |
| `catch_all` | Last-resort: try OK/Yes/Close on anything | — |

### 7.2 Rule fields

| Field | Type | Description |
|---|---|---|
| `rule_type` | string | One of the types above |
| `title_pattern` | regex | Pattern to match window title (default: `.*`) |
| `match_text` | regex | Pattern to match dialog body text (optional) |
| `button` | string | Button text to click (default: `OK`) |
| `field_values` | string | Semicolon-separated `Key=Value` pairs |
| `name` | string | Identifier for logging |
| `x_offset` | integer | X coordinate for `click_at` |
| `y_offset` | integer | Y coordinate for `click_at` |
| `image_path` | string | Path to reference image for `image_click` |
| `priority` | integer | Override priority (lower = runs first) |

### 7.3 Priority order (default)

| Priority | Rule Type |
|---|---|
| 40 | enable_editing |
| 42 | readonly_edit |
| 45 | update_links |
| 50 | security_ok |
| 60 | save_prompt |
| 70 | form_fill |
| 75 | click_at, image_click |
| 80 | click_button |
| 999 | catch_all |

### 7.4 field_values syntax

Semicolon-separated `Key=Value` pairs:

```
Employee ID=EMP001; Department=Finance; Amount=50000
```

Keys are matched against field labels in the dialog. Matching is
case-insensitive substring.

---

## 8. Recorder Reference

### 8.1 How it works

The recorder uses two parallel capture strategies with **seven detection layers**
for popup interactions — combining **UI Automation (accessibility API)**,
**read-only Win32 APIs**, and **mouse-button state (PID-scoped)**:

> **VDI/VM/RDP Security Guarantee:**
> The recorder uses **NONE** of the following APIs that trigger EDR alerts:
> keyboard key state polling (`GetAsyncKeyState` for keyboard keys, `GetKeyState`,
> `GetKeyboardState`), `SendMessage` (to other processes), `SendInput`,
> `keybd_event`, `mouse_event`, `SetWindowsHookEx`, `pynput`.
>
> Mouse-button polling (`VK_LBUTTON` only) is PID-scoped and used by standard
> drag-and-drop, tooltip, and paint applications — it is **not** a keylogger
> pattern and does **not** trigger EDR/AV alerts.
>
> Run `python -m xl_automation.recorder --security-check` to verify.

1. **COM State Polling (Enhanced)** (every 0.5s) — detects:
   - Cell edits, formulas, sheet creation/deletion/renaming/switching
   - File open, workbook switching (multi-WB)
   - Range selection (multi-cell)
   - Formatting changes (bold, italic, colors, font size, number format,
     font name, alignment, wrap text, borders)
   - AutoFilter toggle, Freeze panes toggle, Zoom changes
   - Row/column insert/delete, Merge/unmerge cells
   - Sheet hide/unhide, Sheet/Workbook protection toggle
   - Comment add/delete, Hyperlink add, Named range add/delete
2. **UIAPopupTracker** (7 layers, VDI/VM/RDP safe):
   - **Layer 1 — UIA control state diff**: Uses `pywinauto` UI Automation
     (the same accessibility API used by screen readers like NVDA/JAWS)
     to snapshot all dialog child controls (Button, CheckBox, RadioButton,
     Edit, ComboBox, ListBox, TabControl, Spinner, ProgressBar, ScrollBar,
     TreeView, ListView). Compares snapshots to detect state changes.
   - **Layer 2 — Mouse-click detection** (`VK_LBUTTON` only, PID-scoped):
     Detects when the user clicks on a dialog control by polling the mouse
     left button state + `GetCursorPos` + `WindowFromPoint`. Emits:
     - `POPUP_CLICK` for recognized buttons (including non-closing ones like
       Apply, Browse, Help).
     - UIA name fallback for buttons without text (icon-only buttons).
     - `CLICK_AT` coordinate fallback for completely unrecognizable controls.
     - Auto-screenshots the dialog for `IMAGE_CLICK` authoring.
   - **Layer 3 — UIA focused element tracking**: Uses `pywinauto.UIAElementInfo`
     (the official UI Automation focused element API) to track which control
     has focus. When focus leaves an Edit control, flushes its text as
     `POPUP_FILL`.
   - **Layer 4 — Dialog-close keystroke inference** (effect-based, no key
     polling): When a dialog closes without a visible button disappearance,
     infers `POPUP_SEND_KEYS` (`{ENTER}` or `{ESCAPE}`) from the effect.
   - **Layer 5 — Context menu detection**: Enumerates `#32768` popup menus
     belonging to the Excel PID, logs menu items for debugging.
   - **Layer 6 — Security info-bar detection**: Scans the main Excel window
     for "Enable Editing" / "Enable Content" / "Enable Macros" security
     buttons via UIA → emits `POPUP_CLICK`.
   - **Layer 7 — Progress dialog detection**: Tracks dialogs with
     "Please wait" / "Loading" titles → emits `WAIT` when they complete.
   - Emits `WAIT_POPUP` for newly appeared dialogs.
   - Auto-screenshots new dialogs and unidentifiable controls for debugging.
   - Uses `win32api.RegisterHotKey` for stop/debug hotkeys.
   - Password fields are masked automatically.
   - An audit log is written to `reports/recorder_audit.log`.
   - **Self-check on startup**: `verify_security_compliance()` validates
     all security guarantees before recording begins.

### 8.2 Capture matrix

#### COM State Polling

| Action | Keyword Generated |
|---|---|
| Switch sheet | `SELECT_SHEET` |
| Type in cell | `WRITE_CELL` |
| Enter formula | `ADD_FORMULA` |
| Create sheet | `CREATE_SHEET` |
| Delete sheet | `DELETE_SHEET` |
| Rename sheet | `RENAME_SHEET` |
| Open file | `OPEN_FILE` |
| Switch workbook | `SWITCH_WORKBOOK` |
| Select multi-cell range | `SELECT_RANGE` |
| Format cell (bold, italic, color, font, alignment, border, wrap, number format) | `STYLE_CELL` |
| Toggle AutoFilter | `AUTOFILTER` |
| Toggle freeze panes | `FREEZE_PANES` |
| Change zoom level | `SET_ZOOM` |
| Insert row(s) | `INSERT_ROW` |
| Delete row(s) | `DELETE_ROW` |
| Insert column(s) | `INSERT_COLUMN` |
| Delete column(s) | `DELETE_COLUMN` |
| Merge cells | `MERGE_CELLS` |
| Unmerge cells | `UNMERGE_CELLS` |
| Hide sheet | `HIDE_SHEET` |
| Unhide sheet | `UNHIDE_SHEET` |
| Protect/unprotect sheet | `PROTECT_SHEET` / `UNPROTECT_SHEET` |
| Protect/unprotect workbook | `PROTECT_WORKBOOK` / `UNPROTECT_WORKBOOK` |
| Add comment | `ADD_COMMENT` |
| Delete comment | `DELETE_COMMENT` |
| Add hyperlink | `ADD_HYPERLINK` |
| Create named range | `NAMED_RANGE` |
| Delete named range | `DELETE_NAMED_RANGE` |
| Close file | `SAVE_FILE` / `CLOSE_FILE` |

#### UIAPopupTracker Layers

| Action | Detection Layer | Keyword Generated |
|---|---|---|
| Click popup button (disappears) | Layer 1 (UIA state diff) | `POPUP_CLICK` |
| Click popup button (stays visible: Apply, Browse, Help) | Layer 2 (mouse click) | `POPUP_CLICK` |
| Click icon-only button (no text) | Layer 2 (UIA name fallback) | `POPUP_CLICK` |
| Click unrecognizable control | Layer 2 (coordinate fallback) | `CLICK_AT` + auto-screenshot |
| Type in popup field | Layer 1 + Layer 3 (UIA focus) | `POPUP_FILL` |
| Select from combobox | Layer 1 (UIA state diff) | `POPUP_SELECT` |
| Toggle checkbox | Layer 1 (UIA state diff) | `POPUP_CHECK` / `POPUP_UNCHECK` |
| Select radio button | Layer 1 (UIA state diff) | `POPUP_RADIO_SELECT` |
| Select listbox item | Layer 1 (UIA state diff) | `POPUP_LIST_SELECT` |
| Switch tab in tab control | Layer 1 (UIA state diff) | `POPUP_TAB_SELECT` |
| Select TreeView node | Layer 1 (UIA state diff) | `POPUP_TREE_SELECT` |
| Move slider/trackbar | Layer 1 (UIA state diff) | `POPUP_SLIDER` |
| Pick date from DateTimePicker | Layer 1 (UIA state diff) | `POPUP_DATE_PICK` |
| Scroll in scrollable area | Layer 1 (UIA state diff) | `POPUP_SCROLL` |
| Change spinner value | Layer 1 (UIA state diff) | `POPUP_FILL` |
| Press Enter/Esc to close dialog | Layer 4 (effect inference) | `POPUP_SEND_KEYS` |
| Right-click context menu | Layer 5 (menu detection) | (logged for debug) |
| Security bar button | Layer 6 (UIA scan) | `POPUP_CLICK` |
| Progress dialog completion | Layer 7 (title matching) | `WAIT` |
| New dialog appears | Layer 1 (new dialog) | `WAIT_POPUP` + auto-screenshot |

### 8.3 Hotkeys

| Hotkey | Action |
|---|---|
| **Ctrl+Shift+Q** | Stop recording, export config, close Excel |
| **Ctrl+Shift+D** | Snapshot all visible dialogs (debug mode) |

### 8.4 Output formats

| Extension | Format | Contents |
|---|---|---|
| `.yaml` | YAML text | steps list with keywords and params |
| `.xlsx` | Excel | 3 sheets: settings, steps, popup_rules |

### 8.5 Deduplication

The recorder automatically:
- Deduplicates identical keyword+params within a 2-second window
- Skips empty/null snapshots
- Runs security self-check before starting (blocks if any check fails)

---

## 9. Dialog Inspector Reference

### 9.1 Usage

```
python run_keywords.py --inspect [options]
```

### 9.2 Output per dialog

For each visible dialog, the inspector prints:

```
HWND:    12345678
Title:   "Custom VB Form"
Class:   ThunderDFrame
Rect:    (100, 200, 500, 400)  [400x200]

Controls (5):
  #  Type             Text              AutoID          Offset      Status
  1  Button           "OK"              btn_ok          (90, 165)   OK
  2  Button           ""                ""              (200, 165)  UNIDENTIFIABLE
  3  Edit             "Username"        txt_user        (150, 50)   OK
  4  Edit             ""                txt_pass        (150, 90)   OK
  5  ComboBox         "Region"          cbo_region      (150, 130)  OK
```

### 9.3 Generated YAML rules

The inspector generates ready-to-paste popup rule snippets for each dialog,
including coordinate fallbacks for unidentifiable controls.

---

## 10. Interactive Menu Reference

The menu (`python main.py`) accepts numeric choices:

| Choice | Function | Description |
|---|---|---|
| 1 | `create_new_file()` | Prompts for path, columns, rows |
| 2 | `read_file()` | Reads and displays Excel contents |
| 3 | `modify_file()` | Opens for writing, prompts for cell edits |
| 4 | `merge_files()` | Prompts for files, merges into one |
| 5 | `split_file()` | Prompts for column, splits by values |
| 6 | `convert_xls_to_xlsx()` | Prompts for paths |
| 7 | `convert_to_csv()` | Prompts for paths |
| 8 | `find_replace()` | Prompts for find/replace values |
| 9 | `generate_report()` | Prompts for source, title |
| 10 | `convert_xlsb_to_xlsx()` | Prompts for paths (COM) |
| 11 | `run_keyword_config()` | Prompts for config file path |
| 12 | `record_excel_actions()` | Prompts for output and optional file |

---

## 11. Python API Reference

For developers who want to use the library directly:

```python
from xl_automation import ExcelAutomation, ExcelBulkOperations, ExcelReporter

# Basic usage
excel = ExcelAutomation("data.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)
excel.write_data(1, 1, "Hello")
excel.save_workbook()
excel.close()

# COM mode for .xlsb
from xl_automation import ExcelCOMAutomation
with ExcelCOMAutomation("app.xlsb", visible=True) as com:
    com.load_workbook()
    com.run_macro("ProcessData")
    com.save_workbook()

# Bulk operations
ExcelBulkOperations.merge_excel_files(["a.xlsx", "b.xlsx"], "merged.xlsx")
ExcelBulkOperations.excel_to_csv("data.xlsx", "data.csv")

# Report generation
reporter = ExcelReporter("report.xlsx")
reporter.create_report(df, title="Sales Report", include_summary=True)
reporter.save_report()
```

Full API details are in [API_REFERENCE.md](API_REFERENCE.md).

---

## 12. File Format Support Matrix

| Format | Extension | Read | Write | COM | Macros | Popups | Library |
|---|---|---|---|---|---|---|---|
| Excel 2007+ | `.xlsx` | Yes | Yes | Optional | No | If COM | openpyxl |
| Excel Macro | `.xlsm` | Yes | Yes | Recommended | Yes | Yes | openpyxl / COM |
| Excel Binary | `.xlsb` | Data only | **COM** | **Required** | Yes | Yes | pyxlsb / COM |
| Excel 97-2003 | `.xls` | Yes | Yes | No | No | No | xlrd / xlwt |
| CSV | `.csv` | Yes | Yes | No | No | No | pandas |

---

## 13. Settings Reference

All settings are optional. Placed in the `settings` section of config.

### Core Settings

| Setting | Type | Default | Description |
|---|---|---|---|
| `log_file` | path | (none) | Path to write log file |
| `report_file` | path | auto-generated | Execution report path (.html or .xlsx) |
| `report_format` | string | `"html"` | `"html"`, `"xlsx"`, or `"both"` |
| `stop_on_failure` | bool string | `"true"` | Stop on first FAIL step |
| `debug` | bool string | `"false"` | Enable verbose debug logging |

### Evidence & Screenshot Settings

| Setting | Type | Default | Description |
|---|---|---|---|
| `screenshot_on_failure` | bool string | `"true"` | Auto-capture screenshot on step failure |
| `screenshot_on_pass` | bool string | `"false"` | Capture screenshot on step pass too |
| `screenshot_dir` | path | `"reports/screenshots"` | Directory for screenshot files |

### Retry Settings

| Setting | Type | Default | Description |
|---|---|---|---|
| `retry_count` | integer string | `"0"` | Global retry count (0 = no retry) |
| `retry_delay` | float string | `"3"` | Seconds to wait between retries |

Per-step retry overrides the global setting — add `retry: N` to any step.

### Video Recording Settings

| Setting | Type | Default | Description |
|---|---|---|---|
| `video` | string | `"disabled"` | `"disabled"`, `"on_failure"`, or `"full"` |
| `video_dir` | path | `"reports/videos"` | Directory for video files |
| `video_fps` | integer string | `"5"` | Frames per second |
| `video_buffer_secs` | integer string | `"30"` | Rolling buffer seconds (on_failure mode) |

**Video modes:**
- **disabled** — No recording (default, zero overhead).
- **on_failure** — Keeps a rolling buffer in memory. When a step fails, the last N seconds are saved as a `.avi` clip alongside the screenshot. Requires `mss` and `opencv-python`.
- **full** — Records the entire execution from start to finish into a single `.avi` file. File is linked in the HTML report.

---

## 14. Variable System

### Setting

```yaml
- keyword: SET_VARIABLE
  params: ["name", "value"]
```

### Reading into variable

```yaml
- keyword: READ_CELL
  params: ["row", "col", "variable_name"]
```

### Using

```yaml
- keyword: LOG
  params: ["Value is: ${variable_name}"]
```

### Scope

Variables persist for the entire engine run (all steps). They are not
shared between separate `run_keywords.py` invocations.

### Auto-typing

Values are automatically converted:
- `"123"` → integer `123`
- `"12.5"` → float `12.5`
- `"true"` / `"yes"` → boolean `True`
- `"false"` / `"no"` → boolean `False`
- Everything else → string

---

## 15. Execution Reports

After every run, the engine generates a detailed execution report.

### HTML Report (default)

The HTML report provides a rich, self-contained page with:

- **Summary dashboard** — total steps, passed, failed, retried, pass rate
- **Step-by-step table** — keyword, params, status badge, detail, assertion result, duration
- **Embedded screenshots** — failure screenshots are base64-encoded into the HTML (no external files needed to view)
- **Video links** — references to `.avi` clips for failure/full recordings

| Column | Content |
|---|---|
| # | Step number |
| Keyword | Keyword executed |
| Description / Params | Step description or parameter list |
| Status | `PASS` or `FAIL` badge, plus retry indicator |
| Detail | Return value or error message |
| Assertion | Assertion expression result (PASS/FAIL) |
| Duration | Time taken for the step (seconds) |
| Evidence | Screenshot thumbnail (clickable) + video clip link |

### Excel Report (legacy)

For spreadsheet-based reporting, set `report_format: "xlsx"` or `"both"`.

| Column | Content |
|---|---|
| Step | Step number |
| Keyword | Keyword executed |
| Description | Step description |
| Status | PASS or FAIL |
| Detail | Return value or error message |
| Assertion | Assertion expression |
| Assertion Result | Assertion outcome |
| Retries | Number of retry attempts |
| Duration (s) | Time in seconds |
| Screenshot | File path to screenshot |
| Video Clip | File path to video clip |

### Configuration

```yaml
settings:
  report_file: "reports/my_report.html"
  report_format: "html"       # "html", "xlsx", or "both"
  screenshot_on_failure: "true"
```

---

## 16. Logging

### Console output

Always active. Shows timestamped step-by-step progress:

```
2024-12-15 10:23:15 | INFO    | STEP 1/12  OPEN_FILE          Open data file
2024-12-15 10:23:15 | INFO    |   → PASS  Opened data.xlsb
```

### File logging

Enable with:

```yaml
settings:
  log_file: "reports/run_log.txt"
```

### Debug mode

For verbose output (popup handler activity, COM calls, etc.):

```yaml
settings:
  debug: "true"
```

---

## 17. Security Considerations

### File access

The framework accesses files with the permissions of the user running it.
It does not elevate privileges.

### COM automation

COM runs Excel under the current user's identity. Excel Trust Center
settings apply. The framework does not bypass security — it clicks
through prompts programmatically, just as a user would.

### Passwords and credentials

If your config contains passwords (e.g., in `form_fill` rules), do NOT
commit the config to version control. Use environment variables or a
secrets manager, and reference them via `SET_VARIABLE`.

### Macro execution

`RUN_MACRO` executes VBA code. Only run macros from trusted sources.
The framework does not validate or sandbox macro code.

---

## 18. Performance Tuning

### Use hidden mode for production

```yaml
- keyword: OPEN_FILE
  params: ["file.xlsb", "false", "true"]
```

`visible=false` disables screen rendering, improving speed significantly.

### Minimize WAIT durations

Start with generous waits, then reduce until you find the minimum
that still works reliably.

### Convert XLSB first

For read-only operations, convert `.xlsb` to `.xlsx` and process with
openpyxl (faster than COM):

```yaml
- keyword: CONVERT_FILE
  params: ["data.xlsb", "data.xlsx"]
- keyword: OPEN_FILE
  params: ["data.xlsx"]
```

### Close files promptly

Each open COM workbook consumes memory. Close before opening the next.

### Reduce polling interval (recorder)

The default 0.5s poll interval is a balance of responsiveness and CPU.
For faster capture, modify `ExcelRecorder(poll_interval=0.3)`.

---

## 19. Limitations and Known Issues

| Limitation | Description | Workaround |
|---|---|---|
| Windows only | COM requires Windows | Use openpyxl mode on other OS (no .xlsb support) |
| One workbook at a time | KeywordEngine tracks a single active workbook | Close before opening another |
| No conditional logic | No IF/ELSE/LOOP keywords | Use multiple config files or write Python |
| No parallel steps | Steps execute sequentially | Design config for serial execution |
| Cell edit detection | Recorder detects edits on cell leave | Press Enter/Tab after each edit |
| DPI sensitivity | CLICK_AT coordinates vary with DPI | Use IMAGE_CLICK or set consistent DPI |
| COM hangs | Unsaved prompts can block quit | Always include save_prompt popup rule |
| Large files | Files >100MB may be slow via COM | Convert to .xlsx first, use openpyxl |

---

*For quick tasks, see [USER_GUIDE.md](USER_GUIDE.md)*  
*For architecture details, see [ARCHITECTURE.md](ARCHITECTURE.md)*  
*For troubleshooting, see [TROUBLESHOOTING.md](TROUBLESHOOTING.md)*
