# XL Automation — API Reference

> **Package:** `xl_automation`  
> **Version:** 1.0  
> **Last Updated:** 2026-02-19

---

## Table of Contents

1. [xl_automation (package)](#1-xl_automation-package)
2. [xl_automation.core](#2-xl_automationcore)
3. [xl_automation.popup_handler](#3-xl_automationpopup_handler)
4. [xl_automation.keyword_engine](#4-xl_automationkeyword_engine)
5. [xl_automation.recorder](#5-xl_automationrecorder)
6. [xl_automation.inspector](#6-xl_automationinspector)

---

## 1. xl_automation (package)

```python
from xl_automation import ExcelAutomation
from xl_automation import ExcelCOMAutomation
from xl_automation import ExcelBulkOperations
from xl_automation import ExcelReporter
from xl_automation import _HAS_WIN32COM      # bool
from xl_automation import _HAS_PYXLSB        # bool
from xl_automation import _HAS_POPUP_HANDLER  # bool
```

The `__init__.py` re-exports all public symbols from `core.py`.

---

## 2. xl_automation.core

### 2.1 ExcelAutomation

Main class for Excel file operations. Automatically selects the right engine
(openpyxl, xlrd, or COM) based on file extension.

```python
class ExcelAutomation(
    file_path: str,
    use_com: Optional[bool] = None,
    visible: bool = False,
    popup_rules: Optional[List[PopupRule]] = None,
)
```

| Parameter | Type | Default | Description |
|---|---|---|---|
| `file_path` | str | *required* | Path to Excel file |
| `use_com` | bool \| None | None | Force COM mode. `None` = auto-detect from extension |
| `visible` | bool | False | Show Excel window (COM mode only) |
| `popup_rules` | List | None | Popup handling rules (COM mode only) |

#### Methods

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `load_workbook()` | — | None | Load the workbook. Creates new if file doesn't exist (.xlsx). |
| `save_workbook(output_path=None)` | output_path: str \| None | None | Save. If `output_path` given, saves a copy. |
| `create_sheet(sheet_name)` | sheet_name: str | None | Create a new worksheet. |
| `select_sheet(sheet_name=None, sheet_index=0)` | sheet_name: str \| None, sheet_index: int | None | Set the active sheet by name or 0-based index. |
| `write_data(row, col, value, sheet_name=None)` | row: int, col: int, value: Any | None | Write to cell (1-based row/col). |
| `read_data(row, col, sheet_name=None)` | row: int, col: int | Any | Read cell value. |
| `write_row(row, data, start_col=1, sheet_name=None)` | row: int, data: List[Any] | None | Write list of values across a row. |
| `write_column(col, data, start_row=1, sheet_name=None)` | col: int, data: List[Any] | None | Write list of values down a column. |
| `read_range(start_row, start_col, end_row, end_col, sheet_name=None)` | 4 ints | List[List[Any]] | Read rectangular range. |
| `apply_style_xlsx(row, col, font_name='Arial', font_size=11, bold=False, bg_color=None, font_color='000000')` | ... | None | Apply cell formatting (.xlsx only). |
| `auto_size_columns()` | — | None | Auto-fit column widths to content. |
| `add_formula(row, col, formula, sheet_name=None)` | row, col, formula: str | None | Write an Excel formula (e.g., `"=SUM(A1:A10)"`). |
| `get_sheet_names()` | — | List[str] | Return all sheet names. |
| `delete_sheet(sheet_name)` | sheet_name: str | None | Remove a sheet. |
| `close()` | — | None | Close workbook and release resources. |

---

### 2.2 ExcelCOMAutomation

COM-based automation for `.xlsb`/`.xlsm` files. Requires `pywin32` and a
running Excel installation.

```python
class ExcelCOMAutomation(
    file_path: str,
    visible: bool = False,
    read_only: bool = False,
    popup_rules: Optional[List[PopupRule]] = None,
)
```

| Parameter | Type | Default | Description |
|---|---|---|---|
| `file_path` | str | *required* | Path to Excel file |
| `visible` | bool | False | Show Excel window |
| `read_only` | bool | False | Open in read-only mode |
| `popup_rules` | List | None | Popup rules for automatic handling |

#### Methods

All methods from `ExcelAutomation` are mirrored, plus:

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `add_popup_rule(rule)` | rule: PopupRule | None | Add a popup rule at runtime. |
| `run_macro(macro_name, *args)` | macro_name: str, \*args | Any | Execute a VBA macro by name. Returns macro result. |
| `close_workbook(save=False)` | save: bool | None | Close workbook. |
| `quit()` | — | None | Quit Excel process and stop popup handler. |
| `popup_handler` | — | PopupHandler | Property: access the PopupHandler instance. |

Supports context manager:

```python
with ExcelCOMAutomation("data.xlsb", visible=True) as com:
    com.load_workbook()
    com.run_macro("MyMacro")
```

---

### 2.3 ExcelBulkOperations

Static utility class for batch file operations. All methods are `@staticmethod`.

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `merge_excel_files(file_paths, output_path, sheet_name='Merged')` | List[str], str | None | Merge multiple files into one. |
| `split_excel_by_column(file_path, column_name, output_dir)` | str, str, str | None | Split file by unique values in a column. |
| `convert_xls_to_xlsx(xls_path, xlsx_path=None)` | str, str \| None | None | Convert .xls to .xlsx. |
| `convert_xlsb_to_xlsx(xlsb_path, xlsx_path=None)` | str, str \| None | None | Convert .xlsb to .xlsx via COM. |
| `excel_to_csv(excel_path, csv_path=None, sheet_name=None)` | str, str \| None | None | Export to CSV. |
| `find_and_replace(file_path, find_value, replace_value, output_path=None)` | str, Any, Any, str \| None | None | Find and replace across all cells. |
| `_read_any_excel(file_path, sheet_name=None)` | str | DataFrame | Read any format into a pandas DataFrame. |

---

### 2.4 ExcelReporter

Generate formatted Excel reports from DataFrames.

```python
class ExcelReporter(file_path: str)
```

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `create_report(data, title='Report', include_summary=True)` | DataFrame, str, bool | None | Create formatted report with header, data, and optional summary statistics. |
| `save_report()` | — | None | Save report to file. |

---

### 2.5 Standalone Functions

```python
def read_xlsb_with_pyxlsb(file_path: str, sheet_name: Optional[str] = None) -> pd.DataFrame
```

Lightweight `.xlsb` reader using `pyxlsb`. Does not require Excel or COM.
Returns a DataFrame.

---

## 3. xl_automation.popup_handler

### 3.1 Enums & Data Classes

#### ActionType (Enum)

```python
class ActionType(Enum):
    CLICK_BUTTON = "click_button"
    FILL_FIELD   = "fill_field"
    SELECT_COMBO = "select_combo"
    CHECK_BOX    = "check_box"
    UNCHECK_BOX  = "uncheck_box"
    SEND_KEYS    = "send_keys"
    CLOSE_WINDOW = "close_window"
    CUSTOM       = "custom"
    CLICK_AT     = "click_at"
    IMAGE_CLICK  = "image_click"
```

#### PopupAction (dataclass)

```python
@dataclass
class PopupAction:
    action_type: ActionType
    target_text: str = ""
    value: str = ""
    delay_before: float = 0.3
    x_offset: int = 0
    y_offset: int = 0
    image_path: str = ""
    custom_fn: Optional[Callable] = None
```

#### PopupRule (dataclass)

```python
@dataclass
class PopupRule:
    match_title: str             # regex pattern for window title
    match_text: str = ""         # regex for body text (optional)
    match_class: str = ""        # regex for window class (optional)
    actions: List[PopupAction] = field(default_factory=list)
    priority: int = 100          # lower = higher priority
    max_apply: int = -1          # -1 = unlimited
    name: str = ""               # for logging
```

---

### 3.2 Action Builders

Convenience functions that return `PopupAction` instances:

| Function | Parameters | Action Type | Description |
|---|---|---|---|
| `click_button(button_text, delay_before=0.3)` | str | CLICK_BUTTON | Click button by visible text. |
| `fill_field(field_label, value, delay_before=0.2)` | str, str | FILL_FIELD | Type into a text field. |
| `select_combo(combo_label, item_text)` | str, str | SELECT_COMBO | Select dropdown item. |
| `check_box(checkbox_label)` | str | CHECK_BOX | Check a checkbox. |
| `uncheck_box(checkbox_label)` | str | UNCHECK_BOX | Uncheck a checkbox. |
| `send_keys(keys, delay_before=0.2)` | str | SEND_KEYS | Raw keystrokes (e.g., `"{ENTER}"`). |
| `close_window(delay_before=0.1)` | — | CLOSE_WINDOW | Force-close the window. |
| `custom_action(fn, delay_before=0.1)` | Callable | CUSTOM | Run arbitrary code. |
| `click_at(x_offset, y_offset, delay_before=0.3)` | int, int | CLICK_AT | Click at dialog-relative coordinates. |
| `image_click(image_path, delay_before=0.5)` | str | IMAGE_CLICK | Locate and click by reference image. |

---

### 3.3 Pre-Built Rule Factories

| Function | Parameters | Default Priority | Description |
|---|---|---|---|
| `security_ok_rule(title_pattern='.*', priority=50, name='security_ok')` | | 50 | Click OK on security warnings. |
| `enable_editing_rule(priority=40, name='enable_editing')` | | 40 | Click "Enable Editing". |
| `update_links_rule(choice="Don't Update", priority=45, name='update_links')` | | 45 | Handle "Update Links?" dialog. |
| `readonly_edit_rule(priority=42, name='readonly_edit')` | | 42 | Click "Edit" on read-only prompt. |
| `save_prompt_rule(choice="Don't Save", priority=60, name='save_prompt')` | | 60 | Handle "Save changes?" dialog. |
| `form_fill_rule(title_pattern, field_values, submit_button='OK', priority=70, name='form_fill')` | str, Dict, str | 70 | Fill form and click submit. |
| `generic_click_rule(title_pattern, button_text, priority=80, name='')` | str, str | 80 | Click a specific button on matched dialog. |
| `catch_all_ok_rule(priority=999, name='catch_all_ok')` | | 999 | Last resort: click OK/Yes/Close. |

---

### 3.4 PopupHandler

Background thread that watches for popup windows and handles them.

```python
class PopupHandler(
    excel_pid: Optional[int] = None,
    poll_interval: float = 0.5,
    rules: Optional[List[PopupRule]] = None,
)
```

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `start()` | — | None | Launch the background watch thread. |
| `stop(timeout=5.0)` | timeout: float | None | Stop the thread and wait for it to join. |
| `add_rule(rule)` | PopupRule | None | Add a rule (re-sorts by priority). |
| `remove_rule(name)` | str | None | Remove a rule by name. |
| `clear_rules()` | — | None | Remove all rules. |
| `is_running` | — | bool | Property: thread is active. |
| `excel_pid` | — | int | Property: get/set the Excel process ID. |
| `handled_log` | — | List[dict] | List of handled popup records. |

---

### 3.5 Utility Functions

| Function | Parameters | Returns | Description |
|---|---|---|---|
| `snapshot_dialogs(pid=None)` | int \| None | List[dict] | Capture info about every visible popup. Each dict has `hwnd`, `title`, `class_name`, `controls`. |
| `print_dialog_snapshot(pid=None)` | int \| None | None | Pretty-print all visible dialogs to stdout. |
| `screenshot_dialog(hwnd, output_path)` | int, str | str \| None | Save a screenshot of one dialog window. |
| `screenshot_all_dialogs(pid=None, output_dir='debug_screenshots')` | int \| None, str | List[str] | Screenshot every visible dialog. Returns list of saved paths. |
| `generate_popup_rule_snippet(hwnd)` | int | str | Inspect a live dialog and return a YAML/Python snippet for handling it. |

---

## 4. xl_automation.keyword_engine

### 4.1 Config Loading Functions

```python
def load_config(path: str) -> dict
```

Auto-detect format and load. Returns:

```python
{
    "settings":    {"log_file": "...", "stop_on_failure": "true", ...},
    "steps":       [{"keyword": "OPEN_FILE", "params": [...], "description": "..."}, ...],
    "popup_rules": [{"rule_type": "security_ok", "title_pattern": ".*", ...}, ...],
}
```

| Function | Format | Description |
|---|---|---|
| `load_config(path)` | auto | Routes to YAML or Excel loader. |
| `load_config_yaml(path)` | .yaml/.yml | Load YAML with `yaml.safe_load()`. |
| `load_config_excel(path)` | .xlsx/.xls | Read sheets: settings, steps, popup_rules. |

---

### 4.2 KeywordEngine

```python
class KeywordEngine(
    config: dict,
    log_file: Optional[str] = None,
)
```

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `run()` | — | List[dict] | Execute all steps. Returns list of `{step, keyword, status, detail}`. |
| `cleanup()` | — | None | Close any open workbooks. |
| `print_keyword_reference()` | — (classmethod) | None | Print all 35 keywords with descriptions. |

#### Internal Methods (keyword implementations)

Each keyword `XYZ` is handled by method `_kw_xyz(params: List[str])`.

**File operations:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_open_file` | OPEN_FILE | file_path [, visible] [, use_com] |
| `_kw_save_file` | SAVE_FILE | [output_path] |
| `_kw_close_file` | CLOSE_FILE | — |
| `_kw_convert_file` | CONVERT_FILE | input_path, output_path |

**Sheet operations:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_select_sheet` | SELECT_SHEET | sheet_name \| sheet_index |
| `_kw_create_sheet` | CREATE_SHEET | sheet_name |
| `_kw_delete_sheet` | DELETE_SHEET | sheet_name |
| `_kw_list_sheets` | LIST_SHEETS | — |

**Cell operations:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_read_cell` | READ_CELL | row, col [, variable_name] |
| `_kw_write_cell` | WRITE_CELL | row, col, value |
| `_kw_read_range` | READ_RANGE | start_row, start_col, end_row, end_col [, variable] |
| `_kw_write_row` | WRITE_ROW | row, val1, val2, ... |
| `_kw_write_column` | WRITE_COLUMN | col, val1, val2, ... |
| `_kw_add_formula` | ADD_FORMULA | row, col, formula |
| `_kw_style_cell` | STYLE_CELL | row, col [, bold] [, bg_color] [, font_color] |
| `_kw_auto_size` | AUTO_SIZE | — |

**Bulk operations:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_merge_files` | MERGE_FILES | file1, file2, ..., output_path |
| `_kw_split_file` | SPLIT_FILE | file_path, column_name, output_dir |
| `_kw_find_replace` | FIND_REPLACE | file_path, find, replace [, output] |
| `_kw_to_csv` | TO_CSV | file_path [, csv_path] |
| `_kw_generate_report` | GENERATE_REPORT | source_file, output_file [, title] |

**Popup operations:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_popup_click` | POPUP_CLICK | button_text |
| `_kw_popup_fill` | POPUP_FILL | field_label, value |
| `_kw_popup_select` | POPUP_SELECT | combo_label, item |
| `_kw_popup_check` | POPUP_CHECK | checkbox_label |
| `_kw_popup_uncheck` | POPUP_UNCHECK | checkbox_label |
| `_kw_popup_send_keys` | POPUP_SEND_KEYS | keys |

**Fallback / Debug:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_click_at` | CLICK_AT | x_offset, y_offset [, title_pattern] |
| `_kw_image_click` | IMAGE_CLICK | image_path [, title_pattern] |
| `_kw_wait_popup` | WAIT_POPUP | title_pattern [, timeout_secs] |
| `_kw_screenshot` | SCREENSHOT | [output_dir] |
| `_kw_inspect_popup` | INSPECT_POPUP | — |

**Control flow:**

| Method | Keyword | Params |
|---|---|---|
| `_kw_set_variable` | SET_VARIABLE | name, value |
| `_kw_log` | LOG | message |
| `_kw_wait` | WAIT | seconds |
| `_kw_run_macro` | RUN_MACRO | macro_name [, arg1, arg2, ...] |

---

## 5. xl_automation.recorder

### 5.1 RecordedStep

```python
class RecordedStep:
    keyword: str
    params: List[str]
    description: str
    timestamp: float

    def to_dict() -> dict
```

### 5.2 ExcelSnapshot

```python
class ExcelSnapshot:
    workbook: str       # workbook name
    sheet: str          # active sheet name
    cell: str           # selected cell address
    value: Any          # cell value
    formula: str        # formula bar content

    def copy() -> ExcelSnapshot
```

### 5.3 ExcelStateTracker

Polls Excel COM application state to detect high-level changes.

```python
class ExcelStateTracker(app, on_step_callback: Callable)
```

| Method | Returns | Description |
|---|---|---|
| `take_snapshot()` | ExcelSnapshot \| None | Capture current Excel state via COM. |
| `detect_changes(snap)` | None | Compare to previous snapshot, fire callbacks for OPEN_FILE, SELECT_SHEET, CREATE_SHEET, WRITE_CELL, ADD_FORMULA. |

### 5.4 PopupTracker

Captures mouse clicks and keyboard events on popup dialogs.

```python
class PopupTracker(
    excel_pid: int,
    on_step_callback: Callable,
    screenshot_dir: str = "debug_screenshots",
)
```

| Method | Description |
|---|---|
| `on_click(x, y, button, pressed)` | Mouse event handler. Identifies dialog controls at click point. |
| `on_key(key)` | Keyboard event handler. Captures typing in dialogs. |

Identification strategy:
1. Try `win32gui.GetWindowText()` for button label → POPUP_CLICK
2. Try pywinauto UIA for automation_id / Name → POPUP_CLICK
3. Fall back to coordinates → CLICK_AT
4. Auto-screenshot unidentifiable controls to `screenshot_dir/`

### 5.5 HotkeyListener

```python
class HotkeyListener(stop_callback: Callable, debug_callback: Callable = None)
```

| Hotkey | Action |
|---|---|
| `Ctrl+Shift+Q` | Stop recording |
| `Ctrl+Shift+D` | Debug snapshot (enumerate + screenshot all dialogs) |

### 5.6 ExcelRecorder

Main orchestrator for recording user interactions.

```python
class ExcelRecorder(poll_interval: float = 0.5)
```

| Method | Parameters | Returns | Description |
|---|---|---|---|
| `start(file_path=None, visible=True)` | str \| None, bool | None | Start recording. Opens Excel (optionally a file). Blocks until Ctrl+Shift+Q. |
| `stop()` | — | None | Programmatically stop recording. |
| `steps` | — | List[RecordedStep] | Property: all recorded steps. |
| `export_yaml(output_path)` | str | str | Export steps as YAML config file. |
| `export_excel(output_path)` | str | str | Export steps as Excel config file (3 sheets). |
| `export(output_path)` | str | str | Auto-detect format from extension and export. |

### 5.7 Entry Point

```python
def run_recorder(output_path: str, file_path: Optional[str] = None) -> None
```

CLI entry point. Creates `ExcelRecorder`, starts recording, exports on stop.

---

## 6. xl_automation.inspector

Standalone dialog inspection utilities. No classes — all functions.

| Function | Parameters | Returns | Description |
|---|---|---|---|
| `find_excel_pid()` | — | int \| None | Find PID of running Excel process. |
| `find_all_dialogs(pid=None)` | int \| None | List[dict] | Enumerate all visible dialogs. Each dict contains `title`, `class_name`, `rect`, `controls[]` with `type`, `text`, `auto_id`, `rect`, `offsets`. |
| `print_dialog_details(dialog)` | dict | None | Pretty-print one dialog's controls. Marks UNIDENTIFIABLE controls. |
| `generate_yaml_rules(dialog)` | dict | str | Generate multi-layer YAML popup_rules snippet for the dialog. |
| `take_screenshot(dialog, output_dir='debug_screenshots')` | dict, str | str \| None | Save PNG screenshot of one dialog. |
| `run_inspector(pid=None, do_screenshot=False, watch=False)` | int \| None, bool, bool | None | Main inspection logic. Supports one-shot, continuous (`watch`), and screenshot modes. |
| `main()` | — | None | CLI entry point with argument parsing. |

### Dialog dict structure

```python
{
    "hwnd": 12345,
    "title": "Microsoft Excel",
    "class_name": "#32770",
    "rect": (100, 200, 500, 400),
    "controls": [
        {
            "type": "Button",
            "text": "OK",
            "auto_id": "btn_ok",
            "rect": (150, 350, 230, 380),
            "x_offset": 90,   # relative to dialog
            "y_offset": 165,
        },
        ...
    ]
}
```

---

*End of API Reference*
