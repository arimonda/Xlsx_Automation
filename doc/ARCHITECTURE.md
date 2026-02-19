# XL Automation — Architecture Document

> **Version:** 1.0  
> **Last Updated:** 2026-02-19  
> **Package:** `xl_automation`

---

## Table of Contents

1. [System Overview](#1-system-overview)
2. [Project Structure](#2-project-structure)
3. [Component Diagram](#3-component-diagram)
4. [Module Dependency Map](#4-module-dependency-map)
5. [Class Architecture](#5-class-architecture)
6. [Data Flow Diagrams](#6-data-flow-diagrams)
7. [Keyword Engine Pipeline](#7-keyword-engine-pipeline)
8. [Popup Handling Architecture](#8-popup-handling-architecture)
9. [Recorder Architecture](#9-recorder-architecture)
10. [External Dependencies](#10-external-dependencies)
11. [Configuration Schema](#11-configuration-schema)
12. [State Management](#12-state-management)
13. [Threading Model](#13-threading-model)
14. [Entry Points](#14-entry-points)

---

## 1. System Overview

XL Automation is a Python framework for automating Microsoft Excel business
applications. It supports `.xlsx`, `.xls`, `.xlsb`, and `.xlsm` file formats
through a layered architecture that provides three modes of operation:

| Mode | Target User | How It Works |
|---|---|---|
| **Python API** | Developers | Import `xl_automation` and call methods |
| **Keyword-Driven** | Non-coders | Write YAML/Excel configs with keywords |
| **Record & Replay** | Anyone | Record actions in Excel, replay later |

### Design Principles

- **Dual engine**: openpyxl for `.xlsx`/`.xls`, COM automation for `.xlsb`/`.xlsm`
- **Background popup handling**: Daemon thread auto-dismisses dialogs
- **4-layer fallback**: Text → UIA → Coordinates → Image matching
- **Config-driven**: No coding required for most automation tasks
- **Extensible**: New keywords can be added by defining one `_kw_*` method

---

## 2. Project Structure

```
Xlsx_Automation/
│
├── main.py                          ← Entry point: interactive menu
├── run_keywords.py                  ← Entry point: CLI keyword runner
├── requirements.txt                 ← Python dependencies
├── README.md
├── .gitignore
│
├── xl_automation/                    ← Core library package
│   ├── __init__.py                  ← Public API re-exports
│   ├── core.py                      ← ExcelAutomation, BulkOps, Reporter
│   ├── popup_handler.py             ← PopupHandler, rules, actions
│   ├── keyword_engine.py            ← KeywordEngine, config loaders
│   ├── recorder.py                  ← ExcelRecorder, state/popup trackers
│   └── inspector.py                 ← Dialog inspector utilities
│
├── examples/                         ← Example scripts
│   ├── basic_operations.py
│   ├── bulk_operations.py
│   ├── reporting.py
│   ├── popup_handling.py
│   └── quick_start.py
│
├── tools/                            ← Utility scripts
│   ├── setup_environment.py         ← Dependency installer/verifier
│   └── create_template_config.py    ← Generates sample configs
│
├── doc/                              ← Architecture & API docs
│   ├── ARCHITECTURE.md              ← This file
│   └── API_REFERENCE.md             ← Full API reference
│
├── templates/                        ← Config templates
├── learning/                         ← Tutorials & guided examples
├── input/                            ← User input files
├── output/                           ← Generated output
└── reports/                          ← Execution reports
```

---

## 3. Component Diagram

```
┌─────────────────────────────────────────────────────────────────────┐
│                        USER INTERFACE LAYER                         │
│                                                                     │
│  ┌──────────────┐   ┌──────────────────┐   ┌───────────────────┐   │
│  │   main.py    │   │ run_keywords.py  │   │  Python import    │   │
│  │ (Menu CLI)   │   │ (Keyword CLI)    │   │  from xl_auto...  │   │
│  └──────┬───────┘   └───────┬──────────┘   └────────┬──────────┘   │
└─────────┼───────────────────┼────────────────────────┼──────────────┘
          │                   │                        │
          ▼                   ▼                        ▼
┌─────────────────────────────────────────────────────────────────────┐
│                       xl_automation PACKAGE                         │
│                                                                     │
│  ┌─────────────────────────────────────────────────────────────┐   │
│  │                    __init__.py                               │   │
│  │  Re-exports: ExcelAutomation, ExcelCOMAutomation,           │   │
│  │  ExcelBulkOperations, ExcelReporter, feature flags          │   │
│  └──────────────────────────┬──────────────────────────────────┘   │
│                              │                                      │
│  ┌──────────────┐  ┌────────┴─────────┐  ┌────────────────────┐   │
│  │ keyword_     │  │     core.py      │  │  popup_handler.py  │   │
│  │ engine.py    │──│                  │──│                    │   │
│  │              │  │ ExcelAutomation  │  │ PopupHandler       │   │
│  │ KeywordEngine│  │ ExcelCOMAutomat. │  │ PopupRule          │   │
│  │ load_config  │  │ ExcelBulkOps     │  │ PopupAction        │   │
│  │111 keywords  │  │ ExcelReporter    │  │ ActionType         │   │
│  └──────┬───────┘  └──────────────────┘  └────────────────────┘   │
│         │                                                           │
│  ┌──────┴───────┐  ┌──────────────────┐                            │
│  │ recorder.py  │  │  inspector.py    │                            │
│  │              │  │                  │                            │
│  │ ExcelRecorder│  │ find_all_dialogs │                            │
│  │ StateTracker │  │ generate_rules   │                            │
│  │ PopupTracker │  │ take_screenshot  │                            │
│  └──────────────┘  └──────────────────┘                            │
└─────────────────────────────────────────────────────────────────────┘
          │                   │                        │
          ▼                   ▼                        ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     EXTERNAL LIBRARIES                              │
│                                                                     │
│  openpyxl   xlrd/xlwt   pandas   pywin32    pywinauto             │
│  (.xlsx)    (.xls)      (I/O)    (COM)      (UI Auto)             │
│                                                                     │
│  pyxlsb    pyyaml       Pillow   opencv     ctypes                 │
│  (.xlsb)   (config)     (image)  (match)    (low-level)           │
└─────────────────────────────────────────────────────────────────────┘
          │
          ▼
┌─────────────────────────────────────────────────────────────────────┐
│                     MICROSOFT EXCEL                                 │
│                                                                     │
│  COM Automation (win32com.client)   │   File System (.xlsx/.xlsb)  │
└─────────────────────────────────────────────────────────────────────┘
```

---

## 4. Module Dependency Map

```
                  ┌───────────────┐
                  │  __init__.py  │
                  └───────┬───────┘
                          │ imports
                          ▼
                  ┌───────────────┐
           ┌──────│    core.py    │
           │      └───────┬───────┘
           │              │ conditional import
           │              ▼
           │      ┌──────────────────┐
           │      │ popup_handler.py │◄──────────────────────┐
           │      └──────────────────┘                       │
           │                                                 │
           │      ┌──────────────────┐                       │
           ├──────│keyword_engine.py │───────────────────────┤
           │      └──────────────────┘                       │
           │                                                 │
           │      ┌──────────────────┐                       │
           │      │   recorder.py    │───────────────────────┘
           │      └──────────────────┘
           │
           │      ┌──────────────────┐
           │      │  inspector.py    │  (standalone — no internal imports)
           │      └──────────────────┘
           │
           │
    ┌──────┴────────────────────────────────────┐
    │           ENTRY POINTS                     │
    │                                            │
    │  main.py ──────► xl_automation             │
    │                  xl_automation.keyword_eng. │
    │                  xl_automation.recorder     │
    │                                            │
    │  run_keywords.py ► xl_automation.keyword_e. │
    │                    xl_automation.recorder   │
    │                    xl_automation.inspector  │
    │                    tools.create_template    │
    └────────────────────────────────────────────┘
```

### Import Details

| Source Module | Imports From | Symbols |
|---|---|---|
| `__init__` | `.core` | ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter, _HAS_WIN32COM, _HAS_PYXLSB, _HAS_POPUP_HANDLER |
| `core` | `.popup_handler` | PopupHandler, PopupRule *(conditional)* |
| `keyword_engine` | `.core` | ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter, _HAS_WIN32COM, _HAS_POPUP_HANDLER |
| `keyword_engine` | `.popup_handler` | PopupRule, PopupAction, ActionType, all action builders, all rule factories |
| `recorder` | `.popup_handler` | snapshot_dialogs, print_dialog_snapshot, screenshot_all_dialogs, generate_popup_rule_snippet |
| `inspector` | *(none)* | Uses win32gui, pywinauto directly |
| `main.py` | `xl_automation` | ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter, flags |
| `main.py` | `xl_automation.keyword_engine` | KeywordEngine, load_config |
| `main.py` | `xl_automation.recorder` | run_recorder |
| `run_keywords.py` | `xl_automation.keyword_engine` | KeywordEngine, load_config |
| `run_keywords.py` | `xl_automation.recorder` | run_recorder |
| `run_keywords.py` | `xl_automation.inspector` | run_inspector, find_excel_pid |
| `run_keywords.py` | `tools` | create_template_config |

---

## 5. Class Architecture

### 5.1 Core Classes (`core.py`)

```
┌──────────────────────────────────────────────────────┐
│                  ExcelAutomation                      │
│──────────────────────────────────────────────────────│
│ - file_path: str                                     │
│ - _workbook: openpyxl.Workbook | xlrd.Book | None    │
│ - _active_sheet: Sheet | None                        │
│ - _com: ExcelCOMAutomation | None                    │
│ - _file_ext: str                                     │
│──────────────────────────────────────────────────────│
│ + load_workbook()                                    │
│ + save_workbook(output_path?)                        │
│ + create_sheet(name)                                 │
│ + select_sheet(name?, index?)                        │
│ + write_data(row, col, value)                        │
│ + read_data(row, col) → Any                          │
│ + write_row(row, data[])                             │
│ + write_column(col, data[])                          │
│ + read_range(sr, sc, er, ec) → List[List]            │
│ + apply_style_xlsx(row, col, bold?, bg?, font?)      │
│ + auto_size_columns()                                │
│ + add_formula(row, col, formula)                     │
│ + get_sheet_names() → List[str]                      │
│ + delete_sheet(name)                                 │
│ + close()                                            │
└────────────────────────┬─────────────────────────────┘
                         │ delegates to (for .xlsb/.xlsm)
                         ▼
┌──────────────────────────────────────────────────────┐
│              ExcelCOMAutomation                       │
│──────────────────────────────────────────────────────│
│ - _app: win32com.client.Dispatch("Excel.Application")│
│ - _workbook: COM Workbook object                     │
│ - _active_sheet: COM Worksheet object                │
│ - _popup_handler: PopupHandler | None                │
│ - _popup_rules: List[PopupRule]                      │
│ - _excel_pid: int                                    │
│──────────────────────────────────────────────────────│
│ + load_workbook()                                    │
│ + save_workbook(output_path?)                        │
│ + select_sheet() / create_sheet() / delete_sheet()   │
│ + read_data() / write_data() / read_range()          │
│ + write_row() / write_column() / add_formula()       │
│ + apply_style_com(row, col, ...)                     │
│ + auto_size_columns()                                │
│ + add_popup_rule(rule)                               │
│ + run_macro(name, *args) → Any                       │
│ + close_workbook(save?) / quit()                     │
│ + popup_handler → PopupHandler                       │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│            ExcelBulkOperations  «static»             │
│──────────────────────────────────────────────────────│
│ + merge_excel_files(files[], output)                 │
│ + split_excel_by_column(file, column, output_dir)    │
│ + convert_xls_to_xlsx(src, dst?)                     │
│ + convert_xlsb_to_xlsx(src, dst?)                    │
│ + excel_to_csv(src, dst?)                            │
│ + find_and_replace(file, find, replace, output?)     │
│ - _read_any_excel(path, sheet?) → DataFrame          │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│                  ExcelReporter                        │
│──────────────────────────────────────────────────────│
│ - _workbook: openpyxl.Workbook                       │
│ - _file_path: str                                    │
│──────────────────────────────────────────────────────│
│ + create_report(data: DataFrame, title, summary?)    │
│ + save_report()                                      │
└──────────────────────────────────────────────────────┘
```

### 5.2 Popup Handling Classes (`popup_handler.py`)

```
┌─────────────────────────────┐   ┌─────────────────────────────┐
│    ActionType  «enum»       │   │   PopupAction  «dataclass»  │
│─────────────────────────────│   │─────────────────────────────│
│ CLICK_BUTTON                │   │ action_type: ActionType     │
│ FILL_FIELD                  │   │ target_text: str            │
│ SELECT_COMBO                │   │ value: str                  │
│ CHECK_BOX                   │   │ delay_before: float         │
│ UNCHECK_BOX                 │   │ x_offset: int               │
│ SEND_KEYS                   │   │ y_offset: int               │
│ CLOSE_WINDOW                │   │ image_path: str             │
│ CUSTOM                      │   │ custom_fn: Callable         │
│ CLICK_AT                    │   └─────────────────────────────┘
│ IMAGE_CLICK                 │
└─────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│              PopupRule  «dataclass»                   │
│──────────────────────────────────────────────────────│
│ match_title: str            (regex pattern)           │
│ match_text: str             (optional body text)      │
│ match_class: str            (optional window class)   │
│ actions: List[PopupAction]  (steps to execute)        │
│ priority: int               (lower = first)           │
│ max_apply: int              (-1 = unlimited)          │
│ name: str                   (for logging)             │
│ _apply_count: int           (internal counter)        │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│                  PopupHandler                         │
│──────────────────────────────────────────────────────│
│ - _excel_pid: int | None                             │
│ - _poll_interval: float                              │
│ - _rules: List[PopupRule]  (sorted by priority)      │
│ - _thread: Thread | None                             │
│ - _stop_event: Event                                 │
│ - _handled_hwnds: Set[int]                           │
│ - handled_log: List[dict]                            │
│──────────────────────────────────────────────────────│
│ + start()                                            │
│ + stop(timeout?)                                     │
│ + add_rule(rule)                                     │
│ + remove_rule(name)                                  │
│ + clear_rules()                                      │
│ + is_running → bool                                  │
│ + excel_pid → int                                    │
│ - _watch_loop()            [thread target]           │
│ - _find_popup_windows() → List[int]                  │
│ - _match_rule(hwnd) → PopupRule | None               │
│ - _execute_rule(hwnd, rule)                          │
│ - _do_action(hwnd, action: PopupAction)              │
│ - _act_click_button(hwnd, text)                      │
│ - _act_fill_field(hwnd, label, value)                │
│ - _act_select_combo(hwnd, label, item)               │
│ - _act_click_at(hwnd, x_off, y_off)                 │
│ - _act_image_click(hwnd, image_path)                 │
└──────────────────────────────────────────────────────┘
```

### 5.3 Keyword Engine (`keyword_engine.py`)

```
┌──────────────────────────────────────────────────────┐
│                  KeywordEngine                        │
│──────────────────────────────────────────────────────│
│ - config: dict                                       │
│ - settings: dict                                     │
│ - steps: List[dict]                                  │
│ - logger: Logger                                     │
│ - _excel: ExcelAutomation | None                     │
│ - _com: ExcelCOMAutomation | None                    │
│ - _variables: Dict[str, Any]                         │
│ - _results: List[dict]                               │
│ - _popup_rules: List[PopupRule]                      │
│──────────────────────────────────────────────────────│
│ + run() → List[dict]                                 │
│ + cleanup()                                          │
│ + print_keyword_reference()  «classmethod»           │
│ - _resolve(value) → str         [${var} substitution]│
│ - _dispatch(keyword, params)                         │
│ - _write_report()               [to Excel]           │
│ - _auto_type(val) → Any                              │
│ - _find_popup_hwnd(pattern) → int | None             │
│──────────────────────────────────────────────────────│
│  35 keyword methods:                                 │
│   _kw_open_file      _kw_save_file     _kw_close_f. │
│   _kw_convert_file   _kw_select_sheet  _kw_create_s │
│   _kw_delete_sheet   _kw_list_sheets   _kw_read_cell│
│   _kw_write_cell     _kw_read_range    _kw_write_row│
│   _kw_write_column   _kw_add_formula   _kw_style_c. │
│   _kw_auto_size      _kw_merge_files   _kw_split_f. │
│   _kw_find_replace   _kw_to_csv        _kw_gen_rep. │
│   _kw_popup_click    _kw_popup_fill    _kw_popup_s. │
│   _kw_popup_check    _kw_popup_uncheck _kw_popup_sk │
│   _kw_click_at       _kw_image_click   _kw_wait_pop │
│   _kw_screenshot     _kw_inspect_popup               │
│   _kw_set_variable   _kw_log           _kw_wait     │
│   _kw_run_macro                                      │
└──────────────────────────────────────────────────────┘
```

### 5.4 Recorder Classes (`recorder.py`)

```
┌──────────────────┐  ┌────────────────────┐  ┌──────────────────┐
│  RecordedStep    │  │  ExcelSnapshot     │  │  HotkeyListener  │
│──────────────────│  │────────────────────│  │──────────────────│
│ keyword: str     │  │ workbook: str      │  │ stop_cb: Callable│
│ params: List[str]│  │ sheet: str         │  │ debug_cb: Callab.│
│ description: str │  │ cell: str          │  │ _pressed: set    │
│ timestamp: float │  │ value: Any         │  │──────────────────│
│──────────────────│  │ formula: str       │  │ on_press(key)    │
│ to_dict() → dict │  │────────────────────│  │ on_release(key)  │
└──────────────────┘  │ copy() → Snapshot  │  └──────────────────┘
                      └────────────────────┘

┌──────────────────────────────────────────────────────┐
│              ExcelStateTracker                        │
│──────────────────────────────────────────────────────│
│ - _app: COM Excel Application                        │
│ - _on_step: Callable                                 │
│ - _prev_snap: ExcelSnapshot | None                   │
│──────────────────────────────────────────────────────│
│ + take_snapshot() → ExcelSnapshot | None             │
│ + detect_changes(snap)                               │
│   → emits OPEN_FILE, SELECT_SHEET, CREATE_SHEET,     │
│     WRITE_CELL, ADD_FORMULA steps                    │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│      UIAPopupTracker (7 Layers — VDI/VM Safe)       │
│──────────────────────────────────────────────────────│
│ ZERO: keyboard key polling, SendMessage, SendInput,  │
│       SetWindowsHookEx, pynput, global hooks         │
│ Mouse-button (VK_LBUTTON) polling is PID-scoped     │
│──────────────────────────────────────────────────────│
│ Layer 1 — UIA Control state diff:                    │
│   pywinauto UIA snapshots → compare to previous      │
│   → POPUP_CLICK, POPUP_FILL, POPUP_SELECT,           │
│     POPUP_CHECK/UNCHECK, POPUP_RADIO_SELECT,         │
│     POPUP_LIST_SELECT, POPUP_TAB_SELECT              │
│   Handles: Button, CheckBox, RadioButton, Edit,      │
│   ComboBox, ListBox, TabControl, Spinner,            │
│   ProgressBar, ScrollBar, TreeView, ListView         │
│                                                      │
│ Layer 2 — Mouse-click detection (VK_LBUTTON only):   │
│   GetAsyncKeyState(VK_LBUTTON) + GetCursorPos +      │
│   WindowFromPoint → POPUP_CLICK (non-closing btns),  │
│   UIA name fallback, CLICK_AT coordinate fallback,   │
│   auto-screenshot for unidentifiable controls        │
│                                                      │
│ Layer 3 — UIA focused element tracking:              │
│   pywinauto UIAElementInfo (accessibility API)       │
│   Focus change → flush Edit text → POPUP_FILL        │
│                                                      │
│ Layer 4 — Dialog-close keystroke inference:           │
│   Detects dialog closures → infers Enter/Esc →       │
│   POPUP_SEND_KEYS (effect-based, NO key polling)     │
│                                                      │
│ Layer 5 — Context menu detection:                    │
│   Enumerate #32768 popup menus → log menu items      │
│                                                      │
│ Layer 6 — Security info-bar detection:               │
│   UIA scan for "Enable Editing/Content" → POPUP_CLICK│
│                                                      │
│ Layer 7 — Progress dialog detection:                 │
│   Title-based matching → WAIT on completion          │
│                                                      │
│ Security self-check: verify_security_compliance()    │
│ Audit log: reports/recorder_audit.log                │
│ Compatible: VDI, VM, RDP, Citrix, CrowdStrike,      │
│   SentinelOne, Carbon Black, Defender ATP            │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│         ExcelStateTracker (Enhanced — 30 actions)    │
│──────────────────────────────────────────────────────│
│ Tracks via COM polling (every 0.5s):                 │
│  - Cell edits → WRITE_CELL, ADD_FORMULA              │
│  - Sheet ops → SELECT_SHEET, CREATE_SHEET,           │
│    DELETE_SHEET, RENAME_SHEET, HIDE/UNHIDE_SHEET     │
│  - File ops → OPEN_FILE, SWITCH_WORKBOOK,            │
│    SAVE_FILE, CLOSE_FILE                             │
│  - Range selection → SELECT_RANGE                    │
│  - Formatting → STYLE_CELL (bold, italic, color,     │
│    font, size, number format, alignment, border, wrap)│
│  - AutoFilter toggle → AUTOFILTER                    │
│  - Freeze panes → FREEZE_PANES                       │
│  - Zoom → SET_ZOOM                                   │
│  - Row/col ops → INSERT/DELETE_ROW/COLUMN            │
│  - Cell merge → MERGE/UNMERGE_CELLS                  │
│  - Protection → PROTECT/UNPROTECT_SHEET/WORKBOOK     │
│  - Comments → ADD/DELETE_COMMENT                     │
│  - Hyperlinks → ADD_HYPERLINK                        │
│  - Named ranges → NAMED_RANGE, DELETE_NAMED_RANGE   │
└──────────────────────────────────────────────────────┘

┌──────────────────────────────────────────────────────┐
│                ExcelRecorder                          │
│──────────────────────────────────────────────────────│
│ - _poll_interval: float                              │
│ - _steps: List[RecordedStep]                         │
│ - _app: COM Excel Application                        │
│ - _state_tracker: ExcelStateTracker                  │
│ - _popup_tracker: UIAPopupTracker                    │
│ - _hotkey_listener: SafeHotkeyListener               │
│ - _audit: AuditLog                                   │
│ - _stop_event: Event                                 │
│──────────────────────────────────────────────────────│
│ + start(file_path?, visible?)                        │
│ + stop()                                             │
│ + steps → List[RecordedStep]                         │
│ + export_yaml(path) → str                            │
│ + export_excel(path) → str                           │
│ + export(path) → str                                 │
│ - _on_step(step)             [callback + dedup 2s]   │
│ - _signal_stop()             [Ctrl+Shift+Q]          │
│ - _debug_snapshot()          [Ctrl+Shift+D]          │
│ - _clean_steps()             [dedup before export]   │
└──────────────────────────────────────────────────────┘
```

---

## 6. Data Flow Diagrams

### 6.1 Keyword-Driven Execution

```
 ┌─────────────┐     ┌──────────────┐     ┌──────────────────┐
 │ config.yaml │     │ config.xlsx  │     │  run_keywords.py │
 │ or          │────▶│ (DataFrame)  │────▶│  CLI parser      │
 │ config.xlsx │     │              │     │                  │
 └─────────────┘     └──────────────┘     └────────┬─────────┘
                                                    │
                                          load_config(path)
                                                    │
                                                    ▼
                                          ┌──────────────────┐
                                          │  Config dict:     │
                                          │  {                │
                                          │   settings: {},   │
                                          │   steps: [...],   │
                                          │   popup_rules: [] │
                                          │  }                │
                                          └────────┬─────────┘
                                                   │
                                         KeywordEngine(config)
                                                   │
                                                   ▼
                     ┌──────────────────────────────────────────┐
                     │           KeywordEngine.run()             │
                     │                                          │
                     │  for each step:                          │
                     │    1. Resolve ${variables}                │
                     │    2. _dispatch(keyword, params)          │
                     │    3. Record PASS/FAIL result             │
                     │                                          │
                     │  ┌──────────────────────────────────┐    │
                     │  │  _kw_open_file()                 │    │
                     │  │    → ExcelAutomation(path)       │    │
                     │  │    → load_workbook()              │    │
                     │  │    → starts PopupHandler thread   │    │
                     │  └──────────────────────────────────┘    │
                     │  ┌──────────────────────────────────┐    │
                     │  │  _kw_write_cell()                │    │
                     │  │    → excel.write_data(r, c, val) │    │
                     │  └──────────────────────────────────┘    │
                     │  ┌──────────────────────────────────┐    │
                     │  │  _kw_run_macro()                 │    │
                     │  │    → com.run_macro(name, *args)  │    │
                     │  └──────────────────────────────────┘    │
                     │           ... 35 keywords ...            │
                     └────────────────────┬─────────────────────┘
                                          │
                                          ▼
                              ┌────────────────────┐
                              │  Execution Report   │
                              │  reports/run_*.xlsx  │
                              │                    │
                              │  Step | Keyword    │
                              │  Status | Detail   │
                              └────────────────────┘
```

### 6.2 Record & Replay

```
  RECORD PHASE                                    REPLAY PHASE
  ────────────                                    ────────────

  ┌──────────────────┐                            ┌──────────────┐
  │ User works in    │                            │ recorded.yaml│
  │ Excel normally   │                            │ or .xlsx     │
  └────────┬─────────┘                            └──────┬───────┘
           │                                              │
     ┌─────┴──────┐                                       │
     │            │                               load_config()
     ▼            ▼                                       │
┌─────────┐ ┌──────────────┐                              ▼
│ Excel   │ │ UI Automation│                          ┌──────────────┐
│ COM     │ │ Polling      │                          │KeywordEngine │
│ State   │ │ (pywinauto)  │                          │   .run()     │
│ Polling │ │ RegisterHotKey │                         └──────────────┘
└────┬────┘ └────┬─────┘                                  │
     │           │                                        ▼
     ▼           ▼                                ┌──────────────┐
┌─────────┐ ┌──────────┐                          │ Excel actions│
│ State   │ │ Popup    │                          │ replayed     │
│ Tracker │ │ Tracker  │                          │ automatically│
└────┬────┘ └────┬─────┘                          └──────────────┘
     │           │
     └─────┬─────┘
           │
     RecordedStep[]
           │
           ▼
  ┌──────────────────┐
  │  ExcelRecorder   │
  │  export_yaml()   │
  │  export_excel()  │
  └────────┬─────────┘
           │
           ▼
  ┌──────────────────┐
  │ recorded.yaml    │───────────────────▶  (used in Replay Phase)
  │ or .xlsx         │
  └──────────────────┘
```

### 6.3 File Format Routing

```
                    ┌───────────────────┐
                    │   file_path       │
                    │   (user input)    │
                    └─────────┬─────────┘
                              │
                   ┌──────────┴──────────┐
                   │  ExcelAutomation    │
                   │  __init__()         │
                   │  checks extension   │
                   └──────────┬──────────┘
                              │
            ┌─────────────────┼─────────────────┐
            │                 │                 │
       .xlsx / .xlsm      .xls             .xlsb / .xlsm
       (openpyxl)        (xlrd/xlwt)       (COM required)
            │                 │                 │
            ▼                 ▼                 ▼
     ┌────────────┐   ┌────────────┐   ┌──────────────────┐
     │  openpyxl  │   │   xlrd     │   │ ExcelCOMAutomat. │
     │  Workbook  │   │   Book     │   │  win32com.client │
     │            │   │            │   │  + PopupHandler  │
     └────────────┘   └────────────┘   └──────────────────┘
```

---

## 7. Keyword Engine Pipeline

### 7.1 Config Loading

```
load_config(path)
  │
  ├── .yaml/.yml ──▶ load_config_yaml() ──▶ yaml.safe_load()
  │
  └── .xlsx/.xls ──▶ load_config_excel()
                       ├── Sheet "settings" → config["settings"]
                       ├── Sheet "steps"    → config["steps"]
                       └── Sheet "popup_rules" → config["popup_rules"]
```

### 7.2 Keyword Dispatch

Every keyword maps to a method via naming convention:

```
Keyword "WRITE_CELL" → method "_kw_write_cell"
Keyword "RUN_MACRO"  → method "_kw_run_macro"
```

The `_dispatch()` method uses `getattr(self, f"_kw_{keyword.lower()}")` for
dynamic dispatch. Adding a new keyword requires only adding one `_kw_*` method.

### 7.3 Variable Resolution

Steps can reference variables with `${name}`:

```yaml
steps:
  - keyword: READ_CELL
    params: [1, 1, "cell_value"]     # stores in ${cell_value}
  - keyword: LOG
    params: ["Value is: ${cell_value}"]
```

`_resolve()` replaces `${name}` with the stored value before execution.

### 7.4 Complete Keyword Catalog (35 keywords)

| # | Keyword | Category | Description |
|---|---|---|---|
| 1 | `OPEN_FILE` | File | Open Excel file (openpyxl or COM) |
| 2 | `SAVE_FILE` | File | Save workbook |
| 3 | `CLOSE_FILE` | File | Close workbook and release resources |
| 4 | `CONVERT_FILE` | File | Convert between formats |
| 5 | `SELECT_SHEET` | Sheet | Select sheet by name or index |
| 6 | `CREATE_SHEET` | Sheet | Create a new sheet |
| 7 | `DELETE_SHEET` | Sheet | Delete a sheet |
| 8 | `LIST_SHEETS` | Sheet | Print all sheet names |
| 9 | `READ_CELL` | Cell | Read value, optionally store in variable |
| 10 | `WRITE_CELL` | Cell | Write value to cell |
| 11 | `READ_RANGE` | Cell | Read rectangular range |
| 12 | `WRITE_ROW` | Cell | Write a row of values |
| 13 | `WRITE_COLUMN` | Cell | Write a column of values |
| 14 | `ADD_FORMULA` | Formula | Write an Excel formula |
| 15 | `STYLE_CELL` | Style | Apply bold, colors to cell |
| 16 | `AUTO_SIZE` | Style | Auto-size all columns |
| 17 | `MERGE_FILES` | Bulk | Merge multiple files into one |
| 18 | `SPLIT_FILE` | Bulk | Split file by column values |
| 19 | `FIND_REPLACE` | Bulk | Find and replace across file |
| 20 | `TO_CSV` | Bulk | Convert to CSV |
| 21 | `GENERATE_REPORT` | Report | Create formatted Excel report |
| 22 | `POPUP_CLICK` | Popup | Click button in popup dialog |
| 23 | `POPUP_FILL` | Popup | Fill text field in popup |
| 24 | `POPUP_SELECT` | Popup | Select dropdown item |
| 25 | `POPUP_CHECK` | Popup | Check a checkbox |
| 26 | `POPUP_UNCHECK` | Popup | Uncheck a checkbox |
| 27 | `POPUP_SEND_KEYS` | Popup | Send raw keystrokes |
| 28 | `CLICK_AT` | Fallback | Click at x,y coordinates on dialog |
| 29 | `IMAGE_CLICK` | Fallback | Click by matching reference image |
| 30 | `WAIT_POPUP` | Fallback | Wait for popup to appear |
| 31 | `SCREENSHOT` | Debug | Screenshot all visible dialogs |
| 32 | `INSPECT_POPUP` | Debug | Print dialog controls to log |
| 33 | `SET_VARIABLE` | Control | Store a named variable |
| 34 | `LOG` | Control | Print message to log |
| 35 | `WAIT` | Control | Pause for N seconds |
| 36 | `RUN_MACRO` | Macro | Execute a VBA macro via COM |

---

## 8. Popup Handling Architecture

### 8.1 Four-Layer Fallback Strategy

```
Layer 1: TEXT MATCH                     (most reliable)
  │  win32gui.GetWindowText()
  │  pywinauto control.window_text()
  │  → identifies button by visible label
  │
  ▼ if text is empty or generic...
Layer 2: UIA PROBE
  │  pywinauto UIA backend
  │  automation_id / Name property
  │  → identifies by accessibility info
  │
  ▼ if UIA info unavailable...
Layer 3: COORDINATE CLICK
  │  CLICK_AT keyword
  │  clicks at (x_offset, y_offset) from dialog origin
  │  → position captured during recording
  │
  ▼ if position varies between runs...
Layer 4: IMAGE MATCH
     IMAGE_CLICK keyword
     captures dialog screenshot
     matches reference image sub-region
     → uses numpy/OpenCV for pixel matching
```

### 8.2 PopupHandler Thread Lifecycle

```
ExcelCOMAutomation.load_workbook()
  │
  ├── PopupHandler(excel_pid, rules)
  │
  ├── handler.start()
  │     │
  │     └── Thread: _watch_loop()
  │           │
  │           ├── while not _stop_event:
  │           │     ├── _find_popup_windows()
  │           │     │     └── win32gui.EnumWindows(...)
  │           │     │         filter by PID, visibility
  │           │     │
  │           │     ├── for hwnd in popups:
  │           │     │     ├── skip if hwnd in _handled_hwnds
  │           │     │     ├── _match_rule(hwnd)
  │           │     │     │     └── regex match title, text, class
  │           │     │     └── _execute_rule(hwnd, rule)
  │           │     │           └── for action in rule.actions:
  │           │     │                 _do_action(hwnd, action)
  │           │     │
  │           │     └── sleep(_poll_interval)
  │           │
  │           └── [loop ends when stop_event is set]
  │
  └── handler.stop()
        └── _stop_event.set() → thread.join()
```

### 8.3 Pre-built Rule Factories

| Factory Function | Purpose | Default Priority |
|---|---|---|
| `security_ok_rule()` | Click OK on security warnings | 50 |
| `enable_editing_rule()` | Click "Enable Editing" on Protected View | 40 |
| `update_links_rule()` | Handle "Update Links?" dialog | 45 |
| `readonly_edit_rule()` | Click "Edit" on read-only prompt | 42 |
| `save_prompt_rule()` | Handle "Save changes?" dialog | 60 |
| `form_fill_rule()` | Fill form fields and submit | 70 |
| `generic_click_rule()` | Click any named button on any dialog | 80 |
| `catch_all_ok_rule()` | Last resort: OK/Yes/Close on anything | 999 |

---

## 9. Recorder Architecture

### 9.1 Hybrid Recording Approach

The recorder uses two parallel capture strategies:

```
┌──────────────────────────────────────────────────┐
│              ExcelRecorder.start()                │
│                                                  │
│  ┌────────────────────┐  ┌─────────────────────┐ │
│  │  COM State Polling  │  │  UI Automation     │ │
│  │  (ExcelStateTracker)│  │  Polling + Hotkeys │ │
│  │                    │  │  (pywinauto)       │ │
│  │  Polls every 0.5s: │  │                     │ │
│  │  - ActiveWorkbook  │  │  UIA poll:          │ │
│  │  - ActiveSheet     │  │  → PopupTracker     │ │
│  │  - Selection       │  │  (no global hooks)  │ │
│  │  - Cell value      │  │                     │ │
│  │  - Formula bar     │  │  RegisterHotKey:    │ │
│  │                    │  │  Ctrl+Shift+Q: stop │ │
│  │  Detects:          │  │  Ctrl+Shift+D: debug│ │
│  │  - OPEN_FILE       │  │                     │ │
│  │  - SELECT_SHEET    │  │  Detects:           │ │
│  │  - CREATE_SHEET    │  │  - POPUP_CLICK      │ │
│  │  - WRITE_CELL      │  │  - CLICK_AT         │ │
│  │  - ADD_FORMULA     │  │  - POPUP_SEND_KEYS  │ │
│  │                    │  │  (AV-safe, RDP-ok)  │ │
│  └─────────┬──────────┘  └──────────┬──────────┘ │
│            │                        │             │
│            └────────┬───────────────┘             │
│                     │                             │
│              _on_step(RecordedStep)               │
│                     │                             │
│              _steps.append(step)                  │
└─────────────────────┬────────────────────────────┘
                      │
               _clean_steps()
                      │
            ┌─────────┴──────────┐
            │                    │
    export_yaml()        export_excel()
            │                    │
            ▼                    ▼
    ┌──────────────┐    ┌──────────────┐
    │ output.yaml  │    │ output.xlsx  │
    │              │    │ (3 sheets)   │
    │  steps:      │    │              │
    │  - keyword:  │    │  settings    │
    │    params:   │    │  steps       │
    │    desc:     │    │  popup_rules │
    └──────────────┘    └──────────────┘
```

### 9.2 Debug Snapshot (Ctrl+Shift+D)

When pressed during recording, the debug snapshot:

1. Calls `snapshot_dialogs()` to enumerate all visible popups
2. Calls `print_dialog_snapshot()` to log control details
3. Calls `screenshot_all_dialogs()` to save `.png` files
4. Calls `generate_popup_rule_snippet()` for each dialog
5. Outputs YAML rule suggestions to the console

---

## 10. External Dependencies

### 10.1 Dependency Map

```
┌─────────────────────────────────────────────────────────────────┐
│                    xl_automation                                 │
│                                                                 │
│  core.py ─────────▶ openpyxl       (.xlsx read/write)          │
│                   ▶ xlrd, xlwt     (.xls read/write)           │
│                   ▶ xlutils        (.xls copy)                 │
│                   ▶ pandas         (DataFrame I/O)             │
│                   ▶ pyxlsb        (.xlsb read-only)           │
│                   ▶ pywin32        (COM: Excel.Application)    │
│                                                                 │
│  popup_handler ───▶ pywinauto      (UI automation)             │
│                   ▶ pywin32        (win32gui, win32process)    │
│                   ▶ ctypes         (mouse_event, keybd_event)  │
│                   ▶ Pillow         (screenshot capture)        │
│                   ▶ numpy          (image array processing)    │
│                   ▶ opencv-python  (sub-image matching, opt.)  │
│                                                                 │
│  keyword_engine ──▶ pyyaml         (YAML config loading)       │
│                   ▶ pandas         (Excel config loading)      │
│                                                                 │
│  recorder ────────▶ pywin32        (COM polling, RegisterHotKey)│
│                   ▶ pywinauto      (UI Automation polling)    │
│                                                                 │
│  inspector ───────▶ pywinauto      (dialog inspection)         │
│                   ▶ pywin32        (win32gui enumeration)      │
└─────────────────────────────────────────────────────────────────┘
```

### 10.2 Required vs Optional

| Package | Required | Purpose |
|---|---|---|
| openpyxl | Yes | .xlsx/.xlsm read/write |
| pandas | Yes | DataFrames, Excel/CSV I/O |
| xlrd | Yes | .xls reading |
| xlwt | Yes | .xls writing |
| xlutils | Yes | .xls copy for modification |
| python-dateutil | Yes | Date parsing |
| pyyaml | Yes | YAML config loading |
| pywin32 | Windows | COM automation, win32gui |
| pyxlsb | Windows | .xlsb read-only |
| pywinauto | Windows | Popup handling, dialog inspection, recorder UI Automation |
| Pillow | Optional | Screenshots, image-based matching |
| opencv-python | Optional | Better sub-image matching |
| numpy | Optional | Image array operations |

---

## 11. Configuration Schema

### 11.1 YAML Config

```yaml
settings:
  log_file: "reports/run.log"      # optional
  report_file: "reports/result.xlsx" # optional
  debug: "false"                    # "true" for verbose logging
  stop_on_failure: "true"          # stop on first FAIL

popup_rules:                        # optional
  - rule_type: security_ok          # pre-built rule type
    title_pattern: ".*Security.*"
  - rule_type: click_button
    title_pattern: ".*Confirm.*"
    button: "Yes"
  - rule_type: click_at             # coordinate fallback
    title_pattern: ".*Custom.*"
    x_offset: 150
    y_offset: 200

steps:
  - keyword: OPEN_FILE
    params: ["data.xlsb", "true", "true"]
    description: "Open file with COM, visible"
  - keyword: WRITE_CELL
    params: ["1", "1", "Hello"]
  - keyword: SAVE_FILE
    params: []
```

### 11.2 Excel Config (3 sheets)

**Sheet "settings":**

| Key | Value |
|---|---|
| log_file | reports/run.log |
| stop_on_failure | true |

**Sheet "popup_rules":**

| rule_type | title_pattern | button | field_values | name |
|---|---|---|---|---|
| security_ok | .\*Security.\* | OK | | sec_rule |
| form_fill | .\*Login.\* | Submit | User=admin; Pass=123 | login |

**Sheet "steps":**

| Step | Keyword | Param1 | Param2 | Param3 | Description |
|---|---|---|---|---|---|
| 1 | OPEN_FILE | data.xlsb | true | true | Open with COM |
| 2 | WRITE_CELL | 1 | 1 | Hello | Write greeting |

---

## 12. State Management

### 12.1 KeywordEngine State

```
KeywordEngine
  │
  ├── _excel: ExcelAutomation
  │     └── persists across steps (OPEN_FILE → ... → CLOSE_FILE)
  │
  ├── _com: ExcelCOMAutomation
  │     └── set when _excel uses COM mode
  │
  ├── _variables: Dict[str, Any]
  │     └── set by READ_CELL, SET_VARIABLE
  │     └── read by _resolve() in any param
  │
  ├── _results: List[dict]
  │     └── {step, keyword, status, detail}
  │     └── written to report on completion
  │
  └── _popup_rules: List[PopupRule]
        └── built from config, passed to ExcelCOMAutomation
```

### 12.2 ExcelRecorder State

```
ExcelRecorder
  │
  ├── _app: COM Excel.Application
  │     └── created at start(), quit at stop()
  │
  ├── _steps: List[RecordedStep]
  │     └── populated by _on_step() callback
  │
  ├── _state_tracker: ExcelStateTracker
  │     └── polls _app for cell/sheet changes
  │
  ├── _popup_tracker: PopupTracker
  │     └── UI Automation polling (pywinauto)
  │
  └── _hotkey_listener: HotkeyListener
        └── Ctrl+Shift+Q → _signal_stop()
        └── Ctrl+Shift+D → _debug_snapshot()
```

---

## 13. Threading Model

```
┌─────────────────────────────────────────────────────────┐
│                    MAIN THREAD                           │
│                                                         │
│  KeywordEngine.run()  /  ExcelRecorder.start()          │
└─────────────┬───────────────────────────────────────────┘
              │
    ┌─────────┼──────────────────────────────────┐
    │         │                                  │
    ▼         ▼                                  ▼
┌────────┐ ┌──────────────────────┐    ┌──────────────────┐
│ Popup  │ │ Recorder: UIA poll +  │    │ RegisterHotKey   │
│Handler │ │ COM poll threads     │    │ (main thread)    │
│ Thread │ │ (daemon)              │    │                  │
│(daemon)│ │                      │    │ Ctrl+Shift+Q:    │
│        │ │ PopupTracker: pywinauto│   │   stop           │
│_watch_ │ │ StateTracker: COM     │    │ Ctrl+Shift+D:    │
│ loop() │ │ (no global hooks)     │    │   debug          │
└────────┘ └──────────────────────┘    └──────────────────┘

  Threads are daemon threads — they die when main thread exits.
  No pynput; recorder uses polling + RegisterHotKey (AV-safe, RDP-compatible).
  PopupHandler uses threading.Event for stop signaling.
  ExcelRecorder uses threading.Event for stop signaling.
```

---

## 14. Entry Points

### 14.1 `main.py` — Interactive Menu

```
Menu Structure:
  1. Create new Excel file
  2. Read Excel file
  3. Modify Excel file
  4. Merge files
  5. Split file
  6. Convert XLS → XLSX
  7. Convert to CSV
  8. Find and Replace
  9. Generate Report
  10. Convert XLSB → XLSX
  11. Run Keyword Config         → KeywordEngine
  12. Record Excel Actions       → ExcelRecorder
  13-15. Run example scripts
  0. Exit
```

### 14.2 `run_keywords.py` — CLI

```
Usage:
  run_keywords.py <config>              Run YAML/Excel config
  run_keywords.py --record <output>     Record actions
  run_keywords.py --inspect             Inspect dialogs
  run_keywords.py --keywords            Print keyword reference
  run_keywords.py --create-template     Generate sample configs
  run_keywords.py --help                Show help

Sub-options:
  --record:  [--file <path>]            Open file before recording
  --inspect: [--excel] [--pid N]        Filter by process
             [--watch]                  Continuous mode
             [--screenshot]             Save dialog images
```

---

*End of Architecture Document*
