# XL Automation — User Guide

A practical, step-by-step guide for automating Excel business applications.
No Python experience required.

---

## Table of Contents

1. [Before You Begin](#1-before-you-begin)
2. [Installation](#2-installation)
3. [Your First Automation in 5 Minutes](#3-your-first-automation-in-5-minutes)
4. [Three Ways to Automate](#4-three-ways-to-automate)
5. [Working with XLSB and XLSM Files](#5-working-with-xlsb-and-xlsm-files)
6. [Handling Popups and Dialogs](#6-handling-popups-and-dialogs)
7. [Recording Your Actions](#7-recording-your-actions)
8. [Running Macros](#8-running-macros)
9. [Using Variables](#9-using-variables)
10. [Bulk File Operations](#10-bulk-file-operations)
11. [Generating Reports](#11-generating-reports)
12. [Scheduling Unattended Runs](#12-scheduling-unattended-runs)
13. [Tips and Best Practices](#13-tips-and-best-practices)

---

## 1. Before You Begin

### What you need

- **Windows 10 or 11**
- **Python 3.8+** — download from [python.org](https://python.org)
- **Microsoft Excel** — required for `.xlsb`/`.xlsm` and COM features
- A text editor (Notepad, VS Code, or any editor)

### What you can automate

| Task | Supported |
|---|---|
| Read and write `.xlsx` files | Yes (no Excel needed) |
| Read and write `.xls` (legacy) files | Yes (no Excel needed) |
| Open and modify `.xlsb` / `.xlsm` files | Yes (Excel required) |
| Run VBA macros | Yes (Excel required) |
| Handle security popups, VB forms, dialogs | Yes (Excel required) |
| Merge, split, convert files | Yes |
| Generate formatted reports | Yes |

---

## 2. Installation

Open a command prompt in the project folder and run:

```
pip install -r requirements.txt
```

Verify it worked:

```
python run_keywords.py --help
```

You should see the help banner with all available commands.

### If installation fails

| Error | Fix |
|---|---|
| `pip not found` | Add Python to your PATH, or use `python -m pip install -r requirements.txt` |
| Permission denied | Run as Administrator, or add `--user` flag |
| `pywin32` post-install error | Run `python -m pywin32_postinstall -install` |

---

## 3. Your First Automation in 5 Minutes

Create a file called `hello.yaml` with any text editor:

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["hello_output.xlsx"]

  - keyword: WRITE_ROW
    params: ["1", "Name", "Department", "Salary"]

  - keyword: WRITE_ROW
    params: ["2", "Alice", "Engineering", "95000"]

  - keyword: WRITE_ROW
    params: ["3", "Bob", "Marketing", "82000"]

  - keyword: WRITE_ROW
    params: ["4", "Carol", "Finance", "88000"]

  - keyword: ADD_FORMULA
    params: ["5", "3", "=AVERAGE(C2:C4)"]

  - keyword: STYLE_CELL
    params: ["1", "1", "true", "4472C4", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "2", "true", "4472C4", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "3", "true", "4472C4", "FFFFFF"]

  - keyword: AUTO_SIZE

  - keyword: SAVE_FILE

  - keyword: CLOSE_FILE
```

Run it:

```
python run_keywords.py hello.yaml
```

Open `hello_output.xlsx` — you have a styled spreadsheet with headers,
data, and an average formula. The console shows every step with PASS/FAIL.

---

## 4. Three Ways to Automate

### Way 1: Keyword Config (recommended for repeatable tasks)

Write a YAML or Excel config file with keywords and run it.

```
python run_keywords.py my_config.yaml
```

**Best for:** Daily/weekly/monthly workflows you want to run unattended.

### Way 2: Record and Replay (recommended for discovering steps)

Record your manual actions, then replay forever.

```
python run_keywords.py --record my_workflow.yaml --file data.xlsb
```

Do your work in Excel, then press **Ctrl+Shift+Q** to stop.

```
python run_keywords.py my_workflow.yaml
```

**Best for:** Complex workflows where you're not sure what keywords to use.

### Way 3: Interactive Menu (for one-off tasks)

```
python main.py
```

Navigate a menu to create, read, modify, merge, or convert files.

**Best for:** Quick one-time operations.

---

## 5. Working with XLSB and XLSM Files

These binary/macro-enabled files require COM mode (Excel must be installed).

### Opening a XLSB file

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["quarterly_report.xlsb", "true", "true"]
    description: "visible=true, use_com=true"
```

The three parameters are:
1. **File path** — the file to open
2. **Visible** — `true` to see Excel, `false` to run hidden
3. **Use COM** — `true` to force COM mode (auto-detected for `.xlsb`/`.xlsm`)

### Reading data

```yaml
  - keyword: SELECT_SHEET
    params: ["Summary"]

  - keyword: READ_CELL
    params: ["5", "3", "revenue"]
    description: "Read cell C5 into variable ${revenue}"

  - keyword: LOG
    params: ["Total revenue: ${revenue}"]
```

### Writing data and saving

```yaml
  - keyword: WRITE_CELL
    params: ["10", "1", "Updated by automation"]

  - keyword: SAVE_FILE

  - keyword: CLOSE_FILE
```

### Converting to a simpler format

```yaml
  - keyword: CONVERT_FILE
    params: ["data.xlsb", "data.xlsx"]
    description: "Convert binary to standard xlsx"
```

---

## 6. Handling Popups and Dialogs

When Excel opens `.xlsb`/`.xlsm` files, it often shows popups:
security warnings, link updates, password prompts, VB forms, etc.

### Automatic popup handling

Add a `popup_rules` section to your config. These rules run in the
background and handle popups as they appear.

```yaml
popup_rules:
  - rule_type: security_ok
    name: handle_security

  - rule_type: enable_editing
    name: handle_protected_view

  - rule_type: update_links
    button: "Don't Update"
    name: skip_link_updates

  - rule_type: save_prompt
    button: "Don't Save"
    name: handle_save

  - rule_type: catch_all
    name: handle_anything_else

steps:
  - keyword: OPEN_FILE
    params: ["business_app.xlsb", "true", "true"]

  - keyword: WAIT
    params: ["5"]
    description: "Let popups appear and get handled"

  # ... your actual work ...

  - keyword: CLOSE_FILE
```

### Available rule types

| Rule Type | What It Handles |
|---|---|
| `security_ok` | Security warnings, macro enable prompts |
| `enable_editing` | Protected View "Enable Editing" bar |
| `update_links` | "Update links?" dialog |
| `readonly_edit` | "File is locked" read-only prompts |
| `save_prompt` | "Do you want to save?" prompts |
| `click_button` | Click any named button on any dialog |
| `form_fill` | Fill text fields and submit a form |
| `click_at` | Click at x,y coordinates (for unnamed buttons) |
| `image_click` | Click by matching a screenshot image |
| `catch_all` | Last resort: try OK, Yes, Close, then force-close |

### Handling custom VB forms

When a popup has text fields, dropdowns, or checkboxes:

```yaml
popup_rules:
  - rule_type: form_fill
    title_pattern: "Data Entry Form"
    field_values: "Employee ID=EMP001; Department=Finance; Amount=50000"
    button: "Submit"
    name: fill_data_entry
```

### When buttons have no text (VB UserForms)

Some custom forms have buttons with no readable label. Use coordinates:

```yaml
popup_rules:
  - rule_type: click_at
    title_pattern: "Custom Dialog"
    x_offset: 150
    y_offset: 85
    name: click_ok_button
```

To find the coordinates, use the inspector:

```
python run_keywords.py --inspect --excel --screenshot
```

Or during recording, press **Ctrl+Shift+D** to dump dialog details.

### When all else fails: send keystrokes

```yaml
steps:
  - keyword: POPUP_SEND_KEYS
    params: ["{ENTER}"]
    description: "Press Enter to dismiss dialog"
```

---

## 7. Recording Your Actions

### Start recording

```
python run_keywords.py --record output.yaml --file my_data.xlsb
```

Excel opens with your file. A console message confirms recording is active.

### Work in Excel

Do everything you normally would — navigate sheets, type values, click
popup buttons, fill forms. The recorder captures it all.

| Your Action | What Gets Recorded |
|---|---|
| Switch sheet tab | `SELECT_SHEET` |
| Type in a cell and move away | `WRITE_CELL` |
| Enter a formula | `ADD_FORMULA` |
| Create a new sheet | `CREATE_SHEET` |
| Click a popup button | `POPUP_CLICK` or `CLICK_AT` |
| Type in a popup field | `POPUP_FILL` |

### Debug a tricky popup

If a popup appears and you're not sure the recorder caught it correctly,
press **Ctrl+Shift+D**. The console will print every control with its
type, text, coordinates, and whether it's identifiable. Screenshots are
saved to `debug_screenshots/`.

### Stop recording

Press **Ctrl+Shift+Q**. The recorder:

1. Stops capturing
2. Closes Excel
3. Saves the config file
4. Prints replay instructions

### Edit the recording

Open the generated YAML and:

1. **Remove unnecessary steps** — extra `SELECT_SHEET` from browsing around
2. **Add popup rules** — convert inline `POPUP_CLICK` steps to automatic rules
3. **Add `WAIT` steps** — if macros need time to run
4. **Replace hard-coded paths** — use `SET_VARIABLE` for flexibility
5. **Add `settings`** — logging, report file, stop_on_failure

### Replay

```
python run_keywords.py output.yaml
```

---

## 8. Running Macros

VBA macros require COM mode. Open the file with `use_com=true`, then:

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["app.xlsm", "true", "true"]

  - keyword: RUN_MACRO
    params: ["RefreshAllData"]
    description: "Run the RefreshAllData macro"

  - keyword: WAIT
    params: ["10"]
    description: "Wait for macro to finish"

  - keyword: RUN_MACRO
    params: ["GenerateReport", "2024", "Q4"]
    description: "Run macro with arguments"

  - keyword: SAVE_FILE

  - keyword: CLOSE_FILE
```

### Macros with popups

If the macro triggers popups, add popup rules:

```yaml
popup_rules:
  - rule_type: security_ok
    name: security
  - rule_type: form_fill
    title_pattern: "Parameters"
    field_values: "Start Date=2024-01-01; End Date=2024-12-31"
    button: "Run"
    name: macro_params
  - rule_type: catch_all
    name: fallback
```

---

## 9. Using Variables

Variables let you reuse values and build flexible configs.

### Setting variables

```yaml
steps:
  - keyword: SET_VARIABLE
    params: ["data_dir", "C:\\Reports\\2024"]

  - keyword: SET_VARIABLE
    params: ["report_month", "December"]
```

### Using variables

Reference with `${variable_name}`:

```yaml
  - keyword: OPEN_FILE
    params: ["${data_dir}\\monthly_${report_month}.xlsb", "true", "true"]

  - keyword: WRITE_CELL
    params: ["1", "1", "Report for ${report_month}"]
```

### Reading values into variables

```yaml
  - keyword: READ_CELL
    params: ["5", "3", "total_sales"]

  - keyword: LOG
    params: ["Total sales: ${total_sales}"]

  - keyword: WRITE_CELL
    params: ["20", "1", "Verified total: ${total_sales}"]
```

---

## 10. Bulk File Operations

### Merge multiple files into one

```yaml
steps:
  - keyword: MERGE_FILES
    params: ["jan.xlsx", "feb.xlsx", "mar.xlsx", "q1_combined.xlsx"]
```

### Split a file by column values

```yaml
steps:
  - keyword: SPLIT_FILE
    params: ["all_sales.xlsx", "Region", "output/by_region"]
    description: "Creates one file per unique Region value"
```

### Find and replace across a file

```yaml
steps:
  - keyword: FIND_REPLACE
    params: ["data.xlsx", "PENDING", "COMPLETED", "data_updated.xlsx"]
```

### Convert formats

```yaml
steps:
  - keyword: CONVERT_FILE
    params: ["old_file.xls", "new_file.xlsx"]

  - keyword: CONVERT_FILE
    params: ["binary.xlsb", "readable.xlsx"]

  - keyword: CONVERT_FILE
    params: ["data.xlsx", "export.csv"]
```

---

## 11. Generating Reports

### From an existing data file

```yaml
steps:
  - keyword: GENERATE_REPORT
    params: ["raw_data.xlsx", "formatted_report.xlsx", "Q4 Sales Report"]
```

This creates a formatted Excel report with:
- Title header with styling
- Auto-sized columns
- Summary statistics (if data is numeric)

### Building a report from scratch

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["monthly_report.xlsx"]

  - keyword: WRITE_ROW
    params: ["1", "Product", "Units", "Revenue", "Margin"]

  - keyword: WRITE_ROW
    params: ["2", "Widget A", "1500", "75000", "22%"]

  - keyword: WRITE_ROW
    params: ["3", "Widget B", "2200", "110000", "28%"]

  - keyword: ADD_FORMULA
    params: ["4", "2", "=SUM(B2:B3)"]

  - keyword: ADD_FORMULA
    params: ["4", "3", "=SUM(C2:C3)"]

  - keyword: STYLE_CELL
    params: ["1", "1", "true", "2F5496", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "2", "true", "2F5496", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "3", "true", "2F5496", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "4", "true", "2F5496", "FFFFFF"]

  - keyword: AUTO_SIZE

  - keyword: SAVE_FILE

  - keyword: CLOSE_FILE
```

---

## 12. Scheduling Unattended Runs

Once you have a working config, schedule it with Windows Task Scheduler.

### Create a batch file

Save as `run_monthly_report.bat`:

```bat
@echo off
cd /d C:\path\to\Xlsx_Automation
python run_keywords.py configs\monthly_report.yaml
if %ERRORLEVEL% NEQ 0 (
    echo AUTOMATION FAILED >> reports\errors.log
)
```

### Windows Task Scheduler setup

1. Open Task Scheduler → Create Basic Task
2. Set your schedule (daily, weekly, monthly)
3. Action: **Start a program**
   - Program: `C:\path\to\run_monthly_report.bat`
   - Start in: `C:\path\to\Xlsx_Automation`
4. **Important settings:**
   - Check "Run only when user is logged on" (COM needs a desktop session)
   - Check "Run with highest privileges"
   - Do NOT check "Run whether user is logged on or not" (COM will fail)

### For headless servers

COM automation requires an interactive desktop session. If you need to run
on a headless server:

1. Set up auto-login for the service account
2. Use a tool like [AlwaysUp](https://www.coretechnologies.com/products/AlwaysUp/)
   to keep the session alive
3. Or convert `.xlsb` to `.xlsx` first, then use openpyxl mode (no COM needed)

---

## 13. Tips and Best Practices

### Config organization

```
my_project/
├── configs/
│   ├── daily_import.yaml
│   ├── monthly_report.yaml
│   └── quarterly_submission.yaml
├── input/              ← source data files
├── output/             ← generated files
├── reports/            ← execution logs and reports
└── debug_screenshots/  ← popup debugging images
```

### Always include CLOSE_FILE

Every `OPEN_FILE` should have a matching `CLOSE_FILE`. Leaving Excel open
consumes memory and can lock files.

### Use visible=false for production

During development, use `visible=true` to see what's happening. For
production runs, switch to `false` for speed:

```yaml
  - keyword: OPEN_FILE
    params: ["data.xlsb", "false", "true"]
```

### Add logging and reports

```yaml
settings:
  log_file: "reports/run_log.txt"
  report_file: "reports/run_report.xlsx"
  stop_on_failure: "true"
  debug: "false"
```

### Test before scheduling

Always run your config manually at least once before scheduling it.
Check the report file for any FAIL steps.

### Keep configs in version control

Track your YAML configs in Git. They're small text files that version
beautifully and let you see what changed between runs.

### Use WAIT after macros and popups

Macros and popup handlers need time. Add `WAIT` steps:

```yaml
  - keyword: RUN_MACRO
    params: ["HeavyCalculation"]
  - keyword: WAIT
    params: ["10"]
```

### Handle the unexpected with catch_all

Always include a `catch_all` popup rule as the last rule. It handles any
popup you didn't anticipate:

```yaml
popup_rules:
  # ... your specific rules ...
  - rule_type: catch_all
    name: safety_net
```

---

## Quick Reference Card

### Commands

| Command | What It Does |
|---|---|
| `python run_keywords.py config.yaml` | Run a keyword config |
| `python run_keywords.py --record out.yaml` | Record actions |
| `python run_keywords.py --record out.yaml --file data.xlsb` | Record with file |
| `python run_keywords.py --keywords` | List all keywords |
| `python run_keywords.py --inspect --excel` | Inspect popup dialogs |
| `python run_keywords.py --create-template` | Generate sample configs |
| `python main.py` | Interactive menu |

### Hotkeys (during recording)

| Hotkey | Action |
|---|---|
| **Ctrl+Shift+Q** | Stop recording |
| **Ctrl+Shift+D** | Snapshot all dialogs (debug) |

### Essential Keywords

| Keyword | Purpose |
|---|---|
| `OPEN_FILE` | Open a file |
| `SAVE_FILE` | Save the file |
| `CLOSE_FILE` | Close and release |
| `SELECT_SHEET` | Switch sheet |
| `READ_CELL` | Read a value |
| `WRITE_CELL` | Write a value |
| `ADD_FORMULA` | Write a formula |
| `STYLE_CELL` | Format a cell |
| `RUN_MACRO` | Run VBA macro |
| `SET_VARIABLE` | Store a value |
| `LOG` | Print a message |
| `WAIT` | Pause execution |

---

*For the complete keyword list, run `python run_keywords.py --keywords`*  
*For troubleshooting, see [TROUBLESHOOTING.md](TROUBLESHOOTING.md)*  
*For the full technical manual, see [USER_MANUAL.md](USER_MANUAL.md)*
