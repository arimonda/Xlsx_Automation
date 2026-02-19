# 01 - Getting Started

Welcome to the **Excel Automation Framework** learning guide.
This tutorial series will take you from zero to automating real-world
`.xlsb` and `.xlsm` business applications — no Python experience needed.

---

## What This Framework Does

| Capability | Description |
|---|---|
| **Read/Write Excel** | `.xlsx`, `.xls`, `.xlsb`, `.xlsm` files |
| **COM Automation** | Control the real Excel application on Windows |
| **Popup Handling** | Auto-click security dialogs, fill VB forms, handle decision popups |
| **Keyword Driven** | Write config files instead of code |
| **Record & Replay** | Record your manual actions, replay them automatically |
| **Bulk Operations** | Merge, split, convert, find-replace across files |

---

## Prerequisites

- **Windows 10/11** (COM automation requires Windows)
- **Python 3.8+** installed ([python.org](https://python.org))
- **Microsoft Excel** installed (for `.xlsb`/`.xlsm` and COM features)

---

## Step 1: Install Dependencies

Open a command prompt in the project folder and run:

```
pip install -r requirements.txt
```

This installs:

| Package | Purpose |
|---|---|
| `openpyxl` | Read/write `.xlsx` files |
| `pandas` | DataFrame operations, bulk processing |
| `xlrd` / `xlwt` / `xlutils` | Legacy `.xls` support |
| `pywin32` | COM automation (control Excel directly) |
| `pyxlsb` | Read `.xlsb` files without Excel |
| `pywinauto` | Interact with popup dialogs, recorder UI Automation |
| `pyyaml` | Parse YAML config files |

---

## Step 2: Verify Installation

```
python run_keywords.py --help
```

You should see the help banner with all available commands.

```
python run_keywords.py --keywords
```

This prints every keyword the framework supports.

---

## Step 3: Your First Automation (5 minutes)

### Option A: Use the Interactive Menu

```
python main.py
```

Choose option **1** to create a new file, or option **2** to read an existing file.

### Option B: Use a Keyword Config (No Coding)

Create a file called `my_first_test.yaml`:

```yaml
settings:
  log_file: reports/first_test_log.txt
  report_file: reports/first_test_report.xlsx

steps:
  - keyword: OPEN_FILE
    params: ["my_first_test_output.xlsx"]
    description: "Create a new Excel file"

  - keyword: WRITE_ROW
    params: ["1", "Name", "Age", "City"]
    description: "Write header row"

  - keyword: WRITE_ROW
    params: ["2", "Alice", "30", "London"]
    description: "Write first data row"

  - keyword: WRITE_ROW
    params: ["3", "Bob", "25", "Paris"]
    description: "Write second data row"

  - keyword: ADD_FORMULA
    params: ["4", "2", "=AVERAGE(B2:B3)"]
    description: "Average age formula"

  - keyword: STYLE_CELL
    params: ["1", "1", "true", "4472C4", "FFFFFF"]
    description: "Bold blue header"

  - keyword: STYLE_CELL
    params: ["1", "2", "true", "4472C4", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "3", "true", "4472C4", "FFFFFF"]

  - keyword: AUTO_SIZE
    description: "Fit column widths"

  - keyword: SAVE_FILE
    description: "Save the file"

  - keyword: CLOSE_FILE
    description: "Done"
```

Run it:

```
python run_keywords.py my_first_test.yaml
```

Check the output:
- `my_first_test_output.xlsx` — your generated Excel file
- `reports/first_test_report.xlsx` — execution report (PASS/FAIL per step)

### Option C: Record Your Actions

```
python run_keywords.py --record my_recording.yaml
```

Excel will open. Do your work manually, then press **Ctrl+Shift+Q** to stop.
The framework generates a YAML config you can replay anytime:

```
python run_keywords.py my_recording.yaml
```

---

## Step 4: Try a .xlsb/.xlsm File

If you have a `.xlsb` or `.xlsm` business file:

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["C:\\Data\\quarterly_report.xlsb", "true", "true"]
    description: "Open XLSB with COM (visible, use_com=true)"

  - keyword: SELECT_SHEET
    params: ["Summary"]

  - keyword: READ_CELL
    params: ["5", "3", "total_revenue"]
    description: "Read cell C5 into variable"

  - keyword: LOG
    params: ["Total revenue is: ${total_revenue}"]

  - keyword: CLOSE_FILE
```

The third parameter `"true"` in `OPEN_FILE` forces COM mode, which is
required for `.xlsb` files.

---

## What's Next?

| Guide | Topic |
|---|---|
| [02 - Keyword Reference](02_keyword_reference.md) | Every keyword explained with examples |
| [03 - XLSB/XLSM Basics](03_xlsb_xlsm_basics.md) | COM mode, macros, protected workbooks |
| [04 - Popup Handling](04_popup_handling.md) | Security dialogs, VB forms, fallback strategies |
| [05 - Recording & Replay](05_recording_and_replay.md) | How the recorder works, editing recordings |
| [06 - Business Scenarios](06_business_scenarios.md) | Real-world automation examples |
| [07 - Troubleshooting](07_troubleshooting.md) | Common errors and solutions |
