# 03 - Working with XLSB and XLSM Files

`.xlsb` (Binary Workbook) and `.xlsm` (Macro-Enabled Workbook) are the
standard formats for business applications in Excel. They contain VBA
macros, complex formulas, pivot tables, and often display security popups.

This guide covers how the framework handles them.

---

## Understanding the File Formats

| Format | Description | COM Required? | Macros? |
|---|---|---|---|
| `.xlsx` | Standard Excel | No (openpyxl) | No |
| `.xls` | Legacy Excel 97-2003 | No (xlrd/xlwt) | Limited |
| `.xlsb` | Binary Workbook | **Yes** | Yes |
| `.xlsm` | Macro-Enabled XML | **Yes** for macros | Yes |

**Why COM?** Libraries like `openpyxl` cannot read `.xlsb` files or
execute VBA macros. COM automation talks to the real Excel application,
which can open anything Excel supports.

---

## Opening XLSB/XLSM Files

### Automatic COM Detection

The framework automatically uses COM for `.xlsb` and `.xlsm` files:

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["report.xlsb"]
    description: "COM is auto-enabled for .xlsb"
```

### Explicit COM Mode

For `.xlsx` files where you still need COM features (macros, popup handling):

```yaml
- keyword: OPEN_FILE
  params: ["data.xlsx", "false", "true"]
  description: "Force COM mode on .xlsx"
```

Parameters: `[file_path, visible, use_com]`

### Visible vs Hidden

```yaml
# Hidden (faster, no window)
- keyword: OPEN_FILE
  params: ["report.xlsb", "false"]

# Visible (you can watch what happens)
- keyword: OPEN_FILE
  params: ["report.xlsb", "true"]
```

**Tip:** Use `visible=true` during development to see what Excel is doing.
Switch to `false` for production/scheduled runs.

---

## What Happens When You Open a XLSB File

When `OPEN_FILE` runs on a `.xlsb`, the framework:

1. **Starts Excel** via COM (`win32com.client.DispatchEx`)
2. **Suppresses alerts** — `DisplayAlerts=False`, `AskToUpdateLinks=False`
3. **Disables Protected View** settings in Trust Center
4. **Starts PopupHandler** — background thread watches for dialogs
5. **Opens the workbook** — `Workbooks.Open(path, UpdateLinks=0)`
6. **Retries on failure** — attempts repair load if initial open fails

All of this is automatic. You just write `OPEN_FILE`.

---

## Running VBA Macros

Many `.xlsb`/`.xlsm` business apps have macros that drive their logic.

### Simple Macro

```yaml
steps:
  - keyword: OPEN_FILE
    params: ["business_app.xlsm", "true", "true"]

  - keyword: RUN_MACRO
    params: ["RefreshData"]
    description: "Run the RefreshData macro"

  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

### Macro with Arguments

```yaml
- keyword: RUN_MACRO
  params: ["GenerateReport", "2024", "Q4", "Finance"]
  description: "GenerateReport(year, quarter, department)"
```

### Macro That Opens Another File

Some macros open additional workbooks. Handle the popups:

```yaml
settings:
  stop_on_failure: "true"

popup_rules:
  - rule_type: security_ok
    name: handle_security
  - rule_type: enable_editing
    name: handle_protected_view
  - rule_type: update_links
    button: "Don't Update"
    name: handle_links

steps:
  - keyword: OPEN_FILE
    params: ["processor.xlsm", "true", "true"]

  - keyword: RUN_MACRO
    params: ["ImportExternalData"]
    description: "This macro opens other files, popups handled automatically"

  - keyword: WAIT
    params: ["5"]
    description: "Give macro time to finish"

  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

---

## Reading Data from XLSB

### Read Individual Cells

```yaml
- keyword: OPEN_FILE
  params: ["quarterly.xlsb", "false"]

- keyword: SELECT_SHEET
  params: ["Summary"]

- keyword: READ_CELL
  params: ["5", "3", "revenue"]

- keyword: READ_CELL
  params: ["6", "3", "expenses"]

- keyword: LOG
  params: ["Revenue: ${revenue}, Expenses: ${expenses}"]
```

### Read a Full Range

```yaml
- keyword: READ_RANGE
  params: ["2", "1", "100", "8", "all_data"]
  description: "Read rows 2-100, columns A-H"
```

### Convert XLSB to XLSX for Further Processing

```yaml
- keyword: CONVERT_FILE
  params: ["data.xlsb", "data.xlsx"]
  description: "Convert to .xlsx so openpyxl can handle it"

- keyword: OPEN_FILE
  params: ["data.xlsx"]
  description: "Now open without COM for faster processing"
```

---

## Writing Data to XLSB

```yaml
- keyword: OPEN_FILE
  params: ["input_form.xlsb", "true", "true"]

- keyword: SELECT_SHEET
  params: ["DataEntry"]

- keyword: WRITE_CELL
  params: ["3", "2", "2024-01-15"]
  description: "Write date"

- keyword: WRITE_CELL
  params: ["4", "2", "Finance"]
  description: "Write department"

- keyword: WRITE_CELL
  params: ["5", "2", "125000.50"]
  description: "Write amount"

- keyword: RUN_MACRO
  params: ["ValidateAndSubmit"]
  description: "Trigger the app's submit macro"

- keyword: SAVE_FILE
- keyword: CLOSE_FILE
```

---

## Protected Workbooks

Some business XLSB files are password-protected:

```yaml
popup_rules:
  # If a password dialog appears, auto-fill it
  - rule_type: form_fill
    title_pattern: "Password"
    field_values: "Password=YourPassword123"
    button: "OK"
    name: handle_password

steps:
  - keyword: OPEN_FILE
    params: ["protected.xlsb", "true", "true"]
```

---

## Linked Workbooks

Business files often link to other files. Control the behavior:

```yaml
popup_rules:
  # Don't update links (faster, no network dependency)
  - rule_type: update_links
    button: "Don't Update"
    name: skip_links

  # Or update them:
  - rule_type: update_links
    button: "Update"
    name: force_update
```

---

## Best Practices for XLSB/XLSM Automation

1. **Always use `visible=true` first** — Watch what happens before going headless
2. **Add popup rules proactively** — XLSB files almost always show security dialogs
3. **Use `WAIT` after macros** — Give Excel time to finish processing
4. **Save frequently** — `SAVE_FILE` after major operations prevents data loss
5. **Close properly** — Always end with `CLOSE_FILE` to release the COM object
6. **Convert when possible** — If you only need to read data, convert XLSB to XLSX first
7. **Use the recorder first** — Record a manual session to discover all popups and steps

---

## Next

- [04 - Popup Handling](04_popup_handling.md) — Deep dive into all popup types
- [06 - Business Scenarios](06_business_scenarios.md) — Real-world examples
