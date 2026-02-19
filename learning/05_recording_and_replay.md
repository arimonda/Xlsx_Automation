# 05 - Recording and Replay

The recorder watches what you do in Excel and generates a keyword config
you can replay — the fastest way to automate a business workflow.

---

## The Record-Edit-Replay Cycle

```
  ┌──────────────┐     ┌──────────────┐     ┌──────────────┐
  │  1. RECORD    │ ──► │  2. EDIT      │ ──► │  3. REPLAY    │
  │  Do it once   │     │  Tweak config │     │  Runs forever │
  │  manually     │     │  add rules    │     │  unattended   │
  └──────────────┘     └──────────────┘     └──────────────┘
```

---

## Step 1: Start Recording

### Basic recording (empty Excel)

```bash
python run_keywords.py --record my_workflow.yaml
```

### Open a file and start recording

```bash
python run_keywords.py --record my_workflow.yaml --file data.xlsb
```

### Output as Excel config instead of YAML

```bash
python run_keywords.py --record my_workflow.xlsx --file data.xlsb
```

### From the main menu

```bash
python main.py
```
Choose option **12** (Record Excel Actions).

---

## Step 2: Do Your Work

Once recording starts, Excel opens and you see:

```
==============================================================
  EXCEL RECORDER
  Do your work in Excel — everything is being recorded!

  Ctrl+Shift+Q   Stop recording
  Ctrl+Shift+D   Snapshot all visible dialogs (debug)
==============================================================
```

Now work normally:

- Navigate sheets — recorded as `SELECT_SHEET`
- Type in cells — recorded as `WRITE_CELL`
- Enter formulas — recorded as `ADD_FORMULA`
- Click popup buttons — recorded as `POPUP_CLICK`
- Fill popup forms — recorded as `POPUP_FILL`
- Create sheets — recorded as `CREATE_SHEET`

### What Gets Captured

| Your Action | Recorded Keyword | How |
|---|---|---|
| Switch to a sheet tab | `SELECT_SHEET` | COM polling |
| Type a value in a cell | `WRITE_CELL` | COM polling (detected when you leave the cell) |
| Enter a formula | `ADD_FORMULA` | COM polling |
| Create a new sheet | `CREATE_SHEET` | COM polling |
| Open another workbook | `OPEN_FILE` | COM polling |
| Click a popup button | `POPUP_CLICK` | Mouse listener + win32gui |
| Type in a popup field | `POPUP_FILL` | Keyboard listener |
| Click unidentifiable control | `CLICK_AT` | Mouse position fallback |

### The Live Log

As you work, the console shows every captured step:

```
10:23:15 | INFO    | [   0.0s]  OPEN_FILE           C:\Data\report.xlsb  Opened report.xlsb
10:23:18 | INFO    | [   3.1s]  SELECT_SHEET        Summary              Switched to 'Summary'
10:23:22 | INFO    | [   7.0s]  WRITE_CELL          5 | 3 | 125000      Wrote to row 5, col 3
10:23:25 | INFO    | [  10.2s]  POPUP_CLICK         OK                   Clicked 'OK' on 'Security'
10:23:30 | INFO    | [  15.0s]  ADD_FORMULA          11 | 3 | =SUM(C2:C10)  Formula at row 11, col 3
```

---

## Step 3: Handle Problem Popups

If you see a popup that the recorder can't identify (no text appears
in the log, or it shows `CLICK_AT`):

### Press Ctrl+Shift+D

This takes a **debug snapshot** of all visible dialogs:

```
==============================================================
  HWND:  1234567
  Title: Custom VB Form
  Class: ThunderDFrame
  Controls (5):
    [Button          ] text=''              auto_id=''            < NO TEXT
    [Edit            ] text='Username'      auto_id='txtUser'
    [Edit            ] text=''              auto_id='txtPass'
    [Button          ] text='Cancel'        auto_id='btnCancel'
    [Button          ] text=''              auto_id=''            < NO TEXT
==============================================================
```

It also:
- Saves screenshots to `debug_screenshots/`
- Generates ready-to-paste YAML popup rules
- Saves a text snapshot file for later reference

### What the Generated Rules Look Like

```yaml
# Dialog: 'Custom VB Form'  class=ThunderDFrame
# Identifiable button: "Cancel"
#   - rule_type: click_button
#     title_pattern: "Custom VB Form"
#     button: "Cancel"
#
# WARNING: 2 button(s) have NO text — use coordinate fallback:
#   - rule_type: click_at
#     title_pattern: "Custom VB Form"
#     x_offset: 200
#     y_offset: 150
#     name: click_at_200_150
```

---

## Step 4: Stop Recording

Press **Ctrl+Shift+Q**. The recorder:

1. Stops all listeners
2. Adds a final `SAVE_FILE` + `CLOSE_FILE`
3. Closes Excel
4. Exports the config file

```
Recording complete: 23 steps in 45.2s
Exported YAML: my_workflow.yaml  (23 steps)

To replay this recording:
  python run_keywords.py my_workflow.yaml
```

---

## Step 5: Edit the Generated Config

The raw recording is good but usually needs tweaks:

### Remove Duplicates

If you clicked around a lot, remove extra `SELECT_SHEET` steps:

```yaml
# Before (recorded multiple sheet switches while browsing)
- keyword: SELECT_SHEET
  params: ["Sheet1"]
- keyword: SELECT_SHEET
  params: ["Sheet2"]
- keyword: SELECT_SHEET
  params: ["Sheet1"]    # <-- remove this

# After
- keyword: SELECT_SHEET
  params: ["Sheet1"]
- keyword: SELECT_SHEET
  params: ["Sheet2"]
```

### Add Popup Rules

The recording captures what you clicked, but for replay you want
**automatic** popup handling:

```yaml
popup_rules:
  - rule_type: security_ok
    name: handle_security

  - rule_type: enable_editing
    name: handle_protected_view

  # Add rules for the popups you encountered:
  - rule_type: click_at
    title_pattern: "Custom Form"
    x_offset: 200
    y_offset: 150
    name: handle_vb_form

  - rule_type: catch_all
    name: handle_anything
```

Then remove the inline `POPUP_CLICK` / `CLICK_AT` steps that the
popup_rules now handle automatically.

### Add WAIT Steps

If a macro takes time to complete:

```yaml
- keyword: RUN_MACRO
  params: ["HeavyCalculation"]

- keyword: WAIT
  params: ["10"]
  description: "Wait for calculation to finish"
```

### Use Variables

Replace hardcoded values with variables for reuse:

```yaml
- keyword: SET_VARIABLE
  params: ["report_date", "2024-12-31"]

- keyword: WRITE_CELL
  params: ["3", "2", "${report_date}"]
```

### Add Error Handling

```yaml
settings:
  stop_on_failure: "false"
  log_file: reports/run_log.txt
  report_file: reports/run_report.xlsx
```

---

## Step 6: Replay

```bash
python run_keywords.py my_workflow.yaml
```

The framework executes every step, handles popups automatically,
and generates a PASS/FAIL report.

---

## Recording Tips

### Tip 1: Work Slowly

The recorder polls Excel every 0.5 seconds. If you type in a cell
and immediately move to the next one, the value might not be captured.
Pause briefly after each action.

### Tip 2: One Cell at a Time

Cell edits are detected when you **leave the cell** (click another
cell or press Enter). Make sure to move away from each cell after
typing.

### Tip 3: Use Ctrl+Shift+D Early

The first time you see a popup, snapshot it. This gives you the
control info you need to write rules, even if the popup disappears.

### Tip 4: Record in Visible Mode

Always record with Excel visible (the default). You need to see
and interact with the application.

### Tip 5: Test Replay Immediately

After editing the config, replay it immediately to verify. If a
step fails, check the report and log file for details.

### Tip 6: Version Your Configs

Save working configs with descriptive names:

```
configs/
  monthly_report_v1.yaml
  monthly_report_v2.yaml
  quarterly_submission.yaml
  data_import_from_sap.yaml
```

---

## Next

- [06 - Business Scenarios](06_business_scenarios.md) — Complete real-world examples
- [07 - Troubleshooting](07_troubleshooting.md) — Fixing common problems
