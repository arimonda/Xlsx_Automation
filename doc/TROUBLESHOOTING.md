# XL Automation — Troubleshooting Guide

Organized by symptom. Find your error, follow the diagnosis steps, apply
the fix.

---

## Table of Contents

1. [Installation Errors](#1-installation-errors)
2. [Startup and Import Errors](#2-startup-and-import-errors)
3. [COM and Excel Connection Errors](#3-com-and-excel-connection-errors)
4. [File Open/Save Errors](#4-file-opensave-errors)
5. [Popup Handling Problems](#5-popup-handling-problems)
6. [Keyword Execution Failures](#6-keyword-execution-failures)
7. [Recording Problems](#7-recording-problems)
8. [Config File Errors](#8-config-file-errors)
9. [Performance Issues](#9-performance-issues)
10. [Scheduled Task / Unattended Run Issues](#10-scheduled-task--unattended-run-issues)
11. [Environment and Deployment Issues](#11-environment-and-deployment-issues)
12. [Diagnostic Tools Quick Reference](#12-diagnostic-tools-quick-reference)
13. [Error Code Reference](#13-error-code-reference)

---

## 1. Installation Errors

### 1.1 `pip: command not found` / `pip is not recognized`

**Cause:** Python is not on your system PATH.

**Fix:**
```
python -m pip install -r requirements.txt
```

If that doesn't work, reinstall Python and check "Add Python to PATH"
during installation.

---

### 1.2 `ERROR: Could not install packages due to an EnvironmentError: [WinError 5]`

**Cause:** Permission denied.

**Fix (option A):** Run Command Prompt as Administrator.

**Fix (option B):** Install to user site:
```
pip install --user -r requirements.txt
```

---

### 1.3 `ModuleNotFoundError: No module named 'win32com'`

**Cause:** `pywin32` not installed or post-install step not run.

**Fix:**
```
pip install pywin32
python -m pywin32_postinstall -install
```

Then restart your command prompt / IDE.

---

### 1.5 `ImportError: DLL load failed while importing win32api`

**Cause:** Python architecture mismatch (32-bit Python with 64-bit pywin32
or vice versa).

**Diagnosis:**
```
python -c "import struct; print(struct.calcsize('P') * 8, 'bit')"
```

**Fix:** Reinstall pywin32 matching your Python architecture:
```
pip uninstall pywin32
pip install pywin32
```

---

### 1.6 `pip install pywinauto` fails with build errors

**Cause:** Missing Visual C++ Build Tools.

**Fix (option A):** Install pre-built wheel:
```
pip install pywinauto --only-binary :all:
```

**Fix (option B):** Install Visual C++ Build Tools from
[visualstudio.microsoft.com](https://visualstudio.microsoft.com/visual-cpp-build-tools/).

---

## 2. Startup and Import Errors

### 2.1 `ModuleNotFoundError: No module named 'xl_automation'`

**Cause:** Running from the wrong directory.

**Fix:** Navigate to the project root:
```
cd C:\path\to\Xlsx_Automation
python run_keywords.py --help
```

The `xl_automation/` folder must be in the same directory as
`run_keywords.py`.

---

### 2.2 `ModuleNotFoundError: No module named 'openpyxl'`

**Fix:**
```
pip install -r requirements.txt
```

---

### 2.3 `SyntaxError: invalid syntax` when running on Python 2

**Cause:** Using Python 2 instead of 3.

**Diagnosis:**
```
python --version
```

**Fix:** Install Python 3.8+ and use `python3` or update your PATH.

---

## 3. COM and Excel Connection Errors

### 3.1 `com_error: (-2147352567, 'Exception occurred', ...)`

**Diagnosis checklist:**

1. **Is Excel running?** Check Task Manager for `EXCEL.EXE` processes.
2. **Is the file locked?** Close any other programs using the file.
3. **Are there ghost processes?** Kill all Excel instances:
   ```
   taskkill /F /IM EXCEL.EXE
   ```
4. **Is the file path valid?** Use full paths with double backslashes:
   ```yaml
   params: ["C:\\Users\\John\\Documents\\report.xlsb"]
   ```

---

### 3.2 `AttributeError: 'NoneType' object has no attribute 'Name'`

**Cause:** Trying to access a workbook or sheet that isn't open.

**Diagnosis:** Check the execution report — did `OPEN_FILE` succeed?

**Fix:**
- Verify the file path is correct and the file exists
- Make sure `OPEN_FILE` runs before any other file operation
- Check that COM is available: `use_com=true` in `OPEN_FILE` params

---

### 3.3 Excel opens but immediately crashes

**Diagnosis:**
1. Open the file manually in Excel — does it work?
2. Try opening in Excel Safe Mode: `excel.exe /safe`
3. Check if add-ins are causing the crash

**Fix:**
- Repair the file (File → Open → Browse → select file → arrow on Open → Open and Repair)
- Disable problematic add-ins
- Add a `WAIT` step after `OPEN_FILE` to give Excel time to initialize

---

### 3.4 COM object hangs — Excel won't quit

**Cause:** An unsaved changes dialog is blocking, or COM references aren't
being released.

**Immediate fix:**
```
taskkill /F /IM EXCEL.EXE
```

**Permanent fix:** Add these to your config:
```yaml
popup_rules:
  - rule_type: save_prompt
    button: "Don't Save"
    name: handle_save

steps:
  # ... your steps ...
  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

---

### 3.5 `pywintypes.com_error: (-2147023170, 'The remote procedure call failed')`

**Cause:** Excel process died mid-operation (crash, timeout, or killed
externally).

**Fix:**
1. Kill all Excel: `taskkill /F /IM EXCEL.EXE`
2. Re-run the automation
3. Add `WAIT` steps between heavy operations
4. Set `visible=true` to watch what's happening

---

### 3.6 `Excel.Application` dispatch fails silently

**Cause:** DCOM permissions or registry corruption.

**Diagnosis:**
```
python -c "import win32com.client; app = win32com.client.Dispatch('Excel.Application'); print('OK:', app.Version); app.Quit()"
```

**Fix:**
1. Run `dcomcnfg` → Component Services → DCOM Config → Microsoft Excel Application
2. Verify launch and access permissions include your user
3. Or repair Office installation

---

## 4. File Open/Save Errors

### 4.1 `FileNotFoundError: [Errno 2] No such file or directory`

**Diagnosis:**
```
python -c "import os; print(os.path.exists(r'C:\path\to\file.xlsb'))"
```

**Fix:**
- Use absolute paths in your config
- Check for typos in the filename
- Verify the drive letter and directory exist

---

### 4.2 `PermissionError: [Errno 13] Permission denied`

**Causes:**
- File is open in another program (Excel, another automation)
- File is on a read-only share
- File is in a protected system directory

**Fix:**
1. Close the file in all other programs
2. Close any orphaned Excel processes: `taskkill /F /IM EXCEL.EXE`
3. Copy the file to a local writable directory

---

### 4.3 Save fails with `Cannot save file that was opened as read-only`

**Cause:** File opened with `read_only=True` or a read-only popup was
dismissed incorrectly.

**Fix:** Add a `readonly_edit` popup rule:
```yaml
popup_rules:
  - rule_type: readonly_edit
    name: handle_readonly
```

---

### 4.4 `.xlsb` file opens but data reads are empty

**Cause:** The sheet name doesn't match, or the data is in a different
sheet than expected.

**Diagnosis:** Add these steps:
```yaml
- keyword: LIST_SHEETS
- keyword: SELECT_SHEET
  params: ["0"]
- keyword: READ_CELL
  params: ["1", "1", "test"]
- keyword: LOG
  params: ["Cell A1 = ${test}"]
```

---

## 5. Popup Handling Problems

### 5.1 Popup appears but isn't handled

**Diagnosis decision tree:**

```
Popup not handled
  │
  ├── Is PopupHandler running?
  │     └── Check: Is file opened with use_com=true?
  │           └── No → Add use_com=true to OPEN_FILE
  │
  ├── Does the title match your rule?
  │     └── Run: python run_keywords.py --inspect --excel
  │     └── Compare actual title with your title_pattern regex
  │
  ├── Is it from the right process?
  │     └── Check: Does the popup belong to your Excel PID?
  │     └── Third-party popups aren't matched by default
  │
  └── Timing issue?
        └── Popup appears BEFORE handler starts
        └── Fix: Add WAIT step before trigger, or start handler earlier
```

**Quick fix:** Add a `catch_all` rule:
```yaml
popup_rules:
  - rule_type: catch_all
    name: safety_net
```

---

### 5.2 Security dialog keeps reappearing

**Cause:** Multiple distinct security dialogs appear in sequence.

**Fix:** Stack multiple rules:
```yaml
popup_rules:
  - rule_type: security_ok
    name: security_1
  - rule_type: enable_editing
    name: protected_view
  - rule_type: click_button
    title_pattern: ".*"
    button: "Enable Content"
    name: enable_content
  - rule_type: click_button
    title_pattern: ".*"
    button: "Enable Macros"
    name: enable_macros
```

---

### 5.3 CLICK_AT clicks the wrong position

**Causes and fixes:**

| Cause | Fix |
|---|---|
| DPI scaling changed | Set display to 100% scaling, re-record |
| Screen resolution changed | Re-record at current resolution |
| Dialog size varies | Switch to `IMAGE_CLICK` (resolution-independent) |
| Wrong dialog matched | Make `title_pattern` more specific |

**How to re-find coordinates:**
```
python run_keywords.py --inspect --excel --screenshot
```

Look for the `x_offset` and `y_offset` values in the control listing.

---

### 5.4 IMAGE_CLICK doesn't find a match

**Causes and fixes:**

| Cause | Fix |
|---|---|
| Image file not found | Check the `image_path` is correct |
| Screenshot resolution differs | Retake at current resolution |
| Image cropped too tightly | Include more surrounding pixels |
| Theme/color changed | Retake with current theme |
| Pillow not installed | `pip install Pillow` |

**How to capture a reference image:**
1. `python run_keywords.py --inspect --excel --screenshot`
2. Open the saved screenshot from `debug_screenshots/`
3. Crop just the button region
4. Save as PNG in your project
5. Reference it in your config

---

### 5.5 `POPUP_FILL` types into the wrong field

**Cause:** Field label matching is ambiguous (multiple fields match).

**Fix:** Use a more specific label, or use `POPUP_SEND_KEYS` with Tab
navigation:
```yaml
- keyword: POPUP_SEND_KEYS
  params: ["{TAB}{TAB}my_value{TAB}another_value{ENTER}"]
```

---

### 5.6 VB form has no identifiable controls at all

**Diagnosis:** Press Ctrl+Shift+D during recording, or run:
```
python run_keywords.py --inspect --excel --screenshot
```

If ALL controls show as UNIDENTIFIABLE:

**Fix (in order of preference):**
1. Use `CLICK_AT` with coordinates from the inspector
2. Use `IMAGE_CLICK` with cropped screenshots
3. Use `POPUP_SEND_KEYS` with Tab+Enter sequences
4. Ask the VBA developer to add proper control names

---

## 6. Keyword Execution Failures

### 6.1 `Unknown keyword: XXXX`

**Cause:** Typo in keyword name.

**Fix:** Check spelling. Run `python run_keywords.py --keywords` for the
full list. Keywords are case-insensitive but must match exactly.

---

### 6.2 `IndexError: list index out of range`

**Cause:** Missing required parameters.

**Diagnosis:** Check the keyword reference for required params.

**Example fix:**
```yaml
# WRONG — missing col
- keyword: WRITE_CELL
  params: ["1", "Hello"]

# CORRECT
- keyword: WRITE_CELL
  params: ["1", "1", "Hello"]
```

---

### 6.3 `ValueError: invalid literal for int() with base 10`

**Cause:** A parameter that should be a number contains text.

**Example fix:**
```yaml
# WRONG — params are in wrong order
- keyword: WRITE_CELL
  params: ["Hello", "1", "1"]

# CORRECT — row, col, value
- keyword: WRITE_CELL
  params: ["1", "1", "Hello"]
```

---

### 6.4 `RUN_MACRO requires COM mode`

**Cause:** File opened without COM.

**Fix:**
```yaml
- keyword: OPEN_FILE
  params: ["file.xlsm", "true", "true"]
  #                               ^^^^ must be true
```

---

### 6.5 Variables not resolving — `${var}` appears literally

**Cause:** Variable not set before use, or typo in name.

**Diagnosis:** Add `LOG` to check:
```yaml
- keyword: SET_VARIABLE
  params: ["my_var", "Hello"]
- keyword: LOG
  params: ["my_var is: ${my_var}"]
```

Variable names are case-sensitive. `${MyVar}` ≠ `${myvar}`.

---

### 6.6 Step shows PASS but data wasn't written

**Cause:** Sheet wasn't selected, or file wasn't saved.

**Fix:** Always explicitly select sheet and save:
```yaml
- keyword: OPEN_FILE
  params: ["file.xlsx"]
- keyword: SELECT_SHEET
  params: ["Sheet1"]
- keyword: WRITE_CELL
  params: ["1", "1", "Hello"]
- keyword: SAVE_FILE
- keyword: CLOSE_FILE
```

---

## 7. Recording Problems

### 7.1 Cell edits not captured

**Cause:** The recorder detects edits when you **leave the cell**. If you
type and stop recording immediately, the last edit is missed.

**Fix:**
- Press Enter or Tab after every edit
- Click another cell before stopping
- Work at a steady pace (polling is every 0.5s)

---

### 7.2 Too many duplicate SELECT_SHEET steps

**Cause:** Browsing sheets while looking at data.

**Fix:** Edit the generated config — remove unnecessary sheet switches.
The recorder already deduplicates consecutive identical ones.

---

### 7.3 Recording captures wrong file paths

**Cause:** Recorder uses `ActiveWorkbook.FullName` (absolute path).

**Fix:** Edit the config to use relative paths or variables:
```yaml
# Replace absolute with variable
- keyword: SET_VARIABLE
  params: ["data_dir", "C:\\Data"]
- keyword: OPEN_FILE
  params: ["${data_dir}\\report.xlsb", "true", "true"]
```

---

### 7.4 Popup click recorded as CLICK_AT instead of POPUP_CLICK

**Cause:** The button had no readable text label.

**This is expected.** The recorder falls back to coordinates when text
isn't available. Review the CLICK_AT step and:

1. Keep it as-is (works if resolution doesn't change)
2. Replace with IMAGE_CLICK for resolution independence
3. Replace with POPUP_SEND_KEYS if the button is keyboard-accessible

---

### 7.5 Recorder hangs on startup

**Cause:** COM initialization failed or another Excel instance is blocking.

**Fix:**
1. Kill all Excel: `taskkill /F /IM EXCEL.EXE`
2. Wait 5 seconds
3. Try again

---

### 7.6 `Ctrl+Shift+Q` doesn't stop recording

**Cause:** Focus is on Excel, or another app has registered the same
hotkey. The recorder uses `win32api.RegisterHotKey` (no global hooks).

**Fix:**
- Click on the command prompt window, then press Ctrl+Shift+Q
- If still stuck: close the command prompt (this kills the recorder)
- Ensure no other application is using Ctrl+Shift+Q

---

## 8. Config File Errors

### 8.1 YAML parse error — `yaml.scanner.ScannerError`

**Common causes:**

| Error | Fix |
|---|---|
| Tabs instead of spaces | YAML requires spaces for indentation |
| Missing quotes around special values | Quote values with `:`, `{`, `}`, `[`, `]`, `#` |
| Incorrect indentation | All items at the same level must align |

**Example of correct YAML:**
```yaml
steps:
  - keyword: WRITE_CELL
    params: ["1", "1", "Value with: colon"]
    description: "Colons in values need quotes"
```

---

### 8.2 Excel config not loading — wrong sheet names

**Cause:** Sheet names must be exactly: `settings`, `steps`, `popup_rules` (lowercase).

**Fix:** Rename your sheets, or generate a fresh template:
```
python run_keywords.py --create-template
```

---

### 8.3 Excel config: columns not recognized

**Cause:** Column headers must include `Keyword`, `Param1`, `Param2`, etc.

**Fix:** First row must be headers. Data starts at row 2. Use the template
as a reference.

---

### 8.4 `UnicodeDecodeError` when loading config

**Cause:** File not saved as UTF-8.

**Fix:** Open in Notepad → Save As → Encoding: UTF-8.

---

## 9. Performance Issues

### 9.1 Automation is very slow

**Diagnosis checklist:**

| Check | Fix |
|---|---|
| `visible=true`? | Set to `false` for production |
| Large WAIT values? | Reduce to minimum needed |
| File >50MB? | Convert .xlsb to .xlsx first |
| Screen updating? | Auto-disabled in hidden mode |
| Many COM calls? | Batch reads with READ_RANGE |

---

### 9.2 Memory usage grows steadily

**Cause:** COM objects not released.

**Fix:**
- Always end with `CLOSE_FILE`
- Don't open multiple files simultaneously
- Kill orphaned Excel processes between runs

---

### 9.3 Keyword engine startup is slow

**Cause:** Importing pywin32 and pywinauto takes time on first load.

**Fix:** This is normal (2-5 seconds). Subsequent runs in the same
Python process are faster.

---

## 10. Scheduled Task / Unattended Run Issues

### 10.1 Task runs manually but fails when scheduled

**Diagnosis checklist:**

- [ ] Task set to "Run only when user is logged on"
- [ ] "Start in" directory set to the project root
- [ ] User account has Excel installed and licensed
- [ ] No other Excel instances running at trigger time
- [ ] File paths are absolute (not relative to a different CWD)

---

### 10.2 COM fails with "interactive desktop required"

**Cause:** Task Scheduler running without a desktop session.

**Fix:** Configure the task:
- General tab → "Run only when user is logged on"
- Do NOT use "Run whether user is logged on or not"

For always-on servers: set up auto-login for the service account.

---

### 10.3 CLICK_AT fails in scheduled runs

**Cause:** Screen resolution or DPI differs from when recorded.

**Fix:**
- Lock the display settings (resolution + 100% DPI scaling)
- Switch to `IMAGE_CLICK` or `POPUP_SEND_KEYS` (less resolution-sensitive)
- Or convert the file to `.xlsx` and avoid COM/popups entirely

---

### 10.4 Task runs but produces empty output

**Cause:** Working directory is wrong — config and files can't be found.

**Fix:** Set "Start in" to the project root directory in Task Scheduler.
Use absolute paths in your config.

---

## 11. Environment and Deployment Issues

### 11.1 Works on my machine, fails on the server

**Server checklist:**
- [ ] Python 3.8+ installed (same architecture: 32 or 64 bit)
- [ ] All packages from `requirements.txt` installed
- [ ] Microsoft Excel installed and activated
- [ ] Excel Trust Center: macros enabled, protected view disabled
- [ ] User running the automation has permission to launch Excel
- [ ] File paths are valid on the server
- [ ] Network shares are mapped with the same drive letters

---

### 11.2 Different Excel version causes errors

**Cause:** COM API differences between Excel versions.

**Fix:** The framework targets Excel 2016+. If using an older version:
- Test manually first
- Avoid features that require newer Excel (e.g., dynamic arrays)
- Check that macro code is compatible

---

### 11.3 Anti-virus blocks automation

**Cause:** Anti-virus flags COM automation as suspicious.

**Fix:**
- Add the project folder to anti-virus exclusions
- Add `python.exe` to the whitelist
- Contact your IT team to approve the automation

---

## 12. Diagnostic Tools Quick Reference

### View all keywords

```
python run_keywords.py --keywords
```

### Inspect live dialogs

```
python run_keywords.py --inspect --excel
```

With screenshots:
```
python run_keywords.py --inspect --excel --screenshot
```

Continuous watch:
```
python run_keywords.py --inspect --excel --watch
```

### Debug during recording

Press **Ctrl+Shift+D** while recording to:
- Print all visible dialog controls
- Save screenshots to `debug_screenshots/`
- Generate YAML rule suggestions

### In-config debugging

```yaml
- keyword: INSPECT_POPUP
  description: "Dump all dialog info to log"

- keyword: SCREENSHOT
  params: ["debug_output"]
  description: "Save dialog screenshots"

- keyword: LOG
  params: ["Current value: ${my_var}"]

- keyword: LIST_SHEETS
  description: "Print all sheet names"
```

### Enable verbose logging

```yaml
settings:
  debug: "true"
  log_file: "reports/debug_log.txt"
```

### Check COM connectivity

```
python -c "import win32com.client; app = win32com.client.Dispatch('Excel.Application'); print('Excel version:', app.Version); app.Quit()"
```

### Check Python architecture

```
python -c "import struct; print(struct.calcsize('P') * 8, 'bit')"
```

### Kill orphaned Excel processes

```
taskkill /F /IM EXCEL.EXE
```

---

## 13. Error Code Reference

### COM Error Codes

| HRESULT | Meaning | Common Fix |
|---|---|---|
| `-2147352567` | General exception | File locked, path invalid, or Excel busy |
| `-2147023170` | RPC call failed | Excel crashed — kill and retry |
| `-2147417848` | Application busy | Add WAIT step, reduce automation speed |
| `-2147352570` | Type mismatch | Wrong parameter type to macro |
| `-2146827284` | Macro not found | Check macro name spelling |
| `-2147024891` | Access denied | Check file/folder permissions |

### Python Error Types

| Error | Meaning | Common Fix |
|---|---|---|
| `FileNotFoundError` | File doesn't exist | Check path |
| `PermissionError` | File locked or read-only | Close other programs |
| `IndexError` | Missing keyword parameter | Check param count |
| `ValueError` | Wrong parameter type | Check param order |
| `TimeoutError` | WAIT_POPUP timed out | Increase timeout or check popup title |
| `ImportError` | Missing package | `pip install -r requirements.txt` |
| `com_error` | COM communication failed | See COM error codes above |

### Execution Report Status

| Status | Meaning | Action |
|---|---|---|
| `PASS` | Step completed successfully | None |
| `FAIL` | Step threw an exception | Check `detail` column for the error message |

---

*For usage guidance, see [USER_GUIDE.md](USER_GUIDE.md)*  
*For complete reference, see [USER_MANUAL.md](USER_MANUAL.md)*  
*For architecture details, see [ARCHITECTURE.md](ARCHITECTURE.md)*
