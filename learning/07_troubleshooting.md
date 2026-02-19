# 07 - Troubleshooting

Common problems and their solutions when automating `.xlsb`/`.xlsm`
business applications.

---

## Installation Issues

### Problem: `ModuleNotFoundError: No module named 'win32com'`

**Cause:** `pywin32` not installed or not configured properly.

**Fix:**
```bash
pip install pywin32
python -m pywin32_postinstall -install
```

Restart your command prompt after installation.

### Problem: `ImportError: pywinauto requires ...`

**Fix:**
```bash
pip install pywinauto
```

### Problem: `pip install` fails with permission errors

**Fix:** Run command prompt as Administrator, or use:
```bash
pip install --user -r requirements.txt
```

---

## Excel COM Issues

### Problem: `com_error: (-2147352567, 'Exception occurred')`

**Causes and fixes:**

1. **Excel is already running:** Close all Excel instances first
   ```bash
   taskkill /F /IM EXCEL.EXE
   ```

2. **File is locked by another process:** Check Task Manager for
   background Excel processes.

3. **File path contains special characters:** Use raw strings or
   double backslashes:
   ```yaml
   params: ["C:\\Users\\John\\My Files\\report.xlsb"]
   ```

### Problem: Excel opens but immediately crashes

**Cause:** Corrupted file or incompatible add-ins.

**Fix:**
1. Open the file manually in Excel to verify it works
2. Try with add-ins disabled: open Excel in safe mode first
3. Use the repair load option (the framework tries this automatically)

### Problem: `AttributeError: 'NoneType' object has no attribute 'Name'`

**Cause:** No workbook is open when trying to access it.

**Fix:** Make sure `OPEN_FILE` runs successfully before any other step.
Check the log for errors on the `OPEN_FILE` step.

### Problem: COM object hangs / Excel doesn't quit

**Cause:** Unsaved changes prompt blocking quit, or circular COM reference.

**Fix:**
1. Always end with `CLOSE_FILE`
2. Add `SAVE_FILE` before `CLOSE_FILE`
3. Add a save_prompt popup rule:
   ```yaml
   popup_rules:
     - rule_type: save_prompt
       button: "Don't Save"
       name: handle_save
   ```
4. Kill lingering processes: `taskkill /F /IM EXCEL.EXE`

---

## Popup Handling Issues

### Problem: Popup appears but isn't handled

**Diagnosis:**
1. Run the inspector:
   ```bash
   python run_keywords.py --inspect --excel
   ```
2. Check the dialog's class name and title
3. Verify your popup_rules match the title pattern

**Common causes:**
- Title pattern doesn't match (check exact spelling)
- Wrong `rule_type`
- The popup is from a **different process** (not the Excel you opened)
- The popup appears **before** the PopupHandler starts

**Fix for timing:** Add a `WAIT` step before the action that triggers popups.

### Problem: Security dialog keeps reappearing

**Cause:** The Trust Center settings revert, or a different security
dialog appears each time.

**Fix:** Use multiple security rules:
```yaml
popup_rules:
  - rule_type: security_ok
    name: macro_security
  - rule_type: enable_editing
    name: protected_view
  - rule_type: click_button
    title_pattern: ".*"
    button: "Enable Content"
    name: enable_content
```

### Problem: VB form buttons have no text (CLICK_AT recorded)

**Diagnosis:** Press **Ctrl+Shift+D** during recording to see coordinates.

**Fix options:**

1. **Coordinate click** (most reliable):
   ```yaml
   popup_rules:
     - rule_type: click_at
       title_pattern: "Form Title"
       x_offset: 150
       y_offset: 85
       name: click_vb_button
   ```

2. **Image click** (resolution-independent):
   ```yaml
   popup_rules:
     - rule_type: image_click
       title_pattern: "Form Title"
       image_path: "images/button.png"
       name: click_by_image
   ```

3. **Send keys** (if the button has keyboard focus):
   ```yaml
   - keyword: POPUP_SEND_KEYS
     params: ["{ENTER}"]
   ```

### Problem: CLICK_AT clicks the wrong spot

**Causes:**
- Screen resolution changed since coordinates were recorded
- Dialog size changed (e.g., different DPI scaling)
- Excel window position moved

**Fix:**
1. Re-record the coordinates at the current resolution
2. Use `IMAGE_CLICK` instead (resolution-independent)
3. Ensure consistent DPI settings (100% recommended)

---

## Recording Issues

### Problem: Cell edits not captured

**Cause:** The recorder detects edits when you **leave a cell**. If you
type and immediately stop recording, the last edit may be missed.

**Fix:**
- Press Enter or Tab after each edit
- Click a different cell after typing
- Work slightly slower — the polling interval is 0.5 seconds

### Problem: Too many duplicate steps in recording

**Cause:** Switching between sheets while browsing generates many
`SELECT_SHEET` entries.

**Fix:** Edit the generated config and remove unnecessary steps.
The recorder already deduplicates consecutive identical steps.

### Problem: Recording captures wrong file path

**Cause:** The recorder uses the full path from `ActiveWorkbook.FullName`.

**Fix:** Edit the path in the generated config to use a relative path
or variable:
```yaml
# Before (absolute path from recording)
- keyword: OPEN_FILE
  params: ["C:\\Users\\John\\Desktop\\temp\\report.xlsb", "true"]

# After (variable-based)
- keyword: SET_VARIABLE
  params: ["data_dir", "C:\\Data"]

- keyword: OPEN_FILE
  params: ["${data_dir}\\report.xlsb", "true"]
```

---

## Keyword Engine Issues

### Problem: `Unknown keyword: XXXX`

**Fix:** Check spelling. Keywords are case-insensitive in YAML but
must match exactly. Run `python run_keywords.py --keywords` to see
all valid keywords.

### Problem: `IndexError: list index out of range`

**Cause:** Missing required parameters.

**Fix:** Check the keyword reference for required params:
```yaml
# Wrong (missing col parameter)
- keyword: WRITE_CELL
  params: ["1", "Hello"]

# Correct
- keyword: WRITE_CELL
  params: ["1", "1", "Hello"]
```

### Problem: Variables not resolving (`${var}` appears literally)

**Cause:** Variable not set before use, or typo in variable name.

**Fix:**
```yaml
# SET_VARIABLE must come before its use
- keyword: SET_VARIABLE
  params: ["my_var", "Hello"]

- keyword: LOG
  params: ["Value is: ${my_var}"]
  # Output: "Value is: Hello"
```

### Problem: Excel config (.xlsx) not loading

**Causes:**
- Sheet names must be exactly: `settings`, `steps`, `popup_rules`
- Column headers must include: `Keyword`, `Param1`, `Param2`, etc.
- First row must be headers, data starts at row 2

**Fix:** Generate a fresh template:
```bash
python run_keywords.py --create-template
```
Then model your config after `templates/sample_config.xlsx`.

---

## Performance Issues

### Problem: Automation is very slow

**Fixes:**
1. Use `visible=false` for production runs
2. Convert XLSB to XLSX first (`CONVERT_FILE`), then process with openpyxl
3. Reduce `WAIT` durations to minimum needed
4. Disable screen updating (automatic in COM mode)

### Problem: Memory usage grows over time

**Cause:** COM objects not being released.

**Fix:** Always end with `CLOSE_FILE`. If processing many files in
sequence, close each before opening the next.

---

## Environment Issues

### Problem: Works on my machine but not on the server

**Checklist:**
- [ ] Python 3.8+ installed
- [ ] All packages from `requirements.txt` installed
- [ ] Microsoft Excel installed (required for COM)
- [ ] Excel is licensed and activated
- [ ] No Excel instances already running
- [ ] File paths are valid on the server
- [ ] User account has permissions to run COM (may need to run as specific user)

### Problem: Scheduled task (Task Scheduler) fails

**Common issues:**
1. **No desktop session:** COM requires an interactive desktop.
   Configure the task to "Run only when user is logged on".
2. **Different user profile:** Trust Center settings are per-user.
   Log in as the service account and configure Excel trust settings.
3. **Screen resolution:** If using CLICK_AT, ensure consistent resolution.

---

## Getting Help

1. **Check the log file** — detailed step-by-step execution
2. **Check the report file** — PASS/FAIL status per step
3. **Use INSPECT_POPUP** — dumps dialog info when popup handling fails
4. **Use Ctrl+Shift+D** — snapshots dialogs during recording
5. **Run with `debug: "true"`** in settings for verbose logging:
   ```yaml
   settings:
     debug: "true"
   ```
