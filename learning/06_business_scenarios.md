# 06 - Business Scenarios

Real-world automation examples for common `.xlsb`/`.xlsm` business workflows.
Each scenario includes a complete YAML config ready to customize.

---

## Scenario 1: Monthly Report Generation

**Situation:** Every month you open a `.xlsb` reporting tool, enter the
current period, run a macro to refresh data, and save the output.

```yaml
# File: configs/monthly_report.yaml
settings:
  log_file: reports/monthly_log.txt
  report_file: reports/monthly_execution.xlsx
  stop_on_failure: "true"

popup_rules:
  - rule_type: security_ok
    name: handle_security
  - rule_type: enable_editing
    name: handle_protected_view
  - rule_type: update_links
    button: "Update"
    name: update_links
  - rule_type: save_prompt
    button: "Save"
    name: handle_save
  - rule_type: catch_all
    name: fallback

steps:
  - keyword: SET_VARIABLE
    params: ["period", "2024-12"]
    description: "Set the reporting period"

  - keyword: SET_VARIABLE
    params: ["output_dir", "C:\\Reports\\Monthly"]

  - keyword: OPEN_FILE
    params: ["C:\\Tools\\MonthlyReport.xlsb", "true", "true"]

  - keyword: WAIT
    params: ["5"]
    description: "Wait for popups to be handled"

  - keyword: SELECT_SHEET
    params: ["Parameters"]

  - keyword: WRITE_CELL
    params: ["3", "2", "${period}"]
    description: "Enter the reporting period"

  - keyword: RUN_MACRO
    params: ["RefreshAll"]
    description: "Run the refresh macro"

  - keyword: WAIT
    params: ["30"]
    description: "Wait for data refresh to complete"

  - keyword: SELECT_SHEET
    params: ["Summary"]

  - keyword: READ_CELL
    params: ["5", "3", "total_revenue"]

  - keyword: READ_CELL
    params: ["6", "3", "total_expenses"]

  - keyword: LOG
    params: ["Period ${period}: Revenue=${total_revenue}, Expenses=${total_expenses}"]

  - keyword: SAVE_FILE
    params: ["${output_dir}\\Report_${period}.xlsb"]

  - keyword: CLOSE_FILE
```

Run: `python run_keywords.py configs/monthly_report.yaml`

---

## Scenario 2: Data Entry into a Business Application

**Situation:** A `.xlsm` application has a data entry form (VB UserForm).
You need to enter multiple records from a source file.

```yaml
# File: configs/data_entry.yaml
settings:
  log_file: reports/data_entry_log.txt
  report_file: reports/data_entry_report.xlsx
  stop_on_failure: "false"

popup_rules:
  - rule_type: security_ok
    name: security

  # The VB form that pops up for data entry
  - rule_type: form_fill
    title_pattern: "New Record"
    field_values: "Employee ID=EMP001; Name=John Smith; Department=Finance"
    button: "Submit"
    name: fill_record_1

  - rule_type: catch_all
    name: fallback

steps:
  - keyword: OPEN_FILE
    params: ["C:\\Apps\\HR_System.xlsm", "true", "true"]

  - keyword: WAIT
    params: ["5"]

  # Navigate to data entry
  - keyword: SELECT_SHEET
    params: ["DataEntry"]

  # Trigger the entry form via macro
  - keyword: RUN_MACRO
    params: ["OpenEntryForm"]

  - keyword: WAIT
    params: ["3"]
    description: "Wait for VB form to appear"

  # The form_fill popup_rule handles the dialog automatically
  # After submission, enter another record manually:

  - keyword: RUN_MACRO
    params: ["OpenEntryForm"]

  - keyword: WAIT
    params: ["3"]

  # For the second record, use POPUP_FILL keywords directly
  - keyword: POPUP_FILL
    params: ["Employee ID", "EMP002"]

  - keyword: POPUP_FILL
    params: ["Name", "Jane Doe"]

  - keyword: POPUP_FILL
    params: ["Department", "Engineering"]

  - keyword: POPUP_CLICK
    params: ["Submit"]

  - keyword: WAIT
    params: ["2"]

  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

---

## Scenario 3: Multi-File Consolidation

**Situation:** Regional offices send `.xlsb` files. You need to open each,
extract summary data, and consolidate into a master report.

```yaml
# File: configs/consolidation.yaml
settings:
  log_file: reports/consolidation_log.txt
  report_file: reports/consolidation_report.xlsx
  stop_on_failure: "false"

popup_rules:
  - rule_type: security_ok
    name: security
  - rule_type: update_links
    button: "Don't Update"
    name: skip_links
  - rule_type: catch_all
    name: fallback

steps:
  # --- Convert all XLSB to XLSX first (faster processing) ---
  - keyword: CONVERT_FILE
    params: ["C:\\Data\\North.xlsb", "C:\\Data\\North.xlsx"]

  - keyword: CONVERT_FILE
    params: ["C:\\Data\\South.xlsb", "C:\\Data\\South.xlsx"]

  - keyword: CONVERT_FILE
    params: ["C:\\Data\\East.xlsb", "C:\\Data\\East.xlsx"]

  - keyword: CONVERT_FILE
    params: ["C:\\Data\\West.xlsb", "C:\\Data\\West.xlsx"]

  # --- Merge all converted files ---
  - keyword: MERGE_FILES
    params: ["C:\\Data\\North.xlsx", "C:\\Data\\South.xlsx",
             "C:\\Data\\East.xlsx", "C:\\Data\\West.xlsx",
             "C:\\Data\\Consolidated.xlsx"]

  # --- Generate a formatted report ---
  - keyword: GENERATE_REPORT
    params: ["C:\\Data\\Consolidated.xlsx",
             "C:\\Reports\\Regional_Summary.xlsx",
             "Regional Consolidation Report"]

  - keyword: LOG
    params: ["Consolidation complete!"]
```

---

## Scenario 4: Automated Testing of an Excel Application

**Situation:** You have a `.xlsb` business calculator. Before each release,
you need to verify it produces correct results with known inputs.

```yaml
# File: configs/test_calculator.yaml
settings:
  log_file: reports/test_log.txt
  report_file: reports/test_results.xlsx
  stop_on_failure: "false"

popup_rules:
  - rule_type: security_ok
    name: security
  - rule_type: catch_all
    name: fallback

steps:
  - keyword: OPEN_FILE
    params: ["C:\\Apps\\PricingCalculator.xlsb", "true", "true"]

  - keyword: WAIT
    params: ["5"]

  # --- Test Case 1: Standard pricing ---
  - keyword: LOG
    params: ["TEST 1: Standard pricing"]

  - keyword: SELECT_SHEET
    params: ["Calculator"]

  - keyword: WRITE_CELL
    params: ["3", "2", "1000"]
    description: "Enter quantity"

  - keyword: WRITE_CELL
    params: ["4", "2", "Standard"]
    description: "Enter pricing tier"

  - keyword: RUN_MACRO
    params: ["Calculate"]

  - keyword: WAIT
    params: ["3"]

  - keyword: READ_CELL
    params: ["8", "2", "result_1"]

  - keyword: LOG
    params: ["Test 1 result: ${result_1} (expected: 45000)"]

  # --- Test Case 2: Premium pricing ---
  - keyword: LOG
    params: ["TEST 2: Premium pricing"]

  - keyword: WRITE_CELL
    params: ["3", "2", "500"]

  - keyword: WRITE_CELL
    params: ["4", "2", "Premium"]

  - keyword: RUN_MACRO
    params: ["Calculate"]

  - keyword: WAIT
    params: ["3"]

  - keyword: READ_CELL
    params: ["8", "2", "result_2"]

  - keyword: LOG
    params: ["Test 2 result: ${result_2} (expected: 37500)"]

  # --- Test Case 3: Bulk discount ---
  - keyword: LOG
    params: ["TEST 3: Bulk discount"]

  - keyword: WRITE_CELL
    params: ["3", "2", "10000"]

  - keyword: WRITE_CELL
    params: ["4", "2", "Bulk"]

  - keyword: RUN_MACRO
    params: ["Calculate"]

  - keyword: WAIT
    params: ["3"]

  - keyword: READ_CELL
    params: ["8", "2", "result_3"]

  - keyword: LOG
    params: ["Test 3 result: ${result_3} (expected: 380000)"]

  - keyword: CLOSE_FILE
```

---

## Scenario 5: SAP/ERP Data Export Processing

**Situation:** An ERP system exports data to `.xlsb`. You need to open it,
apply transformations, add summary formulas, and email the result.

```yaml
# File: configs/erp_processing.yaml
settings:
  log_file: reports/erp_log.txt
  report_file: reports/erp_report.xlsx
  stop_on_failure: "true"

popup_rules:
  - rule_type: security_ok
    name: security
  - rule_type: enable_editing
    name: protected_view
  - rule_type: update_links
    button: "Don't Update"
    name: links
  - rule_type: catch_all
    name: fallback

steps:
  - keyword: SET_VARIABLE
    params: ["today", "2024-12-15"]

  - keyword: SET_VARIABLE
    params: ["source", "C:\\ERP_Exports\\daily_extract.xlsb"]

  # --- Open and convert ---
  - keyword: CONVERT_FILE
    params: ["${source}", "C:\\Processing\\daily_extract.xlsx"]
    description: "Convert XLSB to XLSX for faster processing"

  - keyword: OPEN_FILE
    params: ["C:\\Processing\\daily_extract.xlsx"]

  # --- Clean up data ---
  - keyword: SELECT_SHEET
    params: ["RawData"]

  - keyword: FIND_REPLACE
    params: ["C:\\Processing\\daily_extract.xlsx", "N/A", "0",
             "C:\\Processing\\daily_clean.xlsx"]

  # --- Add summary ---
  - keyword: OPEN_FILE
    params: ["C:\\Processing\\daily_clean.xlsx"]

  - keyword: SELECT_SHEET
    params: ["RawData"]

  - keyword: CREATE_SHEET
    params: ["Summary"]

  - keyword: SELECT_SHEET
    params: ["Summary"]

  - keyword: WRITE_ROW
    params: ["1", "Metric", "Value"]

  - keyword: WRITE_CELL
    params: ["2", "1", "Total Records"]

  - keyword: ADD_FORMULA
    params: ["2", "2", "=COUNTA(RawData!A:A)-1"]

  - keyword: WRITE_CELL
    params: ["3", "1", "Total Amount"]

  - keyword: ADD_FORMULA
    params: ["3", "2", "=SUM(RawData!E:E)"]

  - keyword: WRITE_CELL
    params: ["4", "1", "Report Date"]

  - keyword: WRITE_CELL
    params: ["4", "2", "${today}"]

  - keyword: STYLE_CELL
    params: ["1", "1", "true", "2F5496", "FFFFFF"]

  - keyword: STYLE_CELL
    params: ["1", "2", "true", "2F5496", "FFFFFF"]

  - keyword: AUTO_SIZE

  - keyword: SAVE_FILE
    params: ["C:\\Reports\\Daily_Summary_${today}.xlsx"]

  - keyword: CLOSE_FILE

  - keyword: LOG
    params: ["ERP processing complete for ${today}"]
```

---

## Scenario 6: Handling Complex VB Forms (with Fallbacks)

**Situation:** A `.xlsb` application shows a custom VB login form with
unidentifiable controls (owner-drawn buttons, no text).

```yaml
# File: configs/complex_vb_app.yaml
settings:
  log_file: reports/vb_app_log.txt
  report_file: reports/vb_app_report.xlsx
  stop_on_failure: "true"

popup_rules:
  - rule_type: security_ok
    name: security

  # Password dialog with identifiable fields
  - rule_type: form_fill
    title_pattern: "Authentication"
    field_values: "Username=automation_user; Password=Secure123!"
    button: "Login"
    name: handle_login

  # VB form with unidentifiable OK button — use coordinates
  - rule_type: click_at
    title_pattern: "Processing Complete"
    x_offset: 180
    y_offset: 120
    name: click_ok_on_complete

  # Another VB form — use image matching
  - rule_type: image_click
    title_pattern: "Approval Required"
    image_path: "images/approve_button.png"
    name: click_approve

  - rule_type: catch_all
    name: fallback

steps:
  - keyword: OPEN_FILE
    params: ["C:\\Apps\\BusinessTool.xlsb", "true", "true"]

  - keyword: WAIT
    params: ["5"]
    description: "Login popup handled by popup_rules"

  - keyword: SELECT_SHEET
    params: ["Dashboard"]

  - keyword: RUN_MACRO
    params: ["StartProcessing"]

  - keyword: WAIT
    params: ["15"]
    description: "'Processing Complete' popup handled by click_at rule"

  - keyword: RUN_MACRO
    params: ["SubmitForApproval"]

  - keyword: WAIT
    params: ["5"]
    description: "'Approval Required' popup handled by image_click rule"

  - keyword: READ_CELL
    params: ["2", "5", "status"]

  - keyword: LOG
    params: ["Final status: ${status}"]

  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

---

## Scenario 7: Batch Processing Multiple XLSB Files

**Situation:** Process all `.xlsb` files in a folder with the same steps.

Since the keyword engine doesn't have native looping, handle this with
a simple wrapper or by listing files explicitly:

```yaml
# File: configs/batch_process.yaml
settings:
  log_file: reports/batch_log.txt
  report_file: reports/batch_report.xlsx
  stop_on_failure: "false"

popup_rules:
  - rule_type: security_ok
    name: security
  - rule_type: catch_all
    name: fallback

steps:
  # --- File 1 ---
  - keyword: OPEN_FILE
    params: ["C:\\Batch\\file_001.xlsb", "false", "true"]
  - keyword: SELECT_SHEET
    params: ["Data"]
  - keyword: READ_CELL
    params: ["1", "1", "file1_total"]
  - keyword: CLOSE_FILE

  # --- File 2 ---
  - keyword: OPEN_FILE
    params: ["C:\\Batch\\file_002.xlsb", "false", "true"]
  - keyword: SELECT_SHEET
    params: ["Data"]
  - keyword: READ_CELL
    params: ["1", "1", "file2_total"]
  - keyword: CLOSE_FILE

  # --- File 3 ---
  - keyword: OPEN_FILE
    params: ["C:\\Batch\\file_003.xlsb", "false", "true"]
  - keyword: SELECT_SHEET
    params: ["Data"]
  - keyword: READ_CELL
    params: ["1", "1", "file3_total"]
  - keyword: CLOSE_FILE

  # --- Summary ---
  - keyword: LOG
    params: ["File 1: ${file1_total}"]
  - keyword: LOG
    params: ["File 2: ${file2_total}"]
  - keyword: LOG
    params: ["File 3: ${file3_total}"]
```

**Tip:** For large batches, use the `CONVERT_FILE` keyword first to
convert all XLSB files to XLSX, then use `MERGE_FILES` to combine them.

---

## Next

- [07 - Troubleshooting](07_troubleshooting.md) — Fixing common problems
