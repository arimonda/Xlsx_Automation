"""
Creates the Excel template config file: templates/sample_config.xlsx
Run once:  python create_template_config.py
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
SECTION_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
SECTION_FONT = Font(bold=True, size=11)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)


def _style_header(ws, row, num_cols):
    for c in range(1, num_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER


def _auto_width(ws):
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = max((len(str(c.value or "")) for c in col), default=8) + 3
        ws.column_dimensions[letter].width = min(width, 40)


def create_settings_sheet(wb):
    ws = wb.create_sheet("settings")
    ws.append(["Setting", "Value"])
    _style_header(ws, 1, 2)
    settings = [
        ["log_file", "reports/run_log.txt"],
        ["report_file", "reports/run_report.xlsx"],
        ["stop_on_failure", "true"],
        ["debug", "false"],
    ]
    for row in settings:
        ws.append(row)
    _auto_width(ws)


def create_popup_rules_sheet(wb):
    ws = wb.create_sheet("popup_rules")
    headers = ["rule_type", "title_pattern", "match_text", "button", "field_values", "name"]
    ws.append(headers)
    _style_header(ws, 1, len(headers))
    rules = [
        ["security_ok", "", "", "", "", "handle_security"],
        ["enable_editing", "", "", "", "", "handle_protected_view"],
        ["update_links", "", "", "Don't Update", "", "handle_links"],
        ["readonly_edit", "", "", "", "", "handle_readonly"],
        ["save_prompt", "", "", "Don't Save", "", "handle_save_prompt"],
        ["# form_fill example (remove # to enable)", "Login", "", "OK", "Username=admin; Password=secret", "handle_login"],
        ["catch_all", "", "", "", "", "handle_anything_else"],
    ]
    for row in rules:
        ws.append(row)
    _auto_width(ws)


def create_steps_sheet(wb):
    ws = wb.create_sheet("steps")
    headers = ["Keyword", "Param1", "Param2", "Param3", "Param4", "Param5", "Param6", "Description"]
    ws.append(headers)
    _style_header(ws, 1, len(headers))

    steps = [
        # Section: File Operations
        ["# --- FILE OPERATIONS ---", "", "", "", "", "", "", ""],
        ["OPEN_FILE", "data.xlsb", "true", "", "", "", "", "Open file (param2: visible true/false)"],
        ["SELECT_SHEET", "0", "", "", "", "", "", "Select sheet by index (0) or name"],
        ["", "", "", "", "", "", "", ""],

        # Section: Read/Write
        ["# --- READ & WRITE DATA ---", "", "", "", "", "", "", ""],
        ["READ_CELL", "1", "1", "header_val", "", "", "", "Read cell A1, store in ${header_val}"],
        ["LOG", "Header is: ${header_val}", "", "", "", "", "", "Print the variable value"],
        ["WRITE_CELL", "2", "1", "Hello World", "", "", "", "Write to row 2, col 1"],
        ["WRITE_ROW", "3", "Name", "Age", "City", "", "", "Write row at row 3"],
        ["WRITE_ROW", "4", "Alice", "28", "New York", "", "", "Write data row"],
        ["", "", "", "", "", "", "", ""],

        # Section: Formulas & Styling
        ["# --- FORMULAS & STYLING ---", "", "", "", "", "", "", ""],
        ["ADD_FORMULA", "5", "2", "=SUM(B3:B4)", "", "", "", "Add formula at B5"],
        ["STYLE_CELL", "3", "1", "true", "4472C4", "FFFFFF", "", "Bold, blue bg, white text"],
        ["STYLE_CELL", "3", "2", "true", "4472C4", "FFFFFF", "", "Same for col 2"],
        ["AUTO_SIZE", "", "", "", "", "", "", "Auto-resize all columns"],
        ["", "", "", "", "", "", "", ""],

        # Section: Save & Close
        ["# --- SAVE & CLOSE ---", "", "", "", "", "", "", ""],
        ["SAVE_FILE", "", "", "", "", "", "", "Save the workbook"],
        ["CLOSE_FILE", "", "", "", "", "", "", "Close workbook and quit Excel"],
        ["", "", "", "", "", "", "", ""],

        # Section: More Keywords Reference
        ["# --- MORE KEYWORDS (examples) ---", "", "", "", "", "", "", ""],
        ["# READ_RANGE", "1", "1", "10", "5", "my_data", "", "Read block of cells"],
        ["# WRITE_COLUMN", "1", "val1", "val2", "val3", "", "", "Write column of data"],
        ["# CREATE_SHEET", "Summary", "", "", "", "", "", "Create a new sheet"],
        ["# DELETE_SHEET", "OldSheet", "", "", "", "", "", "Delete a sheet"],
        ["# LIST_SHEETS", "", "", "", "", "", "", "Print all sheet names"],
        ["# MERGE_FILES", "f1.xlsx", "f2.xlsx", "f3.xlsx", "merged.xlsx", "", "", "Merge files"],
        ["# SPLIT_FILE", "data.xlsx", "Department", "split_output", "", "", "", "Split by column"],
        ["# FIND_REPLACE", "data.xlsx", "old_val", "new_val", "output.xlsx", "", "", "Find & replace"],
        ["# TO_CSV", "data.xlsx", "data.csv", "", "", "", "", "Export to CSV"],
        ["# CONVERT_FILE", "old.xls", "new.xlsx", "", "", "", "", "Convert format"],
        ["# GENERATE_REPORT", "data.xlsx", "report.xlsx", "Sales Report", "", "", "", "Create report"],
        ["# RUN_MACRO", "Sheet1.MyMacro", "", "", "", "", "", "Run VBA macro"],
        ["# SET_VARIABLE", "today", "2026-02-19", "", "", "", "", "Store a variable"],
        ["# WAIT", "3", "", "", "", "", "", "Pause 3 seconds"],
        ["# POPUP_CLICK", "OK", "", "", "", "", "", "Add popup rule: click OK"],
        ["# POPUP_FILL", "Username", "admin", "", "", "", "", "Add popup rule: fill field"],
        ["# POPUP_SELECT", "Period", "Q1 2026", "", "", "", "", "Add popup rule: pick dropdown"],
        ["# POPUP_CHECK", "Remember me", "", "", "", "", "", "Add popup rule: check box"],
        ["# POPUP_SEND_KEYS", "{ENTER}", "", "", "", "", "", "Add popup rule: send keys"],
    ]

    for row_data in steps:
        r = ws.max_row + 1
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            cell.border = THIN_BORDER
            if val and str(val).startswith("#"):
                cell.fill = SECTION_FILL
                cell.font = SECTION_FONT

    _auto_width(ws)


def main():
    os.makedirs("templates", exist_ok=True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    create_settings_sheet(wb)
    create_popup_rules_sheet(wb)
    create_steps_sheet(wb)
    path = os.path.join("templates", "sample_config.xlsx")
    wb.save(path)
    print(f"Template config created: {path}")
    print("Open it in Excel, edit your steps, and run:")
    print(f"  python run_keywords.py {path}")


if __name__ == "__main__":
    main()
