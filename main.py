"""
Main script for Excel Automation
Provides a simple command-line interface for common operations
Supports .xlsx, .xls, and .xlsb formats
"""

import sys
import os
from xl_automation import (
    ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter,
    _HAS_WIN32COM, _HAS_PYXLSB
)
import pandas as pd


def print_menu():
    """Display main menu"""
    print("\n" + "=" * 60)
    print("Excel Automation Tool  (xlsx / xls / xlsb)")
    print("=" * 60)
    com_status = "YES" if _HAS_WIN32COM else "NO (pip install pywin32)"
    print(f"  COM/XLSB write support: {com_status}")
    print("\n1.  Create New Excel File")
    print("2.  Read Excel File (.xlsx/.xls/.xlsb)")
    print("3.  Modify Existing File (.xlsx/.xls/.xlsb)")
    print("4.  Merge Multiple Files")
    print("5.  Split File by Column")
    print("6.  Convert XLS to XLSX")
    print("7.  Convert Excel to CSV")
    print("8.  Find and Replace")
    print("9.  Generate Report")
    print("10. Convert XLSB to XLSX")
    print("11. Run Keyword Config (no coding needed!)")
    print("12. Record Excel Actions (record & replay!)")
    print("13. Run Example: Basic Operations")
    print("14. Run Example: Bulk Operations")
    print("15. Run Example: Reporting")
    print("0.  Exit")
    print("\n" + "=" * 60)


def create_new_file():
    """Create a new Excel file with user input"""
    print("\n--- Create New Excel File ---")
    filename = input("Enter filename (e.g., myfile.xlsx or myfile.xlsb): ").strip()
    
    if not filename.endswith(('.xlsx', '.xls', '.xlsb', '.xlsm')):
        filename += '.xlsx'
    
    excel = ExcelAutomation(filename)
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)
    
    # Get number of rows and columns
    try:
        num_rows = int(input("Number of data rows (excluding header): "))
        num_cols = int(input("Number of columns: "))
    except ValueError:
        print("Invalid input. Using defaults.")
        num_rows, num_cols = 3, 3
    
    # Get headers
    print("\nEnter column headers:")
    headers = []
    for i in range(num_cols):
        header = input(f"Header {i+1}: ").strip() or f"Column{i+1}"
        headers.append(header)
    
    excel.write_row(1, headers)
    
    # Apply header styling
    if filename.endswith(('.xlsx', '.xlsb', '.xlsm')):
        for col in range(1, num_cols + 1):
            excel.apply_style_xlsx(1, col, bold=True, bg_color='4472C4', font_color='FFFFFF')
    
    # Get data rows
    print(f"\nEnter data for {num_rows} rows (comma-separated values):")
    for row_idx in range(2, num_rows + 2):
        data_input = input(f"Row {row_idx}: ").strip()
        if data_input:
            row_data = [val.strip() for val in data_input.split(',')]
            # Pad or truncate to match num_cols
            row_data = row_data[:num_cols] + [''] * (num_cols - len(row_data))
            excel.write_row(row_idx, row_data)
    
    if filename.endswith(('.xlsx', '.xlsb', '.xlsm')):
        excel.auto_size_columns()
    
    excel.save_workbook()
    if hasattr(excel, 'close'):
        excel.close()
    print(f"\n✓ Created {filename} successfully!")


def read_file():
    """Read and display Excel file contents"""
    print("\n--- Read Excel File ---")
    filename = input("Enter filename to read: ").strip()
    
    if not os.path.exists(filename):
        print(f"Error: File '{filename}' not found!")
        return
    
    try:
        df = ExcelBulkOperations._read_any_excel(filename)
        print(f"\n✓ Successfully read {filename}")
        print(f"\nDimensions: {df.shape[0]} rows × {df.shape[1]} columns")
        print("\nFirst 10 rows:")
        print(df.head(10))
        print("\nData types:")
        print(df.dtypes)
    except Exception as e:
        print(f"Error reading file: {e}")


def modify_file():
    """Modify an existing Excel file"""
    print("\n--- Modify Existing File ---")
    filename = input("Enter filename to modify: ").strip()
    
    if not os.path.exists(filename):
        print(f"Error: File '{filename}' not found!")
        return
    
    excel = ExcelAutomation(filename)
    excel.load_workbook()
    
    # Show available sheets
    sheets = excel.get_sheet_names()
    print(f"\nAvailable sheets: {', '.join(sheets)}")
    
    sheet_name = input("Enter sheet name (or press Enter for first sheet): ").strip()
    if sheet_name:
        excel.select_sheet(sheet_name=sheet_name)
    else:
        excel.select_sheet(sheet_index=0)
    
    print("\nWhat would you like to do?")
    print("1. Add new row")
    print("2. Add new column")
    print("3. Update cell value")
    print("4. Add formula")
    
    choice = input("Enter choice (1-4): ").strip()
    
    if choice == '1':
        row_num = int(input("Enter row number: "))
        data_input = input("Enter data (comma-separated): ").strip()
        row_data = [val.strip() for val in data_input.split(',')]
        excel.write_row(row_num, row_data)
    
    elif choice == '2':
        col_num = int(input("Enter column number: "))
        data_input = input("Enter data (comma-separated): ").strip()
        col_data = [val.strip() for val in data_input.split(',')]
        excel.write_column(col_num, col_data)
    
    elif choice == '3':
        row = int(input("Enter row number: "))
        col = int(input("Enter column number: "))
        value = input("Enter new value: ").strip()
        excel.write_data(row, col, value)
    
    elif choice == '4':
        if not filename.endswith(('.xlsx', '.xlsb', '.xlsm')):
            print("Formulas are only supported for .xlsx/.xlsb/.xlsm files!")
            return
        row = int(input("Enter row number: "))
        col = int(input("Enter column number: "))
        formula = input("Enter formula (e.g., =SUM(A1:A10)): ").strip()
        excel.add_formula(row, col, formula)
    
    excel.save_workbook()
    if hasattr(excel, 'close'):
        excel.close()
    print(f"\n✓ Modified {filename} successfully!")


def merge_files():
    """Merge multiple Excel files"""
    print("\n--- Merge Excel Files ---")
    print("Enter file paths to merge (one per line, empty line to finish):")
    
    file_paths = []
    while True:
        path = input(f"File {len(file_paths) + 1}: ").strip()
        if not path:
            break
        if os.path.exists(path):
            file_paths.append(path)
        else:
            print(f"Warning: '{path}' not found, skipping...")
    
    if len(file_paths) < 2:
        print("Error: Need at least 2 files to merge!")
        return
    
    output_path = input("Enter output filename (default: merged.xlsx): ").strip()
    if not output_path:
        output_path = "merged.xlsx"
    
    try:
        ExcelBulkOperations.merge_excel_files(file_paths, output_path)
        print(f"\n✓ Merged files successfully into {output_path}!")
    except Exception as e:
        print(f"Error merging files: {e}")


def split_file():
    """Split Excel file by column"""
    print("\n--- Split Excel File ---")
    filename = input("Enter filename to split: ").strip()
    
    if not os.path.exists(filename):
        print(f"Error: File '{filename}' not found!")
        return
    
    # Show columns
    df = ExcelBulkOperations._read_any_excel(filename)
    print(f"\nAvailable columns: {', '.join(df.columns)}")
    
    column_name = input("Enter column name to split by: ").strip()
    
    if column_name not in df.columns:
        print(f"Error: Column '{column_name}' not found!")
        return
    
    output_dir = input("Enter output directory (default: split_output): ").strip()
    if not output_dir:
        output_dir = "split_output"
    
    try:
        ExcelBulkOperations.split_excel_by_column(filename, column_name, output_dir)
        print(f"\n✓ Split file successfully into {output_dir}/!")
    except Exception as e:
        print(f"Error splitting file: {e}")


def convert_xls_to_xlsx():
    """Convert XLS to XLSX"""
    print("\n--- Convert XLS to XLSX ---")
    xls_path = input("Enter .xls file path: ").strip()
    
    if not os.path.exists(xls_path):
        print(f"Error: File '{xls_path}' not found!")
        return
    
    xlsx_path = input("Enter output .xlsx path (or press Enter for auto): ").strip()
    if not xlsx_path:
        xlsx_path = None
    
    try:
        ExcelBulkOperations.convert_xls_to_xlsx(xls_path, xlsx_path)
        print("\n✓ Conversion successful!")
    except Exception as e:
        print(f"Error converting file: {e}")


def convert_to_csv():
    """Convert Excel to CSV"""
    print("\n--- Convert Excel to CSV ---")
    excel_path = input("Enter Excel file path: ").strip()
    
    if not os.path.exists(excel_path):
        print(f"Error: File '{excel_path}' not found!")
        return
    
    csv_path = input("Enter output CSV path (or press Enter for auto): ").strip()
    if not csv_path:
        csv_path = None
    
    try:
        ExcelBulkOperations.excel_to_csv(excel_path, csv_path)
        print("\n✓ Conversion successful!")
    except Exception as e:
        print(f"Error converting file: {e}")


def find_replace():
    """Find and replace in Excel file"""
    print("\n--- Find and Replace ---")
    filename = input("Enter filename: ").strip()
    
    if not os.path.exists(filename):
        print(f"Error: File '{filename}' not found!")
        return
    
    find_value = input("Find value: ").strip()
    replace_value = input("Replace with: ").strip()
    
    output_path = input("Enter output filename (or press Enter to overwrite): ").strip()
    if not output_path:
        output_path = None
    
    try:
        ExcelBulkOperations.find_and_replace(filename, find_value, replace_value, output_path)
        print("\n✓ Find and replace completed!")
    except Exception as e:
        print(f"Error: {e}")


def generate_report():
    """Generate a formatted report"""
    print("\n--- Generate Report ---")
    filename = input("Enter source data filename: ").strip()
    
    if not os.path.exists(filename):
        print(f"Error: File '{filename}' not found!")
        return
    
    output_path = input("Enter output report filename (default: report.xlsx): ").strip()
    if not output_path:
        output_path = "report.xlsx"
    
    title = input("Enter report title (default: Report): ").strip()
    if not title:
        title = "Report"
    
    include_summary = input("Include summary statistics? (y/n, default: y): ").strip().lower()
    include_summary = include_summary != 'n'
    
    try:
        df = ExcelBulkOperations._read_any_excel(filename)
        reporter = ExcelReporter(output_path)
        reporter.create_report(df, title=title, include_summary=include_summary)
        reporter.save_report()
        print(f"\n✓ Report generated successfully: {output_path}!")
    except Exception as e:
        print(f"Error generating report: {e}")


def run_keyword_config():
    """Run a keyword-driven config file"""
    print("\n--- Run Keyword Config (No Coding Needed!) ---")
    print("Config can be a .yaml or .xlsx file.")
    print("Templates: templates/sample_config.yaml or templates/sample_config.xlsx")
    config_path = input("\nEnter config file path: ").strip()

    if not config_path:
        print("No file provided.")
        return

    if not os.path.exists(config_path):
        print(f"Error: File '{config_path}' not found!")
        return

    try:
        from xl_automation.keyword_engine import KeywordEngine, load_config
        config = load_config(config_path)
        engine = KeywordEngine(config)
        results = engine.run()
        engine.cleanup()

        passed = sum(1 for r in results if r["status"] == "PASS")
        failed = sum(1 for r in results if r["status"] == "FAIL")
        print(f"\nResults: {passed} passed, {failed} failed")
    except Exception as e:
        print(f"Error: {e}")


def record_excel_actions():
    """Record user actions in Excel and export as a keyword config."""
    print("\n--- Record Excel Actions (Record & Replay) ---")
    print("This will open Excel and capture everything you do.")
    print("Press Ctrl+Shift+Q in Excel to stop recording.\n")

    output_path = input("Output config file (e.g., recording.yaml or recording.xlsx): ").strip()
    if not output_path:
        output_path = "recording.yaml"

    file_path = input("Open a file when recording starts? (path or Enter to skip): ").strip()
    if file_path and not os.path.exists(file_path):
        print(f"Warning: File '{file_path}' not found. Starting with empty Excel.")
        file_path = None
    if not file_path:
        file_path = None

    try:
        from xl_automation.recorder import run_recorder
        run_recorder(output_path, file_path)
    except ImportError as e:
        print(f"Error: {e}")
        print("Install missing dependencies: pip install pywin32 pywinauto")
    except Exception as e:
        print(f"Error: {e}")


def convert_xlsb_to_xlsx():
    """Convert XLSB to XLSX"""
    print("\n--- Convert XLSB to XLSX ---")
    xlsb_path = input("Enter .xlsb file path: ").strip()
    
    if not os.path.exists(xlsb_path):
        print(f"Error: File '{xlsb_path}' not found!")
        return
    
    xlsx_path = input("Enter output .xlsx path (or press Enter for auto): ").strip()
    if not xlsx_path:
        xlsx_path = None
    
    try:
        ExcelBulkOperations.convert_xlsb_to_xlsx(xlsb_path, xlsx_path)
        print("\n✓ Conversion successful!")
    except Exception as e:
        print(f"Error converting file: {e}")


def run_examples():
    """Run example scripts"""
    print("\n--- Run Examples ---")
    print("1. Basic Operations")
    print("2. Bulk Operations")
    print("3. Reporting")
    
    choice = input("Select example (1-3): ").strip()
    
    if choice == '1':
        import example_basic_operations
    elif choice == '2':
        import example_bulk_operations
    elif choice == '3':
        import example_reporting
    else:
        print("Invalid choice!")


def main():
    """Main program loop"""
    while True:
        print_menu()
        choice = input("Enter your choice: ").strip()
        
        if choice == '0':
            print("\nThank you for using Excel Automation Tool!")
            break
        elif choice == '1':
            create_new_file()
        elif choice == '2':
            read_file()
        elif choice == '3':
            modify_file()
        elif choice == '4':
            merge_files()
        elif choice == '5':
            split_file()
        elif choice == '6':
            convert_xls_to_xlsx()
        elif choice == '7':
            convert_to_csv()
        elif choice == '8':
            find_replace()
        elif choice == '9':
            generate_report()
        elif choice == '10':
            convert_xlsb_to_xlsx()
        elif choice == '11':
            run_keyword_config()
        elif choice == '12':
            record_excel_actions()
        elif choice == '13':
            os.system('python examples/basic_operations.py')
        elif choice == '14':
            os.system('python examples/bulk_operations.py')
        elif choice == '15':
            os.system('python examples/reporting.py')
        else:
            print("\nInvalid choice! Please try again.")
        
        input("\nPress Enter to continue...")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nProgram interrupted by user. Goodbye!")
    except Exception as e:
        print(f"\nAn error occurred: {e}")
        sys.exit(1)
