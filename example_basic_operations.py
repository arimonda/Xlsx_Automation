"""
Example: Basic Excel Operations
Demonstrates basic reading, writing, and manipulating Excel files
"""

from excel_automation import ExcelAutomation
import os

def example_create_and_write_xlsx():
    """Create a new .xlsx file and write data"""
    print("\n=== Example 1: Create and Write XLSX ===")
    
    # Create Excel automation instance
    excel = ExcelAutomation("sample_data.xlsx")
    excel.load_workbook()
    
    # Select default sheet
    excel.select_sheet(sheet_index=0)
    
    # Write headers
    headers = ["Name", "Age", "Department", "Salary"]
    excel.write_row(1, headers)
    
    # Write data rows
    data = [
        ["John Doe", 30, "Engineering", 75000],
        ["Jane Smith", 28, "Marketing", 68000],
        ["Bob Johnson", 35, "Sales", 72000],
        ["Alice Williams", 32, "Engineering", 80000],
        ["Charlie Brown", 29, "HR", 65000]
    ]
    
    for idx, row_data in enumerate(data, start=2):
        excel.write_row(idx, row_data)
    
    # Apply styling to headers
    for col in range(1, len(headers) + 1):
        excel.apply_style_xlsx(1, col, font_name='Arial', font_size=12, 
                               bold=True, bg_color='4472C4', font_color='FFFFFF')
    
    # Auto-size columns
    excel.auto_size_columns()
    
    # Add a formula to calculate total salary
    excel.write_data(len(data) + 2, 3, "Total Salary:")
    excel.apply_style_xlsx(len(data) + 2, 3, bold=True)
    excel.add_formula(len(data) + 2, 4, f"=SUM(D2:D{len(data) + 1})")
    
    # Save workbook
    excel.save_workbook()
    print("✓ Created sample_data.xlsx with employee data")


def example_read_data():
    """Read data from Excel file"""
    print("\n=== Example 2: Read Data ===")
    
    if not os.path.exists("sample_data.xlsx"):
        print("Please run example_create_and_write_xlsx() first")
        return
    
    excel = ExcelAutomation("sample_data.xlsx")
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)
    
    # Read headers
    print("\nHeaders:")
    headers = []
    for col in range(1, 5):
        value = excel.read_data(1, col)
        headers.append(value)
    print(headers)
    
    # Read all data
    print("\nEmployee Data:")
    data = excel.read_range(2, 1, 6, 4)
    for row in data:
        print(row)


def example_create_multiple_sheets():
    """Create workbook with multiple sheets"""
    print("\n=== Example 3: Multiple Sheets ===")
    
    excel = ExcelAutomation("multi_sheet_data.xlsx")
    excel.load_workbook()
    
    # Create sheets for different departments
    departments = ["Engineering", "Marketing", "Sales"]
    
    for dept in departments:
        excel.create_sheet(dept)
        excel.select_sheet(dept)
        
        # Write headers
        headers = ["Employee", "Project", "Hours"]
        excel.write_row(1, headers)
        
        # Apply header styling
        for col in range(1, len(headers) + 1):
            excel.apply_style_xlsx(1, col, bold=True, bg_color='70AD47')
        
        # Write some sample data
        sample_data = [
            [f"{dept} Employee 1", "Project A", 40],
            [f"{dept} Employee 2", "Project B", 35],
            [f"{dept} Employee 3", "Project C", 42]
        ]
        
        for idx, row_data in enumerate(sample_data, start=2):
            excel.write_row(idx, row_data)
        
        excel.auto_size_columns()
    
    excel.save_workbook()
    print("✓ Created multi_sheet_data.xlsx with department sheets")


def example_modify_existing_file():
    """Modify an existing Excel file"""
    print("\n=== Example 4: Modify Existing File ===")
    
    if not os.path.exists("sample_data.xlsx"):
        print("Please run example_create_and_write_xlsx() first")
        return
    
    excel = ExcelAutomation("sample_data.xlsx")
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)
    
    # Add a new column for "Bonus"
    excel.write_data(1, 5, "Bonus")
    excel.apply_style_xlsx(1, 5, bold=True, bg_color='4472C4', font_color='FFFFFF')
    
    # Calculate 10% bonus for each employee
    for row in range(2, 7):
        excel.add_formula(row, 5, f"=D{row}*0.1")
    
    excel.auto_size_columns()
    excel.save_workbook()
    print("✓ Added Bonus column to sample_data.xlsx")


def example_xls_operations():
    """Example for .xls file operations"""
    print("\n=== Example 5: XLS File Operations ===")
    
    # Create a new .xls file
    excel = ExcelAutomation("legacy_data.xls")
    excel.load_workbook()
    
    # Create a sheet
    excel.create_sheet("Data")
    
    # Note: For .xls files, you'll need to use xlwt directly for more complex operations
    # This is a basic example
    print("✓ Created legacy_data.xls (basic .xls file)")
    print("Note: For advanced .xls operations, consider converting to .xlsx format")


if __name__ == "__main__":
    print("=" * 60)
    print("Excel Automation - Basic Operations Examples")
    print("=" * 60)
    
    # Run all examples
    example_create_and_write_xlsx()
    example_read_data()
    example_create_multiple_sheets()
    example_modify_existing_file()
    example_xls_operations()
    
    print("\n" + "=" * 60)
    print("All examples completed successfully!")
    print("=" * 60)
    print("\nGenerated files:")
    print("  - sample_data.xlsx")
    print("  - multi_sheet_data.xlsx")
    print("  - legacy_data.xls")
