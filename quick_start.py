"""
Quick Start Guide - Excel Automation
Run this script to see a quick demonstration of capabilities
"""

from excel_automation import ExcelAutomation, ExcelBulkOperations, ExcelReporter
import pandas as pd
import os


def demo_1_create_simple_file():
    """Demo 1: Create a simple Excel file"""
    print("\n" + "=" * 60)
    print("DEMO 1: Creating a Simple Excel File")
    print("=" * 60)
    
    # Create Excel automation instance
    excel = ExcelAutomation("demo_employee_data.xlsx")
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)
    
    # Add headers
    headers = ["ID", "Name", "Department", "Salary", "Hire Date"]
    excel.write_row(1, headers)
    
    # Add data
    employees = [
        [1, "John Smith", "Engineering", 85000, "2022-01-15"],
        [2, "Sarah Johnson", "Marketing", 72000, "2021-06-10"],
        [3, "Mike Davis", "Sales", 68000, "2023-03-22"],
        [4, "Emily Brown", "Engineering", 92000, "2020-09-05"],
        [5, "David Wilson", "HR", 65000, "2022-11-30"]
    ]
    
    for idx, emp in enumerate(employees, start=2):
        excel.write_row(idx, emp)
    
    # Style headers
    for col in range(1, 6):
        excel.apply_style_xlsx(1, col, bold=True, bg_color='4472C4', font_color='FFFFFF')
    
    # Add a total formula
    excel.write_data(7, 3, "Average Salary:")
    excel.apply_style_xlsx(7, 3, bold=True)
    excel.add_formula(7, 4, "=AVERAGE(D2:D6)")
    
    excel.auto_size_columns()
    excel.save_workbook()
    
    print("✓ Created: demo_employee_data.xlsx")
    print("  - 5 employees with salary data")
    print("  - Styled headers")
    print("  - Average salary formula")


def demo_2_read_and_analyze():
    """Demo 2: Read and analyze data"""
    print("\n" + "=" * 60)
    print("DEMO 2: Reading and Analyzing Data")
    print("=" * 60)
    
    if not os.path.exists("demo_employee_data.xlsx"):
        print("Running Demo 1 first...")
        demo_1_create_simple_file()
    
    # Read using pandas for analysis
    df = pd.read_excel("demo_employee_data.xlsx")
    
    print("\nEmployee Statistics:")
    print(f"  Total Employees: {len(df)}")
    print(f"  Average Salary: ${df['Salary'].mean():,.2f}")
    print(f"  Highest Salary: ${df['Salary'].max():,.2f}")
    print(f"  Lowest Salary: ${df['Salary'].min():,.2f}")
    
    print("\nEmployees by Department:")
    dept_counts = df['Department'].value_counts()
    for dept, count in dept_counts.items():
        print(f"  {dept}: {count}")


def demo_3_advanced_report():
    """Demo 3: Generate advanced report"""
    print("\n" + "=" * 60)
    print("DEMO 3: Generating Advanced Report")
    print("=" * 60)
    
    # Create sample sales data
    import numpy as np
    np.random.seed(42)
    
    data = {
        'Product': ['Laptop', 'Mouse', 'Keyboard', 'Monitor', 'Headset'] * 4,
        'Quarter': ['Q1']*5 + ['Q2']*5 + ['Q3']*5 + ['Q4']*5,
        'Units_Sold': np.random.randint(50, 200, 20),
        'Revenue': np.random.randint(5000, 50000, 20)
    }
    
    df = pd.DataFrame(data)
    
    # Generate report
    reporter = ExcelReporter("demo_sales_report.xlsx")
    reporter.create_report(
        data=df,
        title="Quarterly Sales Report 2024",
        include_summary=True
    )
    reporter.save_report()
    
    print("✓ Created: demo_sales_report.xlsx")
    print("  - Quarterly sales data for 5 products")
    print("  - Professional formatting")
    print("  - Summary statistics")


def demo_4_bulk_operations():
    """Demo 4: Bulk operations"""
    print("\n" + "=" * 60)
    print("DEMO 4: Bulk Operations")
    print("=" * 60)
    
    # Create sample files for merging
    data1 = pd.DataFrame({
        'Name': ['Alice', 'Bob'],
        'Score': [95, 87]
    })
    
    data2 = pd.DataFrame({
        'Name': ['Charlie', 'David'],
        'Score': [92, 88]
    })
    
    data1.to_excel('demo_scores1.xlsx', index=False)
    data2.to_excel('demo_scores2.xlsx', index=False)
    
    print("✓ Created sample files: demo_scores1.xlsx, demo_scores2.xlsx")
    
    # Merge files
    ExcelBulkOperations.merge_excel_files(
        file_paths=['demo_scores1.xlsx', 'demo_scores2.xlsx'],
        output_path='demo_all_scores.xlsx'
    )
    
    print("✓ Merged into: demo_all_scores.xlsx")
    
    # Convert to CSV
    ExcelBulkOperations.excel_to_csv(
        excel_path='demo_all_scores.xlsx',
        csv_path='demo_all_scores.csv'
    )
    
    print("✓ Converted to: demo_all_scores.csv")


def demo_5_multi_sheet():
    """Demo 5: Multi-sheet workbook"""
    print("\n" + "=" * 60)
    print("DEMO 5: Multi-Sheet Workbook")
    print("=" * 60)
    
    excel = ExcelAutomation("demo_multi_sheet.xlsx")
    excel.load_workbook()
    
    # Create sheets for different regions
    regions_data = {
        'North': [
            ['Store', 'Sales', 'Customers'],
            ['Store A', 15000, 120],
            ['Store B', 18000, 145],
            ['Store C', 12000, 98]
        ],
        'South': [
            ['Store', 'Sales', 'Customers'],
            ['Store D', 22000, 180],
            ['Store E', 19000, 155],
            ['Store F', 16000, 132]
        ],
        'East': [
            ['Store', 'Sales', 'Customers'],
            ['Store G', 14000, 115],
            ['Store H', 21000, 175],
            ['Store I', 17000, 140]
        ]
    }
    
    for region, data in regions_data.items():
        excel.create_sheet(region)
        excel.select_sheet(region)
        
        for row_idx, row_data in enumerate(data, start=1):
            excel.write_row(row_idx, row_data)
            
            # Style headers
            if row_idx == 1:
                for col in range(1, len(row_data) + 1):
                    excel.apply_style_xlsx(row_idx, col, bold=True, bg_color='70AD47')
        
        excel.auto_size_columns()
    
    excel.save_workbook()
    
    print("✓ Created: demo_multi_sheet.xlsx")
    print("  - 3 regional sheets (North, South, East)")
    print("  - Store performance data for each region")


def cleanup_demo_files():
    """Clean up demo files"""
    print("\n" + "=" * 60)
    print("Cleanup")
    print("=" * 60)
    
    demo_files = [
        'demo_employee_data.xlsx',
        'demo_sales_report.xlsx',
        'demo_scores1.xlsx',
        'demo_scores2.xlsx',
        'demo_all_scores.xlsx',
        'demo_all_scores.csv',
        'demo_multi_sheet.xlsx'
    ]
    
    print("\nThe following demo files were created:")
    for file in demo_files:
        if os.path.exists(file):
            print(f"  - {file}")
    
    choice = input("\nWould you like to delete these demo files? (y/n): ").strip().lower()
    
    if choice == 'y':
        for file in demo_files:
            try:
                if os.path.exists(file):
                    os.remove(file)
                    print(f"  ✓ Deleted {file}")
            except Exception as e:
                print(f"  ✗ Error deleting {file}: {e}")
    else:
        print("\nDemo files kept. You can review them later!")


def main():
    """Run all demos"""
    print("\n")
    print("*" * 60)
    print("*" + " " * 58 + "*")
    print("*" + "  Excel Automation - Quick Start Demonstration".center(58) + "*")
    print("*" + " " * 58 + "*")
    print("*" * 60)
    
    print("\nThis script will demonstrate the key features of the")
    print("Excel Automation library through 5 interactive demos.")
    
    input("\nPress Enter to start...")
    
    try:
        demo_1_create_simple_file()
        input("\nPress Enter to continue to Demo 2...")
        
        demo_2_read_and_analyze()
        input("\nPress Enter to continue to Demo 3...")
        
        demo_3_advanced_report()
        input("\nPress Enter to continue to Demo 4...")
        
        demo_4_bulk_operations()
        input("\nPress Enter to continue to Demo 5...")
        
        demo_5_multi_sheet()
        
        print("\n" + "=" * 60)
        print("All Demos Completed Successfully!")
        print("=" * 60)
        
        print("\nYou've seen:")
        print("  ✓ Creating and styling Excel files")
        print("  ✓ Reading and analyzing data")
        print("  ✓ Generating formatted reports")
        print("  ✓ Bulk operations (merge, convert)")
        print("  ✓ Multi-sheet workbooks")
        
        print("\nNext steps:")
        print("  1. Review the generated demo files")
        print("  2. Check out example_*.py for more examples")
        print("  3. Read the README.md for full documentation")
        print("  4. Run main.py for an interactive menu")
        
        cleanup_demo_files()
        
    except KeyboardInterrupt:
        print("\n\nDemo interrupted. Exiting...")
    except Exception as e:
        print(f"\nAn error occurred: {e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    main()
