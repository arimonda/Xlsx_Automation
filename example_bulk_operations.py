"""
Example: Bulk Excel Operations
Demonstrates merging, splitting, converting, and batch processing Excel files
"""

from excel_automation import ExcelBulkOperations
import pandas as pd
import os

def create_sample_files():
    """Create sample Excel files for testing bulk operations"""
    print("\n=== Creating Sample Files ===")
    
    # Create sample file 1
    data1 = pd.DataFrame({
        'Name': ['John', 'Jane', 'Bob'],
        'Department': ['Engineering', 'Marketing', 'Sales'],
        'Salary': [75000, 68000, 72000],
        'Quarter': ['Q1', 'Q1', 'Q1']
    })
    data1.to_excel('sample1.xlsx', index=False)
    
    # Create sample file 2
    data2 = pd.DataFrame({
        'Name': ['Alice', 'Charlie', 'David'],
        'Department': ['Engineering', 'HR', 'Sales'],
        'Salary': [80000, 65000, 71000],
        'Quarter': ['Q2', 'Q2', 'Q2']
    })
    data2.to_excel('sample2.xlsx', index=False)
    
    # Create sample file 3
    data3 = pd.DataFrame({
        'Name': ['Eve', 'Frank', 'Grace'],
        'Department': ['Marketing', 'Engineering', 'Sales'],
        'Salary': [69000, 78000, 73000],
        'Quarter': ['Q3', 'Q3', 'Q3']
    })
    data3.to_excel('sample3.xlsx', index=False)
    
    # Create a file for splitting
    split_data = pd.DataFrame({
        'Name': ['John', 'Jane', 'Bob', 'Alice', 'Charlie', 'David'],
        'Department': ['Engineering', 'Marketing', 'Sales', 'Engineering', 'HR', 'Sales'],
        'Salary': [75000, 68000, 72000, 80000, 65000, 71000],
        'Region': ['North', 'North', 'South', 'North', 'South', 'South']
    })
    split_data.to_excel('employees_by_region.xlsx', index=False)
    
    print("✓ Created sample files: sample1.xlsx, sample2.xlsx, sample3.xlsx")
    print("✓ Created employees_by_region.xlsx for splitting example")


def example_merge_files():
    """Merge multiple Excel files into one"""
    print("\n=== Example 1: Merge Excel Files ===")
    
    file_paths = ['sample1.xlsx', 'sample2.xlsx', 'sample3.xlsx']
    
    # Check if files exist
    if not all(os.path.exists(f) for f in file_paths):
        print("Sample files not found. Creating them...")
        create_sample_files()
    
    ExcelBulkOperations.merge_excel_files(
        file_paths=file_paths,
        output_path='merged_quarterly_data.xlsx',
        sheet_name='All_Quarters'
    )
    print("✓ Merged quarterly data into merged_quarterly_data.xlsx")


def example_split_file():
    """Split an Excel file based on column values"""
    print("\n=== Example 2: Split Excel File by Column ===")
    
    if not os.path.exists('employees_by_region.xlsx'):
        print("Sample file not found. Creating it...")
        create_sample_files()
    
    # Create output directory
    output_dir = 'split_by_region'
    
    ExcelBulkOperations.split_excel_by_column(
        file_path='employees_by_region.xlsx',
        column_name='Region',
        output_dir=output_dir
    )
    print(f"✓ Split employees_by_region.xlsx by Region into {output_dir}/ directory")


def example_convert_formats():
    """Convert between different Excel formats"""
    print("\n=== Example 3: Convert Excel Formats ===")
    
    if not os.path.exists('sample1.xlsx'):
        create_sample_files()
    
    # Convert XLSX to CSV
    ExcelBulkOperations.excel_to_csv(
        excel_path='sample1.xlsx',
        csv_path='sample1.csv'
    )
    print("✓ Converted sample1.xlsx to sample1.csv")
    
    # Note: XLS to XLSX conversion requires an .xls file
    # Creating one for demonstration would require xlwt
    print("Note: For XLS to XLSX conversion, use convert_xls_to_xlsx() method")


def example_find_replace():
    """Find and replace values in Excel files"""
    print("\n=== Example 4: Find and Replace ===")
    
    if not os.path.exists('sample1.xlsx'):
        create_sample_files()
    
    ExcelBulkOperations.find_and_replace(
        file_path='sample1.xlsx',
        find_value='Engineering',
        replace_value='Software Engineering',
        output_path='sample1_updated.xlsx'
    )
    print("✓ Replaced 'Engineering' with 'Software Engineering' in sample1_updated.xlsx")


def example_batch_processing():
    """Process multiple Excel files in batch"""
    print("\n=== Example 5: Batch Processing ===")
    
    # Create sample files if they don't exist
    if not os.path.exists('sample1.xlsx'):
        create_sample_files()
    
    # Get all Excel files in current directory
    excel_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f.startswith('sample')]
    
    print(f"Found {len(excel_files)} Excel files to process")
    
    # Process each file: add a timestamp column
    for file_path in excel_files:
        try:
            df = pd.read_excel(file_path)
            df['ProcessedDate'] = pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')
            output_path = file_path.replace('.xlsx', '_processed.xlsx')
            df.to_excel(output_path, index=False)
            print(f"  ✓ Processed {file_path} -> {output_path}")
        except Exception as e:
            print(f"  ✗ Error processing {file_path}: {e}")


def example_consolidate_sheets():
    """Consolidate multiple sheets from different files"""
    print("\n=== Example 6: Consolidate Sheets ===")
    
    # Create a multi-sheet file for demonstration
    with pd.ExcelWriter('multi_sheet.xlsx', engine='openpyxl') as writer:
        data1 = pd.DataFrame({'Product': ['A', 'B', 'C'], 'Sales': [100, 150, 200]})
        data2 = pd.DataFrame({'Product': ['D', 'E', 'F'], 'Sales': [120, 180, 210]})
        data3 = pd.DataFrame({'Product': ['G', 'H', 'I'], 'Sales': [90, 160, 190]})
        
        data1.to_excel(writer, sheet_name='January', index=False)
        data2.to_excel(writer, sheet_name='February', index=False)
        data3.to_excel(writer, sheet_name='March', index=False)
    
    print("✓ Created multi_sheet.xlsx with multiple sheets")
    
    # Read and consolidate all sheets
    excel_file = pd.ExcelFile('multi_sheet.xlsx')
    all_data = []
    
    for sheet_name in excel_file.sheet_names:
        df = pd.read_excel(excel_file, sheet_name=sheet_name)
        df['Month'] = sheet_name
        all_data.append(df)
    
    consolidated = pd.concat(all_data, ignore_index=True)
    consolidated.to_excel('consolidated_sales.xlsx', index=False)
    print("✓ Consolidated all sheets into consolidated_sales.xlsx")


if __name__ == "__main__":
    print("=" * 60)
    print("Excel Automation - Bulk Operations Examples")
    print("=" * 60)
    
    # Run all examples
    create_sample_files()
    example_merge_files()
    example_split_file()
    example_convert_formats()
    example_find_replace()
    example_batch_processing()
    example_consolidate_sheets()
    
    print("\n" + "=" * 60)
    print("All bulk operations completed successfully!")
    print("=" * 60)
    print("\nGenerated files and directories:")
    print("  - merged_quarterly_data.xlsx")
    print("  - split_by_region/ (directory)")
    print("  - sample1.csv")
    print("  - sample1_updated.xlsx")
    print("  - *_processed.xlsx files")
    print("  - consolidated_sales.xlsx")
