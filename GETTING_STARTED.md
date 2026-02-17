# Getting Started with Excel Automation

## Quick Setup (3 Steps)

### Step 1: Install Dependencies

Open your terminal/command prompt and run:

```bash
python setup.py
```

This will automatically:
- Check your Python version
- Install all required packages
- Verify the installation
- Create workspace folders

**Alternative Manual Installation:**

```bash
pip install -r requirements.txt
```

### Step 2: Run Quick Start Demo

See the library in action:

```bash
python quick_start.py
```

This interactive demo will show you:
- Creating Excel files
- Reading and analyzing data
- Generating reports
- Bulk operations
- Multi-sheet workbooks

### Step 3: Try Your First Script

Create a file called `my_first_excel.py`:

```python
from excel_automation import ExcelAutomation

# Create a new Excel file
excel = ExcelAutomation("my_data.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Write some data
excel.write_row(1, ["Name", "Age", "City"])
excel.write_row(2, ["Alice", 28, "New York"])
excel.write_row(3, ["Bob", 35, "Los Angeles"])

# Style the headers
for col in range(1, 4):
    excel.apply_style_xlsx(1, col, bold=True, bg_color='4472C4', font_color='FFFFFF')

# Save the file
excel.save_workbook()
print("✓ Created my_data.xlsx!")
```

Run it:

```bash
python my_first_excel.py
```

## Interactive Menu

For an easy-to-use interface:

```bash
python main.py
```

This provides a menu for:
- Creating new files
- Reading files
- Modifying existing files
- Merging/splitting files
- Converting formats
- Generating reports

## Project Structure

```
Xlsx_Automation/
├── excel_automation.py          # Main library
├── requirements.txt             # Dependencies
├── setup.py                     # Setup script
├── main.py                      # Interactive menu
├── quick_start.py               # Demo script
├── example_basic_operations.py  # Basic examples
├── example_bulk_operations.py   # Bulk processing examples
├── example_reporting.py         # Report generation examples
├── README.md                    # Full documentation
├── GETTING_STARTED.md          # This file
└── .gitignore                  # Git ignore file
```

## Common Tasks

### Task 1: Create a Simple Excel File

```python
from excel_automation import ExcelAutomation

excel = ExcelAutomation("output.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Write data
excel.write_data(1, 1, "Hello World")

excel.save_workbook()
```

### Task 2: Read Data from Excel

```python
from excel_automation import ExcelAutomation

excel = ExcelAutomation("input.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Read single cell
value = excel.read_data(1, 1)
print(f"Cell A1: {value}")

# Read range
data = excel.read_range(1, 1, 5, 3)  # Rows 1-5, Columns 1-3
for row in data:
    print(row)
```

### Task 3: Merge Multiple Files

```python
from excel_automation import ExcelBulkOperations

ExcelBulkOperations.merge_excel_files(
    file_paths=['file1.xlsx', 'file2.xlsx', 'file3.xlsx'],
    output_path='merged.xlsx'
)
```

### Task 4: Generate a Report

```python
from excel_automation import ExcelReporter
import pandas as pd

# Create sample data
data = pd.DataFrame({
    'Product': ['A', 'B', 'C'],
    'Sales': [100, 150, 120]
})

# Generate report
reporter = ExcelReporter('report.xlsx')
reporter.create_report(data, title='Sales Report', include_summary=True)
reporter.save_report()
```

### Task 5: Convert XLS to XLSX

```python
from excel_automation import ExcelBulkOperations

ExcelBulkOperations.convert_xls_to_xlsx('old_file.xls', 'new_file.xlsx')
```

## Learning Path

### Beginner Level
1. ✓ Run `python setup.py` to install
2. ✓ Run `python quick_start.py` to see demos
3. ✓ Create your first Excel file (see Step 3 above)
4. ✓ Read data from an Excel file

### Intermediate Level
1. Run `python example_basic_operations.py`
2. Study the code in `example_basic_operations.py`
3. Modify examples to work with your own data
4. Learn about styling and formulas

### Advanced Level
1. Run `python example_bulk_operations.py`
2. Run `python example_reporting.py`
3. Create custom reports with multiple sheets
4. Build automated workflows for your data

## Troubleshooting

### Issue: ModuleNotFoundError

**Solution:**
```bash
pip install -r requirements.txt
```

### Issue: Permission denied when writing file

**Solution:** Make sure the file is not open in Excel

### Issue: File not found

**Solution:** Use absolute paths or check your current directory
```python
import os
print(os.getcwd())  # Print current directory
```

### Issue: Cannot read .xls file

**Solution:** Install xlrd with correct version:
```bash
pip install xlrd==2.0.1
```

## Tips for Success

1. **Start Small**: Begin with simple operations before complex ones
2. **Use Examples**: The example files are your best reference
3. **Check File Paths**: Always verify your file paths are correct
4. **Use .xlsx Format**: For best compatibility, use .xlsx instead of .xls
5. **Save Often**: Call `save_workbook()` to persist changes
6. **Close Files**: Make sure Excel files are closed before modifying them

## Getting Help

1. **Read the README**: Full documentation in README.md
2. **Check Examples**: Look at example_*.py files
3. **Use Interactive Menu**: Run `python main.py` for guided operations
4. **Read Inline Docs**: Check docstrings in excel_automation.py

## What's Next?

After completing these steps:

- Explore all three example files
- Read the full README.md
- Try the interactive menu (main.py)
- Build your own automation scripts
- Customize the library for your needs

## Useful Commands

```bash
# Setup
python setup.py

# Run demos
python quick_start.py

# Interactive menu
python main.py

# Run all basic examples
python example_basic_operations.py

# Run bulk operation examples
python example_bulk_operations.py

# Run reporting examples
python example_reporting.py

# Test your installation
python -c "from excel_automation import ExcelAutomation; print('✓ Installation successful!')"
```

## Common Patterns

### Pattern 1: Process All Files in a Directory

```python
import os
from excel_automation import ExcelAutomation

for filename in os.listdir('input/'):
    if filename.endswith('.xlsx'):
        excel = ExcelAutomation(f'input/{filename}')
        excel.load_workbook()
        # Process file...
        excel.save_workbook()
```

### Pattern 2: Create Template-Based Reports

```python
from excel_automation import ExcelAutomation

def create_report(data, output_path):
    excel = ExcelAutomation(output_path)
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)
    
    # Write headers
    excel.write_row(1, ["ID", "Name", "Value"])
    
    # Write data
    for idx, row in enumerate(data, start=2):
        excel.write_row(idx, row)
    
    excel.save_workbook()

# Use it
create_report([[1, "Item1", 100], [2, "Item2", 200]], "report.xlsx")
```

### Pattern 3: Data Pipeline

```python
from excel_automation import ExcelBulkOperations

# Step 1: Merge multiple sources
ExcelBulkOperations.merge_excel_files(
    ['source1.xlsx', 'source2.xlsx'],
    'merged.xlsx'
)

# Step 2: Process
# ... your processing logic ...

# Step 3: Export
ExcelBulkOperations.excel_to_csv('merged.xlsx', 'final.csv')
```

---

**Ready to automate? Start with `python quick_start.py`!** 🚀
