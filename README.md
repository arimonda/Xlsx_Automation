# Excel Automation with Python

A comprehensive Python solution for automating Excel operations, supporting both `.xls` (Excel 97-2003) and `.xlsx` (Excel 2007+) formats.

## Features

- **Basic Operations**: Read, write, and modify Excel files
- **Bulk Operations**: Merge, split, convert, and batch process multiple files
- **Report Generation**: Create formatted reports with styling and formulas
- **Support for Multiple Formats**: Works with both `.xls` and `.xlsx` files
- **Advanced Styling**: Apply fonts, colors, borders, and formatting (for `.xlsx`)
- **Formula Support**: Add Excel formulas to cells
- **Multi-Sheet Management**: Create, delete, and manage multiple sheets

## Installation

1. Install Python 3.8 or higher

2. Install required packages:

```bash
pip install -r requirements.txt
```

## Quick Start

### Basic Usage

```python
from excel_automation import ExcelAutomation

# Create a new Excel file
excel = ExcelAutomation("my_data.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Write data
excel.write_data(1, 1, "Hello, Excel!")
excel.write_row(2, ["Name", "Age", "City"])
excel.write_row(3, ["John Doe", 30, "New York"])

# Apply styling
excel.apply_style_xlsx(1, 1, bold=True, font_size=14, bg_color='4472C4')

# Save the file
excel.save_workbook()
```

### Read Data

```python
# Read from existing file
excel = ExcelAutomation("my_data.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Read single cell
value = excel.read_data(1, 1)

# Read range
data = excel.read_range(1, 1, 5, 3)
```

### Bulk Operations

```python
from excel_automation import ExcelBulkOperations

# Merge multiple files
ExcelBulkOperations.merge_excel_files(
    file_paths=['file1.xlsx', 'file2.xlsx', 'file3.xlsx'],
    output_path='merged.xlsx'
)

# Split file by column
ExcelBulkOperations.split_excel_by_column(
    file_path='employees.xlsx',
    column_name='Department',
    output_dir='split_files'
)

# Convert formats
ExcelBulkOperations.convert_xls_to_xlsx('old_file.xls', 'new_file.xlsx')
ExcelBulkOperations.excel_to_csv('data.xlsx', 'data.csv')

# Find and replace
ExcelBulkOperations.find_and_replace(
    file_path='data.xlsx',
    find_value='old_value',
    replace_value='new_value'
)
```

### Report Generation

```python
from excel_automation import ExcelReporter
import pandas as pd

# Create sample data
data = pd.DataFrame({
    'Product': ['A', 'B', 'C'],
    'Sales': [1000, 1500, 1200],
    'Profit': [200, 300, 250]
})

# Generate formatted report
reporter = ExcelReporter('report.xlsx')
reporter.create_report(
    data=data,
    title='Monthly Sales Report',
    include_summary=True
)
reporter.save_report()
```

## Examples

The project includes comprehensive examples:

1. **example_basic_operations.py** - Basic read/write operations
   - Creating and writing to Excel files
   - Reading data from files
   - Working with multiple sheets
   - Modifying existing files
   - Styling cells and formatting

2. **example_bulk_operations.py** - Bulk processing
   - Merging multiple Excel files
   - Splitting files by column values
   - Converting between formats (XLS, XLSX, CSV)
   - Find and replace operations
   - Batch processing multiple files
   - Consolidating sheets

3. **example_reporting.py** - Report generation
   - Creating basic formatted reports
   - Generating summary reports
   - Multi-section reports with multiple sheets
   - Trend analysis reports
   - Custom formatted executive reports

### Running Examples

```bash
# Run basic operations examples
python example_basic_operations.py

# Run bulk operations examples
python example_bulk_operations.py

# Run reporting examples
python example_reporting.py
```

## Module Documentation

### ExcelAutomation Class

Main class for Excel operations.

**Key Methods:**

- `load_workbook()` - Load Excel workbook
- `save_workbook()` - Save changes to file
- `create_sheet(sheet_name)` - Create new sheet
- `select_sheet(sheet_name, sheet_index)` - Select active sheet
- `write_data(row, col, value)` - Write to cell
- `read_data(row, col)` - Read from cell
- `write_row(row, data, start_col)` - Write row of data
- `write_column(col, data, start_row)` - Write column of data
- `read_range(start_row, start_col, end_row, end_col)` - Read cell range
- `apply_style_xlsx(row, col, ...)` - Apply cell styling (XLSX only)
- `auto_size_columns()` - Auto-resize columns
- `add_formula(row, col, formula)` - Add Excel formula
- `get_sheet_names()` - Get all sheet names
- `delete_sheet(sheet_name)` - Delete a sheet

### ExcelBulkOperations Class

Static methods for bulk operations.

**Key Methods:**

- `merge_excel_files(file_paths, output_path)` - Merge multiple files
- `split_excel_by_column(file_path, column_name, output_dir)` - Split file
- `convert_xls_to_xlsx(xls_path, xlsx_path)` - Convert XLS to XLSX
- `excel_to_csv(excel_path, csv_path)` - Convert to CSV
- `find_and_replace(file_path, find_value, replace_value)` - Find/replace

### ExcelReporter Class

Generate formatted reports.

**Key Methods:**

- `create_report(data, title, include_summary)` - Create formatted report
- `save_report()` - Save report to file

## Cell Addressing

All cell references use 1-based indexing (like Excel):
- Row 1, Column 1 = Cell A1
- Row 2, Column 3 = Cell C2

## File Format Support

| Format | Read | Write | Styling | Formulas |
|--------|------|-------|---------|----------|
| .xlsx  | ✓    | ✓     | ✓       | ✓        |
| .xls   | ✓    | ✓     | Limited | Limited  |

**Note:** For full feature support, use `.xlsx` format. Legacy `.xls` files have limited styling and formula support.

## Common Use Cases

### 1. Data Migration
```python
# Read from old format and save to new format
excel = ExcelAutomation("old_data.xls")
excel.load_workbook()
excel.select_sheet(sheet_index=0)
data = excel.read_range(1, 1, 100, 10)

new_excel = ExcelAutomation("new_data.xlsx")
new_excel.load_workbook()
new_excel.select_sheet(sheet_index=0)
for row_idx, row_data in enumerate(data, start=1):
    new_excel.write_row(row_idx, row_data)
new_excel.save_workbook()
```

### 2. Automated Report Generation
```python
# Generate daily report from database
import pandas as pd
from datetime import datetime

# Get data from database (example)
data = pd.read_sql_query("SELECT * FROM sales WHERE date = CURRENT_DATE", connection)

# Generate report
reporter = ExcelReporter(f'daily_report_{datetime.now().strftime("%Y%m%d")}.xlsx')
reporter.create_report(data, title='Daily Sales Report', include_summary=True)
reporter.save_report()
```

### 3. Batch Processing
```python
# Process all Excel files in a directory
import os
from excel_automation import ExcelAutomation

for filename in os.listdir('input_files'):
    if filename.endswith('.xlsx'):
        excel = ExcelAutomation(os.path.join('input_files', filename))
        excel.load_workbook()
        excel.select_sheet(sheet_index=0)
        
        # Add processing timestamp
        excel.write_data(1, 1, f"Processed: {datetime.now()}")
        
        # Save to output directory
        output_path = os.path.join('output_files', filename)
        excel.save_workbook()
```

## Troubleshooting

### Issue: "No module named 'openpyxl'"
**Solution:** Install requirements: `pip install -r requirements.txt`

### Issue: Cannot read .xls files
**Solution:** Ensure xlrd is installed with proper version: `pip install xlrd==2.0.1`

### Issue: Styling not working
**Solution:** Styling is only supported for .xlsx files. Convert your file first.

### Issue: Formula not calculating
**Solution:** Formulas are calculated when the file is opened in Excel, not by this library.

## Advanced Features

### Working with Formulas
```python
excel = ExcelAutomation("calculations.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)

# Add data
excel.write_column(1, [100, 200, 300, 400, 500], start_row=2)

# Add SUM formula
excel.add_formula(7, 1, "=SUM(A2:A6)")

# Add AVERAGE formula
excel.add_formula(8, 1, "=AVERAGE(A2:A6)")

excel.save_workbook()
```

### Custom Styling
```python
# Apply custom styling to headers
for col in range(1, 6):
    excel.apply_style_xlsx(
        row=1, 
        col=col,
        font_name='Calibri',
        font_size=12,
        bold=True,
        bg_color='366092',  # Dark blue
        font_color='FFFFFF'  # White
    )
```

## Performance Tips

1. **Batch Operations**: Use `write_row()` and `write_column()` instead of multiple `write_data()` calls
2. **Large Files**: For very large files, consider using pandas for initial processing
3. **Format Choice**: Use `.xlsx` format for better performance and feature support
4. **Memory Management**: Close workbooks when done to free memory

## Requirements

- Python 3.8+
- openpyxl 3.1.2+
- pandas 2.2.0+
- xlrd 2.0.1+
- xlwt 1.3.0+
- xlutils 2.0.0+

## License

This project is open source and available for educational and commercial use.

## Contributing

Feel free to extend this automation library with additional features:
- Chart generation
- Pivot table creation
- Data validation
- Conditional formatting
- Advanced filtering

## Support

For issues or questions, please refer to the example files or check the inline documentation in `excel_automation.py`.

---

**Happy Automating! 🚀**
