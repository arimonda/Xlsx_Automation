"""
Example: Excel Reporting
Demonstrates creating formatted reports from data
"""

from excel_automation import ExcelReporter
import pandas as pd
import numpy as np
from datetime import datetime, timedelta

def create_sample_data():
    """Create sample data for reporting"""
    np.random.seed(42)
    
    # Generate sample sales data
    dates = [datetime.now() - timedelta(days=x) for x in range(30)]
    products = ['Product A', 'Product B', 'Product C', 'Product D']
    regions = ['North', 'South', 'East', 'West']
    
    data = []
    for _ in range(100):
        data.append({
            'Date': np.random.choice(dates),
            'Product': np.random.choice(products),
            'Region': np.random.choice(regions),
            'Units_Sold': np.random.randint(10, 100),
            'Unit_Price': np.random.randint(20, 200),
        })
    
    df = pd.DataFrame(data)
    df['Total_Revenue'] = df['Units_Sold'] * df['Unit_Price']
    df['Date'] = df['Date'].dt.strftime('%Y-%m-%d')
    
    return df


def example_basic_report():
    """Create a basic formatted report"""
    print("\n=== Example 1: Basic Report ===")
    
    # Create sample data
    data = create_sample_data()
    
    # Create reporter
    reporter = ExcelReporter('sales_report.xlsx')
    
    # Generate report
    reporter.create_report(
        data=data,
        title='Monthly Sales Report',
        include_summary=True
    )
    
    reporter.save_report()
    print("✓ Created sales_report.xlsx")


def example_summary_report():
    """Create a summary report with aggregations"""
    print("\n=== Example 2: Summary Report ===")
    
    # Create sample data
    data = create_sample_data()
    
    # Create summary by product
    summary = data.groupby('Product').agg({
        'Units_Sold': 'sum',
        'Total_Revenue': 'sum',
        'Unit_Price': 'mean'
    }).reset_index()
    
    summary.columns = ['Product', 'Total Units', 'Total Revenue', 'Avg Price']
    
    # Create reporter
    reporter = ExcelReporter('product_summary.xlsx')
    reporter.create_report(
        data=summary,
        title='Product Performance Summary',
        include_summary=True
    )
    
    reporter.save_report()
    print("✓ Created product_summary.xlsx")


def example_multi_section_report():
    """Create a report with multiple sections"""
    print("\n=== Example 3: Multi-Section Report ===")
    
    # Create sample data
    data = create_sample_data()
    
    # Create workbook with multiple sheets
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    
    wb = Workbook()
    
    # Sheet 1: Overview
    ws1 = wb.active
    ws1.title = "Overview"
    ws1['A1'] = "Sales Overview Report"
    ws1['A1'].font = Font(size=16, bold=True)
    ws1['A3'] = f"Report Date: {datetime.now().strftime('%Y-%m-%d')}"
    ws1['A4'] = f"Total Records: {len(data)}"
    ws1['A5'] = f"Total Revenue: ${data['Total_Revenue'].sum():,.2f}"
    
    # Sheet 2: By Product
    ws2 = wb.create_sheet("By Product")
    product_summary = data.groupby('Product').agg({
        'Units_Sold': 'sum',
        'Total_Revenue': 'sum'
    }).reset_index()
    
    for idx, col in enumerate(product_summary.columns, start=1):
        cell = ws2.cell(row=1, column=idx, value=col)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        cell.font = Font(color='FFFFFF', bold=True)
    
    for row_idx, row in enumerate(product_summary.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws2.cell(row=row_idx, column=col_idx, value=value)
    
    # Sheet 3: By Region
    ws3 = wb.create_sheet("By Region")
    region_summary = data.groupby('Region').agg({
        'Units_Sold': 'sum',
        'Total_Revenue': 'sum'
    }).reset_index()
    
    for idx, col in enumerate(region_summary.columns, start=1):
        cell = ws3.cell(row=1, column=idx, value=col)
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color='70AD47', end_color='70AD47', fill_type='solid')
        cell.font = Font(color='FFFFFF', bold=True)
    
    for row_idx, row in enumerate(region_summary.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            ws3.cell(row=row_idx, column=col_idx, value=value)
    
    # Auto-size columns for all sheets
    for ws in wb.worksheets:
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
    
    wb.save('multi_section_report.xlsx')
    print("✓ Created multi_section_report.xlsx with multiple sheets")


def example_trend_report():
    """Create a trend report with time-based analysis"""
    print("\n=== Example 4: Trend Report ===")
    
    # Create sample data
    data = create_sample_data()
    
    # Convert date back to datetime for analysis
    data['Date'] = pd.to_datetime(data['Date'])
    
    # Create daily summary
    daily_summary = data.groupby(data['Date'].dt.date).agg({
        'Units_Sold': 'sum',
        'Total_Revenue': 'sum'
    }).reset_index()
    
    daily_summary.columns = ['Date', 'Units Sold', 'Revenue']
    daily_summary['Date'] = pd.to_datetime(daily_summary['Date'])
    daily_summary = daily_summary.sort_values('Date')
    
    # Create reporter
    reporter = ExcelReporter('trend_report.xlsx')
    reporter.create_report(
        data=daily_summary,
        title='Daily Sales Trend Report',
        include_summary=True
    )
    
    reporter.save_report()
    print("✓ Created trend_report.xlsx")


def example_custom_formatted_report():
    """Create a highly customized report"""
    print("\n=== Example 5: Custom Formatted Report ===")
    
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.chart import BarChart, Reference
    
    # Create sample data
    data = create_sample_data()
    product_summary = data.groupby('Product')['Total_Revenue'].sum().reset_index()
    
    wb = Workbook()
    ws = wb.active
    ws.title = "Executive Summary"
    
    # Title section with custom formatting
    ws.merge_cells('A1:D1')
    ws['A1'] = "Executive Sales Report"
    ws['A1'].font = Font(size=18, bold=True, color='FFFFFF')
    ws['A1'].fill = PatternFill(start_color='203764', end_color='203764', fill_type='solid')
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30
    
    # Date and metadata
    ws['A3'] = "Report Generated:"
    ws['B3'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    ws['A3'].font = Font(bold=True)
    
    # Key metrics section
    ws['A5'] = "Key Metrics"
    ws['A5'].font = Font(size=14, bold=True)
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    metrics = [
        ["Total Revenue", f"${data['Total_Revenue'].sum():,.2f}"],
        ["Total Units Sold", f"{data['Units_Sold'].sum():,}"],
        ["Average Order Value", f"${data['Total_Revenue'].mean():.2f}"],
        ["Number of Transactions", len(data)]
    ]
    
    row = 6
    for metric in metrics:
        ws[f'A{row}'] = metric[0]
        ws[f'B{row}'] = metric[1]
        ws[f'A{row}'].font = Font(bold=True)
        ws[f'A{row}'].border = thin_border
        ws[f'B{row}'].border = thin_border
        row += 1
    
    # Product performance table
    ws[f'A{row + 2}'] = "Product Performance"
    ws[f'A{row + 2}'].font = Font(size=14, bold=True)
    
    # Headers
    headers = ['Product', 'Total Revenue']
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=row + 3, column=col_idx, value=header)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        cell.alignment = Alignment(horizontal='center')
        cell.border = thin_border
    
    # Data
    for idx, row_data in enumerate(product_summary.itertuples(index=False), start=row + 4):
        ws.cell(row=idx, column=1, value=row_data.Product).border = thin_border
        ws.cell(row=idx, column=2, value=row_data.Total_Revenue).border = thin_border
    
    # Auto-size columns
    ws.column_dimensions['A'].width = 25
    ws.column_dimensions['B'].width = 20
    
    wb.save('custom_executive_report.xlsx')
    print("✓ Created custom_executive_report.xlsx with advanced formatting")


if __name__ == "__main__":
    print("=" * 60)
    print("Excel Automation - Reporting Examples")
    print("=" * 60)
    
    # Run all examples
    example_basic_report()
    example_summary_report()
    example_multi_section_report()
    example_trend_report()
    example_custom_formatted_report()
    
    print("\n" + "=" * 60)
    print("All reporting examples completed successfully!")
    print("=" * 60)
    print("\nGenerated reports:")
    print("  - sales_report.xlsx")
    print("  - product_summary.xlsx")
    print("  - multi_section_report.xlsx")
    print("  - trend_report.xlsx")
    print("  - custom_executive_report.xlsx")
