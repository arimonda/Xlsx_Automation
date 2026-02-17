"""
Excel Automation Module
Provides comprehensive functionality for automating Excel operations
Supports both .xls (Excel 97-2003) and .xlsx (Excel 2007+) formats
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import xlrd
import xlwt
from xlutils.copy import copy as xlutils_copy
import os
from datetime import datetime
from typing import List, Dict, Any, Optional, Union


class ExcelAutomation:
    """Main class for Excel automation operations"""
    
    def __init__(self, file_path: str):
        """
        Initialize Excel automation
        
        Args:
            file_path: Path to Excel file (.xls or .xlsx)
        """
        self.file_path = file_path
        self.file_extension = os.path.splitext(file_path)[1].lower()
        self.workbook = None
        self.sheet = None
        
    def load_workbook(self) -> None:
        """Load Excel workbook based on file extension"""
        if self.file_extension == '.xlsx':
            if os.path.exists(self.file_path):
                self.workbook = openpyxl.load_workbook(self.file_path)
            else:
                self.workbook = openpyxl.Workbook()
        elif self.file_extension == '.xls':
            if os.path.exists(self.file_path):
                # For .xls files, use xlrd for reading
                self.workbook = xlrd.open_workbook(self.file_path, formatting_info=True)
            else:
                # For new .xls files, create with xlwt
                self.workbook = xlwt.Workbook()
        else:
            raise ValueError(f"Unsupported file format: {self.file_extension}")
    
    def save_workbook(self) -> None:
        """Save the workbook"""
        if self.file_extension == '.xlsx':
            self.workbook.save(self.file_path)
            print(f"Workbook saved: {self.file_path}")
        elif self.file_extension == '.xls':
            self.workbook.save(self.file_path)
            print(f"Workbook saved: {self.file_path}")
    
    def create_sheet(self, sheet_name: str) -> None:
        """
        Create a new sheet
        
        Args:
            sheet_name: Name of the new sheet
        """
        if self.file_extension == '.xlsx':
            if sheet_name not in self.workbook.sheetnames:
                self.workbook.create_sheet(sheet_name)
                print(f"Sheet '{sheet_name}' created")
            else:
                print(f"Sheet '{sheet_name}' already exists")
        elif self.file_extension == '.xls':
            self.workbook.add_sheet(sheet_name)
            print(f"Sheet '{sheet_name}' created")
    
    def select_sheet(self, sheet_name: Optional[str] = None, sheet_index: int = 0) -> None:
        """
        Select a sheet to work with
        
        Args:
            sheet_name: Name of the sheet to select
            sheet_index: Index of the sheet (used if sheet_name is None)
        """
        if self.file_extension == '.xlsx':
            if sheet_name:
                self.sheet = self.workbook[sheet_name]
            else:
                self.sheet = self.workbook.worksheets[sheet_index]
            print(f"Selected sheet: {self.sheet.title}")
        elif self.file_extension == '.xls':
            if sheet_name:
                self.sheet = self.workbook.sheet_by_name(sheet_name)
            else:
                self.sheet = self.workbook.sheet_by_index(sheet_index)
            print(f"Selected sheet: {self.sheet.name}")
    
    def write_data(self, row: int, col: int, value: Any, sheet_name: Optional[str] = None) -> None:
        """
        Write data to a specific cell
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            value: Value to write
            sheet_name: Optional sheet name
        """
        if self.file_extension == '.xlsx':
            if sheet_name:
                sheet = self.workbook[sheet_name]
            else:
                sheet = self.sheet
            sheet.cell(row=row, column=col, value=value)
            print(f"Data written to cell ({row}, {col}): {value}")
        elif self.file_extension == '.xls':
            # For .xls, we need to use xlwt for writing
            if sheet_name:
                sheet = self.workbook.get_sheet(sheet_name)
            else:
                sheet = self.sheet
            sheet.write(row - 1, col - 1, value)  # xlwt uses 0-indexed
            print(f"Data written to cell ({row}, {col}): {value}")
    
    def read_data(self, row: int, col: int, sheet_name: Optional[str] = None) -> Any:
        """
        Read data from a specific cell
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            sheet_name: Optional sheet name
            
        Returns:
            Cell value
        """
        if self.file_extension == '.xlsx':
            if sheet_name:
                sheet = self.workbook[sheet_name]
            else:
                sheet = self.sheet
            value = sheet.cell(row=row, column=col).value
            print(f"Data read from cell ({row}, {col}): {value}")
            return value
        elif self.file_extension == '.xls':
            if sheet_name:
                sheet = self.workbook.sheet_by_name(sheet_name)
            else:
                sheet = self.sheet
            value = sheet.cell_value(row - 1, col - 1)  # xlrd uses 0-indexed
            print(f"Data read from cell ({row}, {col}): {value}")
            return value
    
    def write_row(self, row: int, data: List[Any], start_col: int = 1, sheet_name: Optional[str] = None) -> None:
        """
        Write a row of data
        
        Args:
            row: Row number (1-indexed)
            data: List of values to write
            start_col: Starting column (1-indexed)
            sheet_name: Optional sheet name
        """
        for idx, value in enumerate(data):
            self.write_data(row, start_col + idx, value, sheet_name)
    
    def write_column(self, col: int, data: List[Any], start_row: int = 1, sheet_name: Optional[str] = None) -> None:
        """
        Write a column of data
        
        Args:
            col: Column number (1-indexed)
            data: List of values to write
            start_row: Starting row (1-indexed)
            sheet_name: Optional sheet name
        """
        for idx, value in enumerate(data):
            self.write_data(start_row + idx, col, value, sheet_name)
    
    def read_range(self, start_row: int, start_col: int, end_row: int, end_col: int, 
                   sheet_name: Optional[str] = None) -> List[List[Any]]:
        """
        Read a range of cells
        
        Args:
            start_row: Starting row (1-indexed)
            start_col: Starting column (1-indexed)
            end_row: Ending row (1-indexed)
            end_col: Ending column (1-indexed)
            sheet_name: Optional sheet name
            
        Returns:
            2D list of cell values
        """
        data = []
        for row in range(start_row, end_row + 1):
            row_data = []
            for col in range(start_col, end_col + 1):
                value = self.read_data(row, col, sheet_name)
                row_data.append(value)
            data.append(row_data)
        return data
    
    def apply_style_xlsx(self, row: int, col: int, font_name: str = 'Arial', 
                         font_size: int = 11, bold: bool = False, 
                         bg_color: Optional[str] = None, font_color: str = '000000') -> None:
        """
        Apply styling to a cell (XLSX only)
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            font_name: Font name
            font_size: Font size
            bold: Bold text
            bg_color: Background color (hex without #)
            font_color: Font color (hex without #)
        """
        if self.file_extension != '.xlsx':
            print("Styling only available for .xlsx files")
            return
        
        cell = self.sheet.cell(row=row, column=col)
        cell.font = Font(name=font_name, size=font_size, bold=bold, color=font_color)
        
        if bg_color:
            cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
        
        print(f"Style applied to cell ({row}, {col})")
    
    def auto_size_columns(self) -> None:
        """Auto-size all columns based on content (XLSX only)"""
        if self.file_extension != '.xlsx':
            print("Auto-sizing only available for .xlsx files")
            return
        
        for column in self.sheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = min(max_length + 2, 50)
            self.sheet.column_dimensions[column_letter].width = adjusted_width
        
        print("Columns auto-sized")
    
    def add_formula(self, row: int, col: int, formula: str, sheet_name: Optional[str] = None) -> None:
        """
        Add a formula to a cell (XLSX only)
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            formula: Excel formula (e.g., '=SUM(A1:A10)')
            sheet_name: Optional sheet name
        """
        if self.file_extension != '.xlsx':
            print("Formulas only available for .xlsx files")
            return
        
        if sheet_name:
            sheet = self.workbook[sheet_name]
        else:
            sheet = self.sheet
        
        sheet.cell(row=row, column=col, value=formula)
        print(f"Formula added to cell ({row}, {col}): {formula}")
    
    def get_sheet_names(self) -> List[str]:
        """Get all sheet names in the workbook"""
        if self.file_extension == '.xlsx':
            return self.workbook.sheetnames
        elif self.file_extension == '.xls':
            return self.workbook.sheet_names()
    
    def delete_sheet(self, sheet_name: str) -> None:
        """Delete a sheet from the workbook"""
        if self.file_extension == '.xlsx':
            if sheet_name in self.workbook.sheetnames:
                del self.workbook[sheet_name]
                print(f"Sheet '{sheet_name}' deleted")
            else:
                print(f"Sheet '{sheet_name}' not found")
        else:
            print("Sheet deletion not supported for .xls files")


class ExcelBulkOperations:
    """Class for bulk operations on Excel files"""
    
    @staticmethod
    def merge_excel_files(file_paths: List[str], output_path: str, sheet_name: str = 'Merged') -> None:
        """
        Merge multiple Excel files into one
        
        Args:
            file_paths: List of Excel file paths to merge
            output_path: Output file path
            sheet_name: Name of the merged sheet
        """
        all_data = []
        
        for file_path in file_paths:
            df = pd.read_excel(file_path)
            all_data.append(df)
        
        merged_df = pd.concat(all_data, ignore_index=True)
        merged_df.to_excel(output_path, sheet_name=sheet_name, index=False)
        print(f"Merged {len(file_paths)} files into {output_path}")
    
    @staticmethod
    def split_excel_by_column(file_path: str, column_name: str, output_dir: str) -> None:
        """
        Split an Excel file into multiple files based on unique values in a column
        
        Args:
            file_path: Input Excel file path
            column_name: Column name to split by
            output_dir: Directory to save split files
        """
        os.makedirs(output_dir, exist_ok=True)
        
        df = pd.read_excel(file_path)
        unique_values = df[column_name].unique()
        
        for value in unique_values:
            filtered_df = df[df[column_name] == value]
            output_file = os.path.join(output_dir, f"{value}.xlsx")
            filtered_df.to_excel(output_file, index=False)
            print(f"Created {output_file}")
    
    @staticmethod
    def convert_xls_to_xlsx(xls_path: str, xlsx_path: Optional[str] = None) -> None:
        """
        Convert .xls file to .xlsx format
        
        Args:
            xls_path: Input .xls file path
            xlsx_path: Output .xlsx file path (optional)
        """
        if xlsx_path is None:
            xlsx_path = xls_path.replace('.xls', '.xlsx')
        
        df = pd.read_excel(xls_path)
        df.to_excel(xlsx_path, index=False, engine='openpyxl')
        print(f"Converted {xls_path} to {xlsx_path}")
    
    @staticmethod
    def excel_to_csv(excel_path: str, csv_path: Optional[str] = None, sheet_name: Optional[str] = None) -> None:
        """
        Convert Excel file to CSV
        
        Args:
            excel_path: Input Excel file path
            csv_path: Output CSV file path (optional)
            sheet_name: Sheet name to convert (optional, defaults to first sheet)
        """
        if csv_path is None:
            csv_path = excel_path.replace('.xlsx', '.csv').replace('.xls', '.csv')
        
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        df.to_csv(csv_path, index=False)
        print(f"Converted {excel_path} to {csv_path}")
    
    @staticmethod
    def find_and_replace(file_path: str, find_value: Any, replace_value: Any, 
                        output_path: Optional[str] = None) -> None:
        """
        Find and replace values in an Excel file
        
        Args:
            file_path: Input Excel file path
            find_value: Value to find
            replace_value: Value to replace with
            output_path: Output file path (optional, overwrites input if not provided)
        """
        if output_path is None:
            output_path = file_path
        
        df = pd.read_excel(file_path)
        df = df.replace(find_value, replace_value)
        df.to_excel(output_path, index=False)
        print(f"Replaced '{find_value}' with '{replace_value}' in {output_path}")


class ExcelReporter:
    """Class for generating Excel reports"""
    
    def __init__(self, file_path: str):
        """Initialize Excel reporter"""
        self.file_path = file_path
        self.workbook = openpyxl.Workbook()
        self.sheet = self.workbook.active
    
    def create_report(self, data: pd.DataFrame, title: str = "Report", 
                     include_summary: bool = True) -> None:
        """
        Create a formatted report from DataFrame
        
        Args:
            data: Pandas DataFrame
            title: Report title
            include_summary: Include summary statistics
        """
        # Write title
        self.sheet['A1'] = title
        self.sheet['A1'].font = Font(size=16, bold=True)
        
        # Write date
        self.sheet['A2'] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        
        # Write data starting from row 4
        start_row = 4
        
        # Write headers
        for col_idx, column in enumerate(data.columns, start=1):
            cell = self.sheet.cell(row=start_row, column=col_idx, value=column)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            cell.font = Font(color='FFFFFF', bold=True)
        
        # Write data
        for row_idx, row in enumerate(data.itertuples(index=False), start=start_row + 1):
            for col_idx, value in enumerate(row, start=1):
                self.sheet.cell(row=row_idx, column=col_idx, value=value)
        
        # Add summary if requested
        if include_summary:
            summary_row = start_row + len(data) + 2
            self.sheet.cell(row=summary_row, column=1, value="Summary Statistics")
            self.sheet.cell(row=summary_row, column=1).font = Font(bold=True)
            
            numeric_cols = data.select_dtypes(include=['number']).columns
            for idx, col in enumerate(numeric_cols, start=1):
                self.sheet.cell(row=summary_row + idx, column=1, value=f"{col} - Average:")
                avg_formula = f"=AVERAGE({get_column_letter(idx)}{start_row + 1}:{get_column_letter(idx)}{start_row + len(data)})"
                self.sheet.cell(row=summary_row + idx, column=2, value=avg_formula)
        
        # Auto-size columns
        for column in self.sheet.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            self.sheet.column_dimensions[column_letter].width = adjusted_width
    
    def save_report(self) -> None:
        """Save the report"""
        self.workbook.save(self.file_path)
        print(f"Report saved: {self.file_path}")


if __name__ == "__main__":
    print("Excel Automation Module loaded successfully!")
    print("Available classes: ExcelAutomation, ExcelBulkOperations, ExcelReporter")
