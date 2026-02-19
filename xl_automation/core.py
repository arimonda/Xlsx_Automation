"""
Excel Automation Module
Provides comprehensive functionality for automating Excel operations
Supports .xls (Excel 97-2003), .xlsx (Excel 2007+), and .xlsb (Binary) formats
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import xlrd
import xlwt
from xlutils.copy import copy as xlutils_copy
import os
import sys
import time
import atexit
from datetime import datetime
from typing import List, Dict, Any, Optional, Union

_HAS_WIN32COM = False
try:
    import win32com.client
    import pythoncom
    from pywintypes import com_error
    _HAS_WIN32COM = True
except ImportError:
    pass

_HAS_PYXLSB = False
try:
    from pyxlsb import open_workbook as open_xlsb
    _HAS_PYXLSB = True
except ImportError:
    pass

_HAS_POPUP_HANDLER = False
try:
    from .popup_handler import PopupHandler, PopupRule
    _HAS_POPUP_HANDLER = True
except ImportError:
    pass


class ExcelAutomation:
    """Main class for Excel automation operations"""
    
    SUPPORTED_EXTENSIONS = {'.xlsx', '.xls', '.xlsb', '.xlsm'}

    def __init__(self, file_path: str, use_com: Optional[bool] = None,
                 visible: bool = False, popup_rules: Optional[List] = None):
        """
        Initialize Excel automation.

        Args:
            file_path: Path to Excel file (.xls, .xlsx, .xlsb, .xlsm)
            use_com: Force COM automation (True), force library mode (False),
                     or auto-detect (None -- uses COM for .xlsb/.xlsm).
            visible: Whether to show Excel window when using COM mode.
            popup_rules: List of PopupRule objects for handling interactive
                         popups (security dialogs, forms, decision prompts).
                         Only used in COM mode.
        """
        self.file_path = file_path
        self.file_extension = os.path.splitext(file_path)[1].lower()
        self.workbook = None
        self.sheet = None

        if self.file_extension not in self.SUPPORTED_EXTENSIONS:
            raise ValueError(f"Unsupported file format: {self.file_extension}")

        if use_com is True:
            self._use_com = True
        elif use_com is False:
            self._use_com = False
        else:
            self._use_com = self.file_extension in ('.xlsb', '.xlsm')

        self._com: Optional[ExcelCOMAutomation] = None
        self._visible = visible
        self._popup_rules = popup_rules

    def load_workbook(self) -> None:
        """Load Excel workbook based on file extension"""
        if self._use_com:
            self._com = ExcelCOMAutomation(
                self.file_path, visible=self._visible,
                popup_rules=self._popup_rules,
            )
            self._com.load_workbook()
            self.workbook = self._com.workbook
            return

        if self.file_extension in ('.xlsx', '.xlsm'):
            if os.path.exists(self.file_path):
                self.workbook = openpyxl.load_workbook(self.file_path)
            else:
                self.workbook = openpyxl.Workbook()
        elif self.file_extension == '.xls':
            if os.path.exists(self.file_path):
                self.workbook = xlrd.open_workbook(self.file_path, formatting_info=True)
            else:
                self.workbook = xlwt.Workbook()
    
    def save_workbook(self, output_path: Optional[str] = None) -> None:
        """Save the workbook"""
        if self._com:
            self._com.save_workbook(output_path)
            return

        target = output_path or self.file_path
        if self.file_extension in ('.xlsx', '.xlsm'):
            self.workbook.save(target)
            print(f"Workbook saved: {target}")
        elif self.file_extension == '.xls':
            self.workbook.save(target)
            print(f"Workbook saved: {target}")
    
    def create_sheet(self, sheet_name: str) -> None:
        """
        Create a new sheet
        
        Args:
            sheet_name: Name of the new sheet
        """
        if self._com:
            self._com.create_sheet(sheet_name)
            return

        if self.file_extension in ('.xlsx', '.xlsm'):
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
        if self._com:
            self._com.select_sheet(sheet_name=sheet_name, sheet_index=sheet_index)
            self.sheet = self._com.sheet
            return

        if self.file_extension in ('.xlsx', '.xlsm'):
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
        if self._com:
            self._com.write_data(row, col, value, sheet_name)
            return

        if self.file_extension in ('.xlsx', '.xlsm'):
            if sheet_name:
                sheet = self.workbook[sheet_name]
            else:
                sheet = self.sheet
            sheet.cell(row=row, column=col, value=value)
            print(f"Data written to cell ({row}, {col}): {value}")
        elif self.file_extension == '.xls':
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
        if self._com:
            return self._com.read_data(row, col, sheet_name)

        if self.file_extension in ('.xlsx', '.xlsm'):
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
        if self._com:
            self._com.write_row(row, data, start_col, sheet_name)
            return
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
        if self._com:
            self._com.write_column(col, data, start_row, sheet_name)
            return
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
        if self._com:
            return self._com.read_range(start_row, start_col, end_row, end_col, sheet_name)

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
        Apply styling to a cell (XLSX/XLSB/XLSM)
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            font_name: Font name
            font_size: Font size
            bold: Bold text
            bg_color: Background color (hex without #)
            font_color: Font color (hex without #)
        """
        if self._com:
            self._com.apply_style_com(row, col, font_name, font_size, bold, bg_color, font_color)
            return

        if self.file_extension not in ('.xlsx', '.xlsm'):
            print("Styling only available for .xlsx/.xlsm files (or via COM for .xlsb)")
            return
        
        cell = self.sheet.cell(row=row, column=col)
        cell.font = Font(name=font_name, size=font_size, bold=bold, color=font_color)
        
        if bg_color:
            cell.fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type='solid')
        
        print(f"Style applied to cell ({row}, {col})")
    
    def auto_size_columns(self) -> None:
        """Auto-size all columns based on content"""
        if self._com:
            self._com.auto_size_columns()
            return

        if self.file_extension not in ('.xlsx', '.xlsm'):
            print("Auto-sizing only available for .xlsx/.xlsm files (or via COM for .xlsb)")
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
        Add a formula to a cell
        
        Args:
            row: Row number (1-indexed)
            col: Column number (1-indexed)
            formula: Excel formula (e.g., '=SUM(A1:A10)')
            sheet_name: Optional sheet name
        """
        if self._com:
            self._com.add_formula(row, col, formula, sheet_name)
            return

        if self.file_extension not in ('.xlsx', '.xlsm'):
            print("Formulas only available for .xlsx/.xlsm files (or via COM for .xlsb)")
            return
        
        if sheet_name:
            sheet = self.workbook[sheet_name]
        else:
            sheet = self.sheet
        
        sheet.cell(row=row, column=col, value=formula)
        print(f"Formula added to cell ({row}, {col}): {formula}")
    
    def get_sheet_names(self) -> List[str]:
        """Get all sheet names in the workbook"""
        if self._com:
            return self._com.get_sheet_names()
        if self.file_extension in ('.xlsx', '.xlsm'):
            return self.workbook.sheetnames
        elif self.file_extension == '.xls':
            return self.workbook.sheet_names()
    
    def delete_sheet(self, sheet_name: str) -> None:
        """Delete a sheet from the workbook"""
        if self._com:
            self._com.delete_sheet(sheet_name)
            return
        if self.file_extension in ('.xlsx', '.xlsm'):
            if sheet_name in self.workbook.sheetnames:
                del self.workbook[sheet_name]
                print(f"Sheet '{sheet_name}' deleted")
            else:
                print(f"Sheet '{sheet_name}' not found")
        else:
            print("Sheet deletion not supported for .xls files")

    def close(self) -> None:
        """Close the workbook and release resources. Essential for COM mode."""
        if self._com:
            self._com.quit()
            self._com = None


class ExcelCOMAutomation:
    """
    Excel COM automation for .xlsb files and popup-free operation.
    Uses win32com to drive the real Excel application, suppressing every
    type of dialog/popup that Excel can throw.

    Requires: pywin32 (win32com) and Microsoft Excel installed on Windows.
    """

    _instances: list = []

    def __init__(self, file_path: str, visible: bool = False, read_only: bool = False,
                 popup_rules: Optional[List] = None):
        self.file_path = os.path.abspath(file_path)
        self.file_extension = os.path.splitext(file_path)[1].lower()
        self.visible = visible
        self.read_only = read_only
        self.app = None
        self.workbook = None
        self.sheet = None
        self._owns_app = False
        self._popup_handler = None
        self._popup_rules = popup_rules or []

        if not _HAS_WIN32COM:
            raise ImportError(
                "pywin32 is required for .xlsb / COM automation. "
                "Install it with: pip install pywin32"
            )

        ExcelCOMAutomation._instances.append(self)

    def _suppress_all_popups(self) -> None:
        """Suppress every known category of Excel popup/dialog."""
        app = self.app
        app.DisplayAlerts = False
        app.AskToUpdateLinks = False
        app.AlertBeforeOverwriting = False
        app.ScreenUpdating = not self.visible
        app.EnableEvents = False

        # msoAutomationSecurityForceDisable = 3
        try:
            app.AutomationSecurity = 3
        except Exception:
            pass

        # Disable Protected View for all sources
        try:
            pv = app.ProtectedViewWindows
            _ = pv.Count  # force COM binding
        except Exception:
            pass
        try:
            app.Application.FileValidation = 0  # msoFileValidationSkip
        except Exception:
            pass

    def _disable_protected_view_settings(self) -> None:
        """Attempt to disable Protected View via registry-style trust settings."""
        try:
            ts = self.app.Application.TrustCenter
            pvs = ts.ProtectedViewSettings if hasattr(ts, 'ProtectedViewSettings') else None
            if pvs:
                pvs.EnableInternetFilesInPV = False
                pvs.EnableUnsafeLocationsInPV = False
                pvs.EnableAttachmentsInPV = False
        except Exception:
            pass

    def load_workbook(self) -> None:
        """Open the workbook in Excel COM with popup handling active."""
        pythoncom.CoInitialize()
        self.app = win32com.client.DispatchEx("Excel.Application")
        self._owns_app = True
        self.app.Visible = self.visible

        self._suppress_all_popups()
        self._disable_protected_view_settings()

        # Start the popup handler BEFORE opening the file so it can catch
        # any dialogs that appear during load (security, macros, forms, etc.)
        excel_pid = None
        try:
            import win32process
            _, excel_pid = win32process.GetWindowThreadProcessId(
                self.app.Hwnd if hasattr(self.app, 'Hwnd') else 0
            )
        except Exception:
            pass

        if self._popup_rules and _HAS_POPUP_HANDLER:
            self._popup_handler = PopupHandler(
                excel_pid=excel_pid,
                rules=list(self._popup_rules),
            )
            self._popup_handler.start()
            time.sleep(0.3)

        if os.path.exists(self.file_path):
            try:
                self.workbook = self.app.Workbooks.Open(
                    self.file_path,
                    UpdateLinks=0,
                    ReadOnly=self.read_only,
                    IgnoreReadOnlyRecommended=True,
                    Notify=False,
                    CorruptLoad=1,          # xlNormalLoad
                )
            except com_error as e:
                try:
                    self.workbook = self.app.Workbooks.Open(
                        self.file_path,
                        UpdateLinks=0,
                        ReadOnly=self.read_only,
                        IgnoreReadOnlyRecommended=True,
                        Notify=False,
                        CorruptLoad=2,      # xlRepairFile
                    )
                    print(f"Opened with repair: {self.file_path}")
                except com_error:
                    self.quit()
                    raise RuntimeError(
                        f"Cannot open file: {self.file_path}. "
                        f"Original error: {e}"
                    )
        else:
            self.workbook = self.app.Workbooks.Add()

        # Give the popup handler a moment to clear any post-open dialogs
        if self._popup_handler and self._popup_handler.is_running:
            time.sleep(1.0)

        self._suppress_all_popups()
        print(f"Workbook loaded via COM: {self.file_path}")
        if self._popup_handler:
            print(f"  Popup handler active ({len(self._popup_rules)} rules, "
                  f"pid={excel_pid})")

    def save_workbook(self, output_path: Optional[str] = None) -> None:
        """
        Save the workbook. For new files or format changes, uses SaveAs.
        Handles the 'compatibility checker' popup automatically.
        """
        self.app.DisplayAlerts = False
        target = os.path.abspath(output_path) if output_path else self.file_path
        ext = os.path.splitext(target)[1].lower()

        # Excel file format constants
        fmt_map = {
            '.xlsx': 51,   # xlOpenXMLWorkbook
            '.xlsm': 52,   # xlOpenXMLWorkbookMacroEnabled
            '.xlsb': 50,   # xlExcel12 (binary)
            '.xls':  56,   # xlExcel8
            '.csv':  6,    # xlCSV
        }
        file_format = fmt_map.get(ext, 50)

        try:
            self.workbook.SaveAs(target, FileFormat=file_format, ConflictResolution=2)
            self.file_path = target
            print(f"Workbook saved: {target}")
        except com_error:
            try:
                self.workbook.Save()
                print(f"Workbook saved: {self.file_path}")
            except com_error as e2:
                print(f"Error saving workbook: {e2}")

    def select_sheet(self, sheet_name: Optional[str] = None, sheet_index: int = 0) -> None:
        if sheet_name:
            self.sheet = self.workbook.Sheets(sheet_name)
        else:
            self.sheet = self.workbook.Sheets(sheet_index + 1)  # COM is 1-indexed
        print(f"Selected sheet: {self.sheet.Name}")

    def create_sheet(self, sheet_name: str) -> None:
        for i in range(1, self.workbook.Sheets.Count + 1):
            if self.workbook.Sheets(i).Name == sheet_name:
                print(f"Sheet '{sheet_name}' already exists")
                return
        new_sheet = self.workbook.Sheets.Add(After=self.workbook.Sheets(self.workbook.Sheets.Count))
        new_sheet.Name = sheet_name
        print(f"Sheet '{sheet_name}' created")

    def get_sheet_names(self) -> List[str]:
        return [self.workbook.Sheets(i).Name for i in range(1, self.workbook.Sheets.Count + 1)]

    def delete_sheet(self, sheet_name: str) -> None:
        self.app.DisplayAlerts = False
        try:
            self.workbook.Sheets(sheet_name).Delete()
            print(f"Sheet '{sheet_name}' deleted")
        except com_error:
            print(f"Sheet '{sheet_name}' not found")

    def read_data(self, row: int, col: int, sheet_name: Optional[str] = None) -> Any:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        value = sheet.Cells(row, col).Value
        return value

    def write_data(self, row: int, col: int, value: Any, sheet_name: Optional[str] = None) -> None:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        sheet.Cells(row, col).Value = value

    def write_row(self, row: int, data: List[Any], start_col: int = 1, sheet_name: Optional[str] = None) -> None:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        for idx, value in enumerate(data):
            sheet.Cells(row, start_col + idx).Value = value

    def write_column(self, col: int, data: List[Any], start_row: int = 1, sheet_name: Optional[str] = None) -> None:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        for idx, value in enumerate(data):
            sheet.Cells(start_row + idx, col).Value = value

    def read_range(self, start_row: int, start_col: int, end_row: int, end_col: int,
                   sheet_name: Optional[str] = None) -> List[List[Any]]:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        rng = sheet.Range(
            sheet.Cells(start_row, start_col),
            sheet.Cells(end_row, end_col)
        )
        raw = rng.Value
        if raw is None:
            return [[None] * (end_col - start_col + 1)] * (end_row - start_row + 1)
        if not isinstance(raw, tuple):
            return [[raw]]
        return [list(r) for r in raw]

    def add_formula(self, row: int, col: int, formula: str, sheet_name: Optional[str] = None) -> None:
        sheet = self.workbook.Sheets(sheet_name) if sheet_name else self.sheet
        sheet.Cells(row, col).Formula = formula

    def apply_style_com(self, row: int, col: int, font_name: str = 'Arial',
                        font_size: int = 11, bold: bool = False,
                        bg_color: Optional[str] = None, font_color: str = '000000') -> None:
        """Apply styling to a cell via COM."""
        sheet = self.sheet
        cell = sheet.Cells(row, col)
        cell.Font.Name = font_name
        cell.Font.Size = font_size
        cell.Font.Bold = bold

        if font_color and font_color != '000000':
            r, g, b = int(font_color[:2], 16), int(font_color[2:4], 16), int(font_color[4:6], 16)
            cell.Font.Color = r + (g << 8) + (b << 16)

        if bg_color:
            r, g, b = int(bg_color[:2], 16), int(bg_color[2:4], 16), int(bg_color[4:6], 16)
            cell.Interior.Color = r + (g << 8) + (b << 16)

    def auto_size_columns(self) -> None:
        self.sheet.Columns.AutoFit()
        print("Columns auto-sized")

    def add_popup_rule(self, rule) -> None:
        """Add a popup rule at runtime (handler must be started)."""
        if self._popup_handler:
            self._popup_handler.add_rule(rule)
        else:
            self._popup_rules.append(rule)

    @property
    def popup_handler(self):
        """Access the popup handler for inspection (e.g. handler.handled_log)."""
        return self._popup_handler

    def run_macro(self, macro_name: str, *args) -> Any:
        """Run a VBA macro by name (useful for .xlsb/.xlsm files)."""
        self.app.DisplayAlerts = False
        try:
            result = self.app.Run(macro_name, *args)
            print(f"Macro '{macro_name}' executed")
            return result
        except com_error as e:
            print(f"Error running macro '{macro_name}': {e}")
            return None

    def close_workbook(self, save: bool = False) -> None:
        """Close the workbook without save prompt."""
        if self.workbook:
            self.app.DisplayAlerts = False
            try:
                self.workbook.Close(SaveChanges=save)
            except Exception:
                pass
            self.workbook = None
            self.sheet = None

    def quit(self) -> None:
        """Quit the Excel application, stop the popup handler, and release COM objects."""
        if self._popup_handler:
            try:
                self._popup_handler.stop()
            except Exception:
                pass
            self._popup_handler = None

        try:
            if self.workbook:
                self.close_workbook(save=False)
            if self.app and self._owns_app:
                self.app.DisplayAlerts = False
                self.app.Quit()
        except Exception:
            pass
        finally:
            self.sheet = None
            self.workbook = None
            self.app = None
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            if self in ExcelCOMAutomation._instances:
                ExcelCOMAutomation._instances.remove(self)

    def __enter__(self):
        self.load_workbook()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.quit()
        return False

    def __del__(self):
        self.quit()

    @staticmethod
    def _cleanup_all():
        for inst in list(ExcelCOMAutomation._instances):
            inst.quit()


atexit.register(ExcelCOMAutomation._cleanup_all)


def read_xlsb_with_pyxlsb(file_path: str, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """
    Lightweight .xlsb reader using pyxlsb (no Excel installation needed).
    Read-only -- use ExcelCOMAutomation for write operations.
    """
    if not _HAS_PYXLSB:
        raise ImportError("pyxlsb is required. Install with: pip install pyxlsb")

    rows = []
    with open_xlsb(file_path) as wb:
        target = sheet_name if sheet_name else wb.sheets[0]
        with wb.get_sheet(target) as sheet:
            for row in sheet.rows():
                rows.append([item.v for item in row])

    if not rows:
        return pd.DataFrame()

    df = pd.DataFrame(rows[1:], columns=rows[0])
    return df


class ExcelBulkOperations:
    """Class for bulk operations on Excel files"""
    
    @staticmethod
    def _read_any_excel(file_path: str, sheet_name=None) -> pd.DataFrame:
        """Read any supported Excel format (.xlsx, .xls, .xlsb) into a DataFrame."""
        ext = os.path.splitext(file_path)[1].lower()
        if ext == '.xlsb':
            if _HAS_PYXLSB:
                return read_xlsb_with_pyxlsb(file_path, sheet_name)
            return pd.read_excel(file_path, sheet_name=sheet_name, engine='pyxlsb')
        return pd.read_excel(file_path, sheet_name=sheet_name)

    @staticmethod
    def merge_excel_files(file_paths: List[str], output_path: str, sheet_name: str = 'Merged') -> None:
        """
        Merge multiple Excel files into one
        
        Args:
            file_paths: List of Excel file paths to merge (.xlsx, .xls, .xlsb)
            output_path: Output file path
            sheet_name: Name of the merged sheet
        """
        all_data = []
        
        for file_path in file_paths:
            df = ExcelBulkOperations._read_any_excel(file_path)
            all_data.append(df)
        
        merged_df = pd.concat(all_data, ignore_index=True)
        merged_df.to_excel(output_path, sheet_name=sheet_name, index=False)
        print(f"Merged {len(file_paths)} files into {output_path}")
    
    @staticmethod
    def split_excel_by_column(file_path: str, column_name: str, output_dir: str) -> None:
        """
        Split an Excel file into multiple files based on unique values in a column
        
        Args:
            file_path: Input Excel file path (.xlsx, .xls, .xlsb)
            column_name: Column name to split by
            output_dir: Directory to save split files
        """
        os.makedirs(output_dir, exist_ok=True)
        
        df = ExcelBulkOperations._read_any_excel(file_path)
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
    def convert_xlsb_to_xlsx(xlsb_path: str, xlsx_path: Optional[str] = None) -> None:
        """
        Convert .xlsb (binary) file to .xlsx format.
        
        Args:
            xlsb_path: Input .xlsb file path
            xlsx_path: Output .xlsx file path (optional)
        """
        if xlsx_path is None:
            xlsx_path = xlsb_path.replace('.xlsb', '.xlsx')

        df = ExcelBulkOperations._read_any_excel(xlsb_path)
        df.to_excel(xlsx_path, index=False, engine='openpyxl')
        print(f"Converted {xlsb_path} to {xlsx_path}")
    
    @staticmethod
    def excel_to_csv(excel_path: str, csv_path: Optional[str] = None, sheet_name: Optional[str] = None) -> None:
        """
        Convert Excel file to CSV (.xlsx, .xls, .xlsb supported)
        
        Args:
            excel_path: Input Excel file path
            csv_path: Output CSV file path (optional)
            sheet_name: Sheet name to convert (optional, defaults to first sheet)
        """
        if csv_path is None:
            csv_path = excel_path.replace('.xlsb', '.csv').replace('.xlsx', '.csv').replace('.xls', '.csv')
        
        df = ExcelBulkOperations._read_any_excel(excel_path, sheet_name=sheet_name)
        df.to_csv(csv_path, index=False)
        print(f"Converted {excel_path} to {csv_path}")
    
    @staticmethod
    def find_and_replace(file_path: str, find_value: Any, replace_value: Any, 
                        output_path: Optional[str] = None) -> None:
        """
        Find and replace values in an Excel file (.xlsx, .xls, .xlsb)
        
        Args:
            file_path: Input Excel file path
            find_value: Value to find
            replace_value: Value to replace with
            output_path: Output file path (optional, overwrites input if not provided)
        """
        if output_path is None:
            ext = os.path.splitext(file_path)[1].lower()
            output_path = file_path if ext != '.xlsb' else file_path.replace('.xlsb', '.xlsx')
        
        df = ExcelBulkOperations._read_any_excel(file_path)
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
    print("Available classes: ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter")
    print(f"  win32com (COM/XLSB write): {'available' if _HAS_WIN32COM else 'NOT installed'}")
    print(f"  pyxlsb (XLSB read):        {'available' if _HAS_PYXLSB else 'NOT installed'}")
