"""
xl_automation — Excel Automation Framework
=============================================
Automate .xlsx, .xls, .xlsb, .xlsm files with keyword-driven configs,
COM popup handling, and record-and-replay.

Public API (importable from the package directly):

    from xl_automation import ExcelAutomation
    from xl_automation import ExcelBulkOperations, ExcelReporter
    from xl_automation import ExcelCOMAutomation
"""

from .core import (
    ExcelAutomation,
    ExcelCOMAutomation,
    ExcelBulkOperations,
    ExcelReporter,
    _HAS_WIN32COM,
    _HAS_PYXLSB,
    _HAS_POPUP_HANDLER,
)

from .evidence import (
    capture_screenshot,
    evaluate_assertion,
    AssertionResult,
    VideoRecorder,
    generate_html_report,
)

__all__ = [
    "ExcelAutomation",
    "ExcelCOMAutomation",
    "ExcelBulkOperations",
    "ExcelReporter",
    "_HAS_WIN32COM",
    "_HAS_PYXLSB",
    "_HAS_POPUP_HANDLER",
    "capture_screenshot",
    "evaluate_assertion",
    "AssertionResult",
    "VideoRecorder",
    "generate_html_report",
]
