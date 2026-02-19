"""
Keyword-Driven Test/Automation Engine
=====================================
Lets non-developers automate Excel tasks by writing simple keyword steps
in a YAML file or an Excel spreadsheet — no Python coding required.

Usage:
    python run_keywords.py  my_config.yaml
    python run_keywords.py  my_config.xlsx

Supported config formats:
    .yaml / .yml   — YAML text file
    .xlsx          — Excel spreadsheet (columns: Step, Keyword, Param1..Param6, Description)

See  templates/sample_config.yaml   for the full keyword reference.
"""

import os
import sys
import time
import logging
import traceback
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

try:
    import yaml
    _HAS_YAML = True
except ImportError:
    _HAS_YAML = False

from .core import (
    ExcelAutomation, ExcelCOMAutomation, ExcelBulkOperations, ExcelReporter,
    _HAS_WIN32COM, _HAS_POPUP_HANDLER,
)

try:
    from .popup_handler import (
        PopupRule, PopupAction, ActionType,
        click_button, fill_field, select_combo, check_box, uncheck_box,
        send_keys, close_window,
        security_ok_rule, enable_editing_rule, update_links_rule,
        readonly_edit_rule, save_prompt_rule, form_fill_rule,
        generic_click_rule, catch_all_ok_rule,
    )
except ImportError:
    pass


# ═══════════════════════════════════════════════════════════════════════════
# Logging setup
# ═══════════════════════════════════════════════════════════════════════════

LOG_FORMAT = "%(asctime)s | %(levelname)-7s | %(message)s"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"


def _setup_logger(log_file: Optional[str] = None, level: int = logging.INFO) -> logging.Logger:
    logger = logging.getLogger("keyword_engine")
    logger.setLevel(level)
    logger.handlers.clear()

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(logging.Formatter(LOG_FORMAT, DATE_FORMAT))
    logger.addHandler(console)

    if log_file:
        fh = logging.FileHandler(log_file, encoding="utf-8")
        fh.setFormatter(logging.Formatter(LOG_FORMAT, DATE_FORMAT))
        logger.addHandler(fh)

    return logger


# ═══════════════════════════════════════════════════════════════════════════
# Config loaders  (YAML + Excel)
# ═══════════════════════════════════════════════════════════════════════════

def _clean(val: Any) -> str:
    """Convert a config cell to a stripped string, handling NaN / None."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).strip()


def load_config_yaml(path: str) -> dict:
    if not _HAS_YAML:
        raise ImportError("PyYAML is required for .yaml configs.  pip install pyyaml")
    with open(path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def load_config_excel(path: str) -> dict:
    """
    Read an Excel config where:
      Sheet 'settings' (optional)  →  global settings (key/value pairs)
      Sheet 'steps'                →  keyword steps
      Sheet 'popup_rules' (optional) → popup handling rules
    """
    xls = pd.ExcelFile(path)
    config: dict = {"settings": {}, "steps": [], "popup_rules": []}

    if "settings" in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name="settings", header=None)
        for _, row in df.iterrows():
            key = _clean(row.iloc[0])
            val = _clean(row.iloc[1]) if len(row) > 1 else ""
            if key:
                config["settings"][key.lower()] = val

    steps_sheet = "steps" if "steps" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=steps_sheet)
    df.columns = [c.strip().lower() for c in df.columns]
    for _, row in df.iterrows():
        keyword = _clean(row.get("keyword", ""))
        if not keyword or keyword.startswith("#"):
            continue
        params = []
        for i in range(1, 9):
            p = _clean(row.get(f"param{i}", ""))
            if p:
                params.append(p)
        step = {
            "keyword": keyword.upper(),
            "params": params,
            "description": _clean(row.get("description", "")),
            "assert": _clean(row.get("assert", "")),
            "retry": _clean(row.get("retry", "")),
        }
        config["steps"].append(step)

    if "popup_rules" in xls.sheet_names:
        df = pd.read_excel(xls, sheet_name="popup_rules")
        df.columns = [c.strip().lower() for c in df.columns]
        for _, row in df.iterrows():
            rule_type = _clean(row.get("rule_type", "")).lower()
            if not rule_type or rule_type.startswith("#"):
                continue
            config["popup_rules"].append({
                "rule_type": rule_type,
                "title_pattern": _clean(row.get("title_pattern", "")),
                "match_text": _clean(row.get("match_text", "")),
                "button": _clean(row.get("button", "")),
                "field_values": _clean(row.get("field_values", "")),
                "name": _clean(row.get("name", "")),
            })

    return config


def load_config(path: str) -> dict:
    ext = os.path.splitext(path)[1].lower()
    if ext in (".yaml", ".yml"):
        return load_config_yaml(path)
    elif ext in (".xlsx", ".xls"):
        return load_config_excel(path)
    else:
        raise ValueError(f"Unsupported config format: {ext}  (use .yaml or .xlsx)")


# ═══════════════════════════════════════════════════════════════════════════
# Popup-rule builder from config dicts
# ═══════════════════════════════════════════════════════════════════════════

def _build_popup_rules(raw_rules: list) -> list:
    rules = []
    for r in raw_rules:
        rt = r.get("rule_type", "").lower()
        title = r.get("title_pattern", "")
        btn = r.get("button", "OK")
        name = r.get("name", rt)

        if rt == "security_ok":
            rules.append(security_ok_rule(title_pattern=title or ".*", name=name))
        elif rt == "enable_editing":
            rules.append(enable_editing_rule(name=name))
        elif rt == "update_links":
            rules.append(update_links_rule(choice=btn, name=name))
        elif rt == "readonly_edit":
            rules.append(readonly_edit_rule(name=name))
        elif rt == "save_prompt":
            rules.append(save_prompt_rule(choice=btn, name=name))
        elif rt == "click_button":
            rules.append(generic_click_rule(title or ".*", btn, name=name))
        elif rt == "form_fill":
            fv_str = r.get("field_values", "")
            fv = _parse_field_values(fv_str)
            rules.append(form_fill_rule(title or ".*", fv, submit_button=btn, name=name))
        elif rt == "click_at":
            from xl_automation.popup_handler import PopupRule, click_at as _click_at
            x = int(r.get("x_offset", 0) or 0)
            y = int(r.get("y_offset", 0) or 0)
            rules.append(PopupRule(
                match_title=title or ".*",
                actions=[_click_at(x, y)],
                priority=int(r.get("priority", 75) or 75),
                name=name,
            ))
        elif rt == "image_click":
            from xl_automation.popup_handler import PopupRule, image_click as _image_click
            img = r.get("image_path", "")
            rules.append(PopupRule(
                match_title=title or ".*",
                actions=[_image_click(img)],
                priority=int(r.get("priority", 75) or 75),
                name=name,
            ))
        elif rt == "catch_all":
            rules.append(catch_all_ok_rule(name=name))
        else:
            logging.getLogger("keyword_engine").warning("Unknown popup rule_type: %s", rt)

    return rules


def _parse_field_values(text: str) -> dict:
    """Parse 'Field1=Value1; Field2=Value2' into a dict."""
    result = {}
    if not text:
        return result
    for pair in text.split(";"):
        pair = pair.strip()
        if "=" in pair:
            k, v = pair.split("=", 1)
            result[k.strip()] = v.strip()
    return result


# ═══════════════════════════════════════════════════════════════════════════
# Keyword Engine
# ═══════════════════════════════════════════════════════════════════════════

class KeywordEngine:
    """
    Executes keyword-driven automation steps.

    Holds state (open workbooks, variables) across steps so the user
    can open a file in step 1 and read from it in step 5.
    """

    KEYWORD_HELP: Dict[str, str] = {
        # ── File operations ────────────────────────────────────────────
        "OPEN_FILE":        "Open an Excel file.          Params: file_path [, visible] [, use_com]",
        "NEW_WORKBOOK":     "Create a new empty workbook. Params: [visible]",
        "SAVE_FILE":        "Save the current workbook.   Params: [output_path]",
        "SAVE_AS":          "Save with new name/format.   Params: output_path [, file_format]",
        "CLOSE_FILE":       "Close the current workbook.",
        "CONVERT_FILE":     "Convert file format.         Params: input_path, output_path",
        "SWITCH_WORKBOOK":  "Switch active workbook.      Params: workbook_name",
        # ── Sheet operations ───────────────────────────────────────────
        "SELECT_SHEET":     "Select a sheet.              Params: sheet_name | sheet_index",
        "CREATE_SHEET":     "Create a new sheet.          Params: sheet_name",
        "DELETE_SHEET":     "Delete a sheet.              Params: sheet_name",
        "RENAME_SHEET":     "Rename a sheet.              Params: old_name, new_name",
        "COPY_SHEET":       "Copy sheet (same/other WB).  Params: sheet_name [, new_name] [, target_wb]",
        "MOVE_SHEET":       "Move sheet position.         Params: sheet_name, position (1-based)",
        "HIDE_SHEET":       "Hide a sheet.                Params: sheet_name",
        "UNHIDE_SHEET":     "Unhide a sheet.              Params: sheet_name",
        "PROTECT_SHEET":    "Protect a sheet.             Params: [password]",
        "UNPROTECT_SHEET":  "Unprotect a sheet.           Params: [password]",
        "LIST_SHEETS":      "Print all sheet names.",
        # ── Cell read/write ────────────────────────────────────────────
        "READ_CELL":        "Read a cell.                 Params: row, col [, variable_name]",
        "WRITE_CELL":       "Write to a cell.             Params: row, col, value",
        "CLEAR_CELL":       "Clear cell content.          Params: row, col | range_address",
        "CLEAR_RANGE":      "Clear a range.               Params: range_address [, contents|formats|all]",
        "READ_RANGE":       "Read a range.                Params: start_row, start_col, end_row, end_col [, variable]",
        "WRITE_ROW":        "Write a row.                 Params: row, col1_val, col2_val, ...",
        "WRITE_COLUMN":     "Write a column.              Params: col, row1_val, row2_val, ...",
        "SELECT_RANGE":     "Select a cell range.         Params: range_address (e.g. A1:D10)",
        "ADD_FORMULA":      "Add a formula.               Params: row, col, formula",
        "COPY_RANGE":       "Copy range to clipboard.     Params: range_address",
        "PASTE_RANGE":      "Paste clipboard at cell.     Params: row, col [, paste_type: values|formats|all]",
        "FILL_DOWN":        "Fill formula/value down.     Params: range_address",
        "FILL_RIGHT":       "Fill formula/value right.    Params: range_address",
        "FILL_SERIES":      "Auto-fill series.            Params: source_range, dest_range",
        # ── Row/column operations ──────────────────────────────────────
        "INSERT_ROW":       "Insert row(s).               Params: row_number [, count]",
        "DELETE_ROW":       "Delete row(s).               Params: row_number [, count]",
        "INSERT_COLUMN":    "Insert column(s).            Params: col_number [, count]",
        "DELETE_COLUMN":    "Delete column(s).            Params: col_number [, count]",
        "HIDE_ROW":         "Hide row(s).                 Params: row_number [, count]",
        "UNHIDE_ROW":       "Unhide row(s).               Params: row_number [, count]",
        "HIDE_COLUMN":      "Hide column(s).              Params: col_number [, count]",
        "UNHIDE_COLUMN":    "Unhide column(s).            Params: col_number [, count]",
        "SET_ROW_HEIGHT":   "Set row height.              Params: row_number, height",
        "SET_COLUMN_WIDTH": "Set column width.            Params: col_number, width",
        "AUTO_SIZE":        "Auto-size all columns.",
        # ── Formatting / styling ───────────────────────────────────────
        "STYLE_CELL":       "Style a cell.                Params: row, col [, bold] [, bg_color] [, font_color]",
        "SET_FONT":         "Set font properties.         Params: range, font_name [, size] [, bold] [, italic] [, underline] [, color]",
        "SET_NUMBER_FORMAT": "Set number format.          Params: range, format_code (e.g. #,##0.00, 0%, mm/dd/yyyy)",
        "SET_ALIGNMENT":    "Set text alignment.          Params: range, horizontal, vertical [, wrap_text]",
        "SET_BORDER":       "Set cell border.             Params: range, border_style [, color] [, edges: all|outline|top|bottom|left|right]",
        "MERGE_CELLS":      "Merge cells.                 Params: range_address",
        "UNMERGE_CELLS":    "Unmerge cells.               Params: range_address",
        "CONDITIONAL_FORMAT": "Add conditional format.    Params: range, rule_type, value [, format_json]",
        # ── Data operations ────────────────────────────────────────────
        "AUTOFILTER":       "Toggle AutoFilter.           Params: range_address | off",
        "APPLY_FILTER":     "Filter column by value.      Params: col_number, criteria [, operator]",
        "CLEAR_FILTER":     "Clear all filters.",
        "SORT_RANGE":       "Sort a range.                Params: range_address, sort_col [, ascending]",
        "REMOVE_DUPLICATES": "Remove duplicate rows.      Params: range_address [, col_numbers]",
        "DATA_VALIDATION":  "Add data validation.         Params: range, type, formula1 [, formula2] [, allow_blank]",
        "FIND_REPLACE":     "Find and replace.            Params: file_path, find, replace [, output]",
        "FREEZE_PANES":     "Freeze/unfreeze panes.       Params: row, col | off",
        "SET_ZOOM":         "Set zoom level.              Params: percent (10-400)",
        # ── Named ranges / comments / hyperlinks ───────────────────────
        "NAMED_RANGE":      "Create/modify named range.   Params: name, range_address [, scope: sheet|workbook]",
        "DELETE_NAMED_RANGE": "Delete a named range.      Params: name",
        "ADD_COMMENT":      "Add cell comment/note.       Params: row, col, comment_text",
        "DELETE_COMMENT":   "Delete cell comment.         Params: row, col",
        "ADD_HYPERLINK":    "Add hyperlink to cell.       Params: row, col, url [, display_text]",
        # ── Charts / images ────────────────────────────────────────────
        "ADD_CHART":        "Insert a chart.              Params: data_range, chart_type [, title] [, position]",
        "ADD_IMAGE":        "Insert image into sheet.     Params: image_path, cell_address [, width] [, height]",
        # ── Print / page setup ─────────────────────────────────────────
        "SET_PRINT_AREA":   "Set print area.              Params: range_address",
        "SET_PAGE_SETUP":   "Configure page setup.        Params: orientation [, paper_size] [, fit_pages_wide] [, fit_pages_tall]",
        "PRINT_PREVIEW":    "Show print preview.          (COM only)",
        # ── Workbook protection ────────────────────────────────────────
        "PROTECT_WORKBOOK": "Protect workbook structure.  Params: [password]",
        "UNPROTECT_WORKBOOK": "Unprotect workbook.        Params: [password]",
        # ── Bulk / conversion ──────────────────────────────────────────
        "MERGE_FILES":      "Merge files.                 Params: file1, file2, ..., output_path",
        "SPLIT_FILE":       "Split by column.             Params: file_path, column_name, output_dir",
        "TO_CSV":           "Convert to CSV.              Params: file_path [, csv_path]",
        "GENERATE_REPORT":  "Generate a report.           Params: source_file, output_file [, title]",
        # ── VBA macros ─────────────────────────────────────────────────
        "RUN_MACRO":        "Run a VBA macro.             Params: macro_name [, arg1, arg2, ...]",
        # ── Popup / dialog — button / field / selection ────────────────
        "POPUP_CLICK":      "Click a button in popup.     Params: button_text [, title_pattern]",
        "POPUP_DOUBLE_CLICK": "Double-click control.      Params: control_name [, title_pattern]",
        "POPUP_RIGHT_CLICK": "Right-click on control.     Params: control_name [, title_pattern]",
        "POPUP_FILL":       "Fill a field in popup.       Params: field_label, value [, title_pattern]",
        "POPUP_SELECT":     "Select dropdown value.       Params: combo_label, item [, title_pattern]",
        "POPUP_CHECK":      "Check a checkbox.            Params: checkbox_label [, title_pattern]",
        "POPUP_UNCHECK":    "Uncheck a checkbox.          Params: checkbox_label [, title_pattern]",
        "POPUP_RADIO_SELECT": "Select a radio button.     Params: radio_label [, title_pattern]",
        "POPUP_LIST_SELECT":  "Select ListBox item.       Params: list_label, item_text [, title_pattern]",
        "POPUP_TAB_SELECT":   "Switch tab in tab control. Params: tab_name [, tab_index]",
        "POPUP_TREE_SELECT":  "Select TreeView node.      Params: node_path (e.g. Root|Child|Leaf) [, title_pattern]",
        "POPUP_SLIDER":     "Set slider/trackbar value.   Params: slider_name, value [, title_pattern]",
        "POPUP_DATE_PICK":  "Pick date from date picker.  Params: picker_name, date_value [, title_pattern]",
        "POPUP_SCROLL":     "Scroll in a scrollable area. Params: direction (up|down|left|right), amount [, title_pattern]",
        "POPUP_SEND_KEYS":  "Send keystrokes to popup.    Params: keys [, title_pattern]",
        "POPUP_CLOSE":      "Close a popup window.        Params: [title_pattern] [, method: close|escape|alt_f4]",
        "POPUP_MENU_SELECT": "Select from context menu.   Params: menu_item_text [, submenu_text]",
        "POPUP_GET_TEXT":   "Read text from control.      Params: control_name, variable_name [, title_pattern]",
        "POPUP_WAIT_CLOSE": "Wait for popup to close.     Params: title_pattern [, timeout_secs]",
        "POPUP_DRAG":       "Drag control within dialog.  Params: from_x, from_y, to_x, to_y [, title_pattern]",
        # ── Popup / dialog — fallback & debug ──────────────────────────
        "CLICK_AT":         "Coordinate click on dialog.  Params: x_offset, y_offset [, title_pattern]",
        "IMAGE_CLICK":      "Click control by image match. Params: image_path [, title_pattern]",
        "WAIT_POPUP":       "Wait for a popup to appear.  Params: title_pattern [, timeout_secs]",
        "FILE_DIALOG_SELECT": "Handle Open/SaveAs dialog. Params: file_path [, title_pattern]",
        "SCREENSHOT":       "Screenshot all dialogs.      Params: [output_dir]",
        "INSPECT_POPUP":    "Print all dialog controls.   (debug helper)",
        # ── Flow control / variables ───────────────────────────────────
        "SET_VARIABLE":     "Store a value.               Params: name, value",
        "LOG":              "Print a message.             Params: message",
        "WAIT":             "Pause execution.             Params: seconds",
        "ASSERT":           "Assert a variable value.     Params: variable_name, assertion_expr",
        "TAKE_SCREENSHOT":  "Capture screen evidence.     Params: [tag]",
        "IF_CELL_EQUALS":   "Conditional branch.          Params: row, col, expected, goto_step",
        "LOOP_RANGE":       "Loop over a range of rows.   Params: start_row, end_row, step_label",
        "END_LOOP":         "End of loop block.",
    }

    def __init__(self, config: dict, log_file: Optional[str] = None):
        self.config = config
        self.settings = config.get("settings", {})
        self.steps: List[dict] = config.get("steps", [])

        self.logger = _setup_logger(
            log_file=log_file or self.settings.get("log_file"),
            level=logging.DEBUG if self.settings.get("debug", "").lower() == "true" else logging.INFO,
        )

        self._excel: Optional[ExcelAutomation] = None
        self._com: Optional[ExcelCOMAutomation] = None
        self._variables: Dict[str, Any] = {}
        self._results: List[dict] = []
        self._popup_rules = _build_popup_rules(config.get("popup_rules", []))

        # Evidence settings
        self._screenshot_on_failure = self.settings.get("screenshot_on_failure", "true").lower() == "true"
        self._screenshot_on_pass = self.settings.get("screenshot_on_pass", "false").lower() == "true"
        self._screenshot_dir = self.settings.get("screenshot_dir", "reports/screenshots")
        self._retry_count = int(self.settings.get("retry_count", "0") or 0)
        self._retry_delay = float(self.settings.get("retry_delay", "3") or 3)
        self._video_mode = self.settings.get("video", "disabled").lower()
        self._video_dir = self.settings.get("video_dir", "reports/videos")
        self._video_fps = int(self.settings.get("video_fps", "5") or 5)
        self._video_buffer = int(self.settings.get("video_buffer_secs", "30") or 30)
        self._report_format = self.settings.get("report_format", "html").lower()
        self._video_recorder = None

    def run(self) -> List[dict]:
        from .evidence import (
            VideoRecorder, screenshot_for_step,
            evaluate_assertion, generate_html_report,
        )

        total = len(self.steps)
        self.logger.info("=" * 60)
        self.logger.info("Keyword Engine — starting %d steps", total)
        self.logger.info("  Screenshots on failure: %s", self._screenshot_on_failure)
        self.logger.info("  Global retry count: %d", self._retry_count)
        self.logger.info("  Video mode: %s", self._video_mode)
        self.logger.info("=" * 60)
        run_start = time.time()

        self._video_recorder = VideoRecorder(
            mode=self._video_mode,
            output_dir=self._video_dir,
            fps=self._video_fps,
            buffer_secs=self._video_buffer,
        )
        self._video_recorder.start()

        for idx, step in enumerate(self.steps, 1):
            keyword = step["keyword"]
            params = [self._resolve(p) for p in step.get("params", [])]
            desc = step.get("description", "")
            assertion_expr = self._resolve(step.get("assert", ""))
            step_retry = int(step.get("retry", self._retry_count) or 0)

            self.logger.info("STEP %d/%d  %-18s  %s", idx, total, keyword,
                             desc or " | ".join(params))

            result = {
                "step": idx,
                "keyword": keyword,
                "params": params,
                "description": desc,
                "status": "PASS",
                "detail": "",
                "assertion": assertion_expr,
                "assertion_result": "",
                "screenshot": None,
                "video_clip": None,
                "retry_count": 0,
                "duration": 0.0,
            }

            last_error = None
            max_attempts = 1 + step_retry
            for attempt in range(1, max_attempts + 1):
                step_start = time.time()
                try:
                    detail = self._dispatch(keyword, params)
                    result["detail"] = str(detail) if detail is not None else ""
                    result["status"] = "PASS"
                    last_error = None

                    # --- Assertion check ---
                    if assertion_expr:
                        ar = evaluate_assertion(assertion_expr, detail)
                        result["assertion_result"] = str(ar)
                        if not ar.passed:
                            result["status"] = "FAIL"
                            result["detail"] = f"Assertion failed: {ar.message}"
                            last_error = AssertionError(result["detail"])
                            self.logger.error("  → ASSERT FAIL  %s", ar.message)
                        else:
                            self.logger.info("  → ASSERT PASS  %s", ar.message)

                    if result["status"] == "PASS":
                        result["duration"] = time.time() - step_start
                        self.logger.info("  → PASS  %s  (%.2fs)", result["detail"][:100], result["duration"])
                        if self._screenshot_on_pass:
                            result["screenshot"] = screenshot_for_step(
                                self._screenshot_dir, idx, "pass")
                        break

                except Exception as e:
                    last_error = e
                    result["status"] = "FAIL"
                    result["detail"] = str(e)

                result["duration"] = time.time() - step_start

                if attempt < max_attempts:
                    result["retry_count"] = attempt
                    self.logger.warning("  → FAIL (attempt %d/%d)  %s  — retrying in %.1fs",
                                        attempt, max_attempts, last_error, self._retry_delay)
                    time.sleep(self._retry_delay)
                else:
                    result["retry_count"] = max(0, attempt - 1)

            if result["status"] == "FAIL":
                self.logger.error("  → FAIL  %s  (after %d attempt(s), %.2fs)",
                                  result["detail"][:120], max_attempts, result["duration"])

                if self._screenshot_on_failure:
                    result["screenshot"] = screenshot_for_step(
                        self._screenshot_dir, idx, "fail")
                    if result["screenshot"]:
                        self.logger.info("  Screenshot: %s", result["screenshot"])

                if self._video_recorder and self._video_recorder.mode == "on_failure":
                    result["video_clip"] = self._video_recorder.save_failure_clip(idx)

                if self.settings.get("stop_on_failure", "true").lower() == "true":
                    self.logger.error("Stopping — stop_on_failure is true")
                    self._results.append(result)
                    break

            self._results.append(result)

        elapsed = time.time() - run_start
        passed = sum(1 for r in self._results if r["status"] == "PASS")
        failed = sum(1 for r in self._results if r["status"] == "FAIL")
        self.logger.info("=" * 60)
        self.logger.info("DONE  %d passed, %d failed, %.1fs elapsed", passed, failed, elapsed)
        self.logger.info("=" * 60)

        video_path = self._video_recorder.stop() if self._video_recorder else None

        self._write_report(elapsed=elapsed, video_path=video_path)
        return self._results

    def cleanup(self):
        if self._excel:
            try:
                self._excel.close()
            except Exception:
                pass
            self._excel = None

    def _resolve(self, value: str) -> str:
        if not isinstance(value, str):
            return value
        for k, v in self._variables.items():
            value = value.replace(f"${{{k}}}", str(v))
        return value

    def _write_report(self, elapsed: float = 0.0, video_path: Optional[str] = None):
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        report_path = self.settings.get("report_file", "")

        # --- HTML report (default) ---
        if self._report_format in ("html", "both") or not report_path:
            html_path = report_path if report_path.endswith(".html") else ""
            if not html_path:
                html_path = os.path.join("reports", f"run_report_{ts}.html")
            try:
                from .evidence import generate_html_report
                generate_html_report(
                    self._results, html_path,
                    title="XL Automation — Execution Report",
                    execution_time=elapsed,
                    video_path=video_path,
                )
                self.logger.info("HTML execution report: %s", html_path)
            except Exception as e:
                self.logger.warning("Could not save HTML report: %s", e)

        # --- Excel report (legacy or explicit) ---
        if self._report_format in ("xlsx", "both") or report_path.endswith(".xlsx"):
            xlsx_path = report_path if report_path.endswith(".xlsx") else ""
            if not xlsx_path:
                xlsx_path = os.path.join("reports", f"run_report_{ts}.xlsx")
            os.makedirs(os.path.dirname(xlsx_path) or ".", exist_ok=True)
            try:
                export_rows = []
                for r in self._results:
                    export_rows.append({
                        "Step": r.get("step"),
                        "Keyword": r.get("keyword"),
                        "Description": r.get("description", ""),
                        "Status": r.get("status"),
                        "Detail": r.get("detail", ""),
                        "Assertion": r.get("assertion", ""),
                        "Assertion Result": r.get("assertion_result", ""),
                        "Retries": r.get("retry_count", 0),
                        "Duration (s)": round(r.get("duration", 0), 2),
                        "Screenshot": r.get("screenshot", ""),
                        "Video Clip": r.get("video_clip", ""),
                    })
                df = pd.DataFrame(export_rows)
                df.to_excel(xlsx_path, index=False, sheet_name="Results")
                self.logger.info("Excel execution report: %s", xlsx_path)
            except Exception as e:
                self.logger.warning("Could not save Excel report: %s", e)

    def _dispatch(self, keyword: str, params: List[str]) -> Any:
        fn_name = f"_kw_{keyword.lower()}"
        fn = getattr(self, fn_name, None)
        if fn is None:
            raise ValueError(f"Unknown keyword: {keyword}. "
                             f"Available: {', '.join(sorted(self.KEYWORD_HELP.keys()))}")
        return fn(params)

    # ═══════════════════════════════════════════════════════════════════════
    # Keyword implementations
    # ═══════════════════════════════════════════════════════════════════════

    def _kw_open_file(self, p):
        path = p[0]
        visible = p[1].lower() == "true" if len(p) > 1 else False
        use_com = None
        if len(p) > 2:
            use_com = p[2].lower() == "true"
        self._excel = ExcelAutomation(
            path, visible=visible, use_com=use_com,
            popup_rules=self._popup_rules or None,
        )
        self._excel.load_workbook()
        if self._excel._com:
            self._com = self._excel._com
        return f"Opened {path}"

    def _kw_save_file(self, p):
        out = p[0] if p else None
        self._excel.save_workbook(out)
        return f"Saved {out or self._excel.file_path}"

    def _kw_close_file(self, p):
        if self._excel:
            self._excel.close()
            self._excel = None
            self._com = None
        return "Closed"

    def _kw_convert_file(self, p):
        src, dst = p[0], p[1]
        src_ext = os.path.splitext(src)[1].lower()
        dst_ext = os.path.splitext(dst)[1].lower()
        if src_ext == ".xlsb" and dst_ext == ".xlsx":
            ExcelBulkOperations.convert_xlsb_to_xlsx(src, dst)
        elif src_ext == ".xls" and dst_ext == ".xlsx":
            ExcelBulkOperations.convert_xls_to_xlsx(src, dst)
        elif dst_ext == ".csv":
            ExcelBulkOperations.excel_to_csv(src, dst)
        else:
            raise ValueError(f"Unsupported conversion: {src_ext} → {dst_ext}")
        return f"Converted {src} → {dst}"

    def _kw_select_sheet(self, p):
        val = p[0]
        try:
            idx = int(val)
            self._excel.select_sheet(sheet_index=idx)
        except ValueError:
            self._excel.select_sheet(sheet_name=val)
        return f"Selected sheet: {val}"

    def _kw_create_sheet(self, p):
        self._excel.create_sheet(p[0])
        return f"Created sheet: {p[0]}"

    def _kw_delete_sheet(self, p):
        self._excel.delete_sheet(p[0])
        return f"Deleted sheet: {p[0]}"

    def _kw_list_sheets(self, p):
        names = self._excel.get_sheet_names()
        self.logger.info("  Sheets: %s", ", ".join(names))
        return names

    def _kw_read_cell(self, p):
        row, col = int(p[0]), int(p[1])
        value = self._excel.read_data(row, col)
        if len(p) > 2:
            self._variables[p[2]] = value
        return value

    def _kw_write_cell(self, p):
        row, col = int(p[0]), int(p[1])
        value = self._auto_type(p[2])
        self._excel.write_data(row, col, value)
        return f"({row},{col}) = {value}"

    def _kw_read_range(self, p):
        sr, sc, er, ec = int(p[0]), int(p[1]), int(p[2]), int(p[3])
        data = self._excel.read_range(sr, sc, er, ec)
        if len(p) > 4:
            self._variables[p[4]] = data
        return f"{len(data)} rows read"

    def _kw_write_row(self, p):
        row = int(p[0])
        values = [self._auto_type(v) for v in p[1:]]
        self._excel.write_row(row, values)
        return f"Row {row}: {len(values)} cells"

    def _kw_write_column(self, p):
        col = int(p[0])
        values = [self._auto_type(v) for v in p[1:]]
        self._excel.write_column(col, values)
        return f"Col {col}: {len(values)} cells"

    def _kw_add_formula(self, p):
        row, col = int(p[0]), int(p[1])
        self._excel.add_formula(row, col, p[2])
        return f"({row},{col}) = {p[2]}"

    def _kw_style_cell(self, p):
        row, col = int(p[0]), int(p[1])
        bold = len(p) > 2 and p[2].lower() == "true"
        bg = p[3] if len(p) > 3 else None
        fc = p[4] if len(p) > 4 else "000000"
        self._excel.apply_style_xlsx(row, col, bold=bold, bg_color=bg, font_color=fc)
        return f"Styled ({row},{col})"

    def _kw_auto_size(self, p):
        self._excel.auto_size_columns()
        return "Columns auto-sized"

    def _kw_merge_files(self, p):
        *files, output = p
        ExcelBulkOperations.merge_excel_files(files, output)
        return f"Merged {len(files)} files → {output}"

    def _kw_split_file(self, p):
        ExcelBulkOperations.split_excel_by_column(p[0], p[1], p[2])
        return f"Split {p[0]} by '{p[1]}'"

    def _kw_find_replace(self, p):
        out = p[3] if len(p) > 3 else None
        ExcelBulkOperations.find_and_replace(p[0], p[1], p[2], out)
        return f"Replaced '{p[1]}' → '{p[2]}'"

    def _kw_to_csv(self, p):
        csv_path = p[1] if len(p) > 1 else None
        ExcelBulkOperations.excel_to_csv(p[0], csv_path)
        return "→ CSV"

    def _kw_generate_report(self, p):
        src, out = p[0], p[1]
        title = p[2] if len(p) > 2 else "Report"
        df = ExcelBulkOperations._read_any_excel(src)
        reporter = ExcelReporter(out)
        reporter.create_report(df, title=title, include_summary=True)
        reporter.save_report()
        return f"Report saved: {out}"

    def _kw_popup_click(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import generic_click_rule
            self._com.add_popup_rule(generic_click_rule(".*", p[0], name=f"kw_click_{p[0]}"))
        return f"Popup rule added: click '{p[0]}'"

    def _kw_popup_fill(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import form_fill_rule
            self._com.add_popup_rule(form_fill_rule(".*", {p[0]: p[1]}, submit_button="OK",
                                                     name=f"kw_fill_{p[0]}"))
        return f"Popup rule added: fill '{p[0]}'"

    def _kw_popup_select(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import PopupRule, select_combo, click_button
            self._com.add_popup_rule(PopupRule(
                match_title=".*",
                actions=[select_combo(p[0], p[1]), click_button("OK")],
                name=f"kw_select_{p[0]}",
            ))
        return f"Popup rule added: select '{p[1]}' from '{p[0]}'"

    def _kw_popup_check(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import PopupRule, check_box, click_button
            self._com.add_popup_rule(PopupRule(
                match_title=".*",
                actions=[check_box(p[0]), click_button("OK")],
                name=f"kw_check_{p[0]}",
            ))
        return f"Popup rule added: check '{p[0]}'"

    def _kw_popup_uncheck(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import PopupRule, uncheck_box, click_button
            self._com.add_popup_rule(PopupRule(
                match_title=".*",
                actions=[uncheck_box(p[0]), click_button("OK")],
                name=f"kw_uncheck_{p[0]}",
            ))
        return f"Popup rule added: uncheck '{p[0]}'"

    def _kw_popup_send_keys(self, p):
        if self._com and self._com.popup_handler:
            from xl_automation.popup_handler import PopupRule, send_keys
            self._com.add_popup_rule(PopupRule(
                match_title=".*",
                actions=[send_keys(p[0])],
                name="kw_send_keys",
            ))
        return f"Popup rule added: send keys '{p[0]}'"

    # -- Fallback actions for unidentifiable controls -------------------------

    def _kw_click_at(self, p):
        x_off, y_off = int(p[0]), int(p[1])
        title_pat = p[2] if len(p) > 2 else ".*"
        hwnd = self._find_popup_hwnd(title_pat)
        if not hwnd:
            raise RuntimeError(f"No popup matching '{title_pat}' found for CLICK_AT")
        from xl_automation.popup_handler import PopupHandler
        handler = PopupHandler.__new__(PopupHandler)
        handler._act_click_at = PopupHandler._act_click_at.__get__(handler)
        ok = handler._act_click_at(hwnd, x_off, y_off)
        if not ok:
            raise RuntimeError(f"CLICK_AT ({x_off},{y_off}) failed on hwnd {hwnd}")
        return f"Clicked at ({x_off},{y_off}) on hwnd {hwnd}"

    def _kw_image_click(self, p):
        image_path = p[0]
        title_pat = p[1] if len(p) > 1 else ".*"
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Reference image not found: {image_path}")
        hwnd = self._find_popup_hwnd(title_pat)
        if not hwnd:
            raise RuntimeError(f"No popup matching '{title_pat}' found for IMAGE_CLICK")
        from xl_automation.popup_handler import PopupHandler
        handler = PopupHandler.__new__(PopupHandler)
        handler._act_image_click = PopupHandler._act_image_click.__get__(handler)
        handler._find_subimage = PopupHandler._find_subimage
        ok = handler._act_image_click(hwnd, image_path)
        if not ok:
            raise RuntimeError(f"IMAGE_CLICK: no match for '{image_path}'")
        return f"Clicked image match at '{image_path}'"

    def _kw_wait_popup(self, p):
        import re
        title_pat = p[0]
        timeout = float(p[1]) if len(p) > 1 else 30.0
        deadline = time.time() + timeout
        while time.time() < deadline:
            hwnd = self._find_popup_hwnd(title_pat)
            if hwnd:
                return f"Popup '{title_pat}' appeared (hwnd={hwnd})"
            time.sleep(0.5)
        raise TimeoutError(f"WAIT_POPUP: '{title_pat}' did not appear within {timeout}s")

    def _kw_screenshot(self, p):
        output_dir = p[0] if p else "debug_screenshots"
        pid = None
        if self._com:
            try:
                pid = self._com.popup_handler.excel_pid if self._com.popup_handler else None
            except Exception:
                pass
        from xl_automation.popup_handler import screenshot_all_dialogs
        saved = screenshot_all_dialogs(pid, output_dir)
        return f"Saved {len(saved)} screenshots to {output_dir}/"

    def _kw_inspect_popup(self, p):
        pid = None
        if self._com:
            try:
                pid = self._com.popup_handler.excel_pid if self._com.popup_handler else None
            except Exception:
                pass
        from xl_automation.popup_handler import snapshot_dialogs, generate_popup_rule_snippet
        snaps = snapshot_dialogs(pid)
        if not snaps:
            return "No visible dialogs found"
        for s in snaps:
            self.logger.info("Dialog: hwnd=%s title=%r class=%s controls=%d",
                             s["hwnd"], s["title"], s["class_name"], len(s["controls"]))
            for c in s["controls"]:
                self.logger.info("  [%s] text=%r auto_id=%r", c["type"], c["text"], c["auto_id"])
            snippet = generate_popup_rule_snippet(s["hwnd"])
            self.logger.info("\n%s\n", snippet)
        return f"Inspected {len(snaps)} dialogs"

    def _kw_assert(self, p):
        """Explicit assertion keyword: ASSERT variable_name assertion_expr"""
        var_name = p[0]
        expr = p[1] if len(p) > 1 else "not_empty"
        actual = self._variables.get(var_name)
        from .evidence import evaluate_assertion
        ar = evaluate_assertion(expr, actual)
        if not ar.passed:
            raise AssertionError(f"ASSERT ${{{var_name}}}: {ar.message}")
        return f"ASSERT ${{{var_name}}}: {ar.message}"

    def _kw_take_screenshot(self, p):
        """Capture an on-demand screenshot as evidence."""
        from .evidence import screenshot_for_step
        tag = p[0] if p else "manual"
        step_num = len(self._results) + 1
        path = screenshot_for_step(self._screenshot_dir, step_num, tag)
        return f"Screenshot saved: {path}" if path else "Screenshot capture failed"

    def _find_popup_hwnd(self, title_pattern: str = ".*") -> Optional[int]:
        import re
        try:
            import win32gui

            results = []

            def _enum(hwnd, _):
                if not win32gui.IsWindowVisible(hwnd):
                    return
                title = win32gui.GetWindowText(hwnd)
                if title and re.search(title_pattern, title, re.IGNORECASE):
                    results.append(hwnd)

            win32gui.EnumWindows(_enum, None)
            return results[0] if results else None
        except ImportError:
            return None

    # -- Extended real-world keywords ----------------------------------------

    def _kw_select_range(self, p):
        """Select a cell range via COM."""
        addr = p[0]  # e.g. "$A$1:$D$10"
        if self._com:
            ws = self._com.app.ActiveSheet
            ws.Range(addr.replace("$", "")).Select()
            return f"Selected range {addr}"
        raise RuntimeError("SELECT_RANGE requires COM mode")

    def _kw_switch_workbook(self, p):
        """Activate a different open workbook."""
        wb_name = p[0]
        if self._com:
            self._com.app.Workbooks(wb_name).Activate()
            return f"Switched to workbook '{wb_name}'"
        raise RuntimeError("SWITCH_WORKBOOK requires COM mode")

    def _kw_rename_sheet(self, p):
        """Rename a worksheet."""
        old_name, new_name = p[0], p[1]
        if self._com:
            self._com.app.ActiveWorkbook.Sheets(old_name).Name = new_name
            return f"Renamed '{old_name}' → '{new_name}'"
        if self._wb:
            self._wb[old_name].title = new_name
            return f"Renamed '{old_name}' → '{new_name}'"
        raise RuntimeError("No workbook open")

    def _kw_autofilter(self, p):
        """Toggle AutoFilter on/off."""
        if not self._com:
            raise RuntimeError("AUTOFILTER requires COM mode")
        ws = self._com.app.ActiveSheet
        if p[0].lower() == "off":
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            return "AutoFilter removed"
        ws.Range(p[0].replace("$", "")).AutoFilter()
        return f"AutoFilter applied on {p[0]}"

    def _kw_freeze_panes(self, p):
        """Freeze or unfreeze panes."""
        if not self._com:
            raise RuntimeError("FREEZE_PANES requires COM mode")
        win = self._com.app.ActiveWindow
        if p[0].lower() == "off":
            win.FreezePanes = False
            return "Panes unfrozen"
        row, col = int(p[0]), int(p[1])
        win.FreezePanes = False
        self._com.app.ActiveSheet.Cells(row + 1, col + 1).Select()
        win.FreezePanes = True
        return f"Frozen at row {row}, col {col}"

    def _kw_popup_radio_select(self, p):
        """Select a radio button in a popup dialog."""
        radio_label = p[0]
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    for child in win.descendants():
                        if (child.element_info.control_type == "RadioButton" and
                                child.element_info.name and
                                radio_label.lower() in child.element_info.name.lower()):
                            child.select()
                            return f"Selected radio '{radio_label}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"Radio button '{radio_label}' not found")

    def _kw_popup_list_select(self, p):
        """Select an item in a ListBox control."""
        list_label = p[0]
        item_text = p[1] if len(p) > 1 else ""
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    for child in win.descendants():
                        if (child.element_info.control_type == "List" and
                                child.element_info.name and
                                list_label.lower() in child.element_info.name.lower()):
                            item = child.get_item(item_text)
                            item.select()
                            return f"Selected '{item_text}' in list '{list_label}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"ListBox '{list_label}' or item '{item_text}' not found")

    def _kw_popup_tab_select(self, p):
        """Switch to a tab in a tab control."""
        tab_name = p[0]
        tab_index = int(p[1]) if len(p) > 1 else 0
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    for child in win.descendants():
                        if child.element_info.control_type == "Tab":
                            child.select(tab_index)
                            return f"Selected tab {tab_index} in '{tab_name}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"Tab control '{tab_name}' not found")

    # -- Variables / Control ------------------------------------------------

    def _kw_set_variable(self, p):
        self._variables[p[0]] = self._auto_type(p[1]) if len(p) > 1 else ""
        return f"${{{p[0]}}} = {self._variables[p[0]]}"

    def _kw_log(self, p):
        msg = " ".join(p)
        self.logger.info("  LOG: %s", msg)
        return msg

    def _kw_wait(self, p):
        secs = float(p[0])
        time.sleep(secs)
        return f"Waited {secs}s"

    def _kw_run_macro(self, p):
        if self._com:
            result = self._com.run_macro(p[0], *p[1:])
            return f"Macro '{p[0]}' returned: {result}"
        raise RuntimeError("RUN_MACRO requires COM mode (open a .xlsb/.xlsm or use_com=true)")

    # ═══════════════════════════════════════════════════════════════════════
    # New Excel operations (COM-backed)
    # ═══════════════════════════════════════════════════════════════════════

    def _kw_new_workbook(self, p):
        visible = p[0].lower() == "true" if p else True
        self._com = ExcelCOMAutomation("", visible=visible)
        self._com.app.Workbooks.Add()
        return "Created new workbook"

    def _kw_save_as(self, p):
        out_path = os.path.abspath(p[0])
        fmt_map = {
            "xlsx": 51, "xlsm": 52, "xlsb": 50, "xls": 56,
            "csv": 6, "txt": -4158, "pdf": 57, "html": 44,
        }
        fmt = None
        if len(p) > 1:
            fmt = fmt_map.get(p[1].lower().strip("."), int(p[1]))
        if self._com:
            if fmt:
                self._com.app.ActiveWorkbook.SaveAs(out_path, FileFormat=fmt)
            else:
                self._com.app.ActiveWorkbook.SaveAs(out_path)
            return f"Saved as {out_path}"
        raise RuntimeError("SAVE_AS requires COM mode")

    def _kw_copy_sheet(self, p):
        sheet_name = p[0]
        new_name = p[1] if len(p) > 1 else f"{sheet_name}_Copy"
        if self._com:
            ws = self._com.app.ActiveWorkbook.Sheets(sheet_name)
            ws.Copy(After=self._com.app.ActiveWorkbook.Sheets(
                self._com.app.ActiveWorkbook.Sheets.Count))
            self._com.app.ActiveSheet.Name = new_name
            return f"Copied '{sheet_name}' → '{new_name}'"
        raise RuntimeError("COPY_SHEET requires COM mode")

    def _kw_move_sheet(self, p):
        sheet_name = p[0]
        position = int(p[1])
        if self._com:
            ws = self._com.app.ActiveWorkbook.Sheets(sheet_name)
            target = self._com.app.ActiveWorkbook.Sheets(position)
            ws.Move(Before=target)
            return f"Moved '{sheet_name}' to position {position}"
        raise RuntimeError("MOVE_SHEET requires COM mode")

    def _kw_hide_sheet(self, p):
        if self._com:
            self._com.app.ActiveWorkbook.Sheets(p[0]).Visible = False
            return f"Hidden sheet '{p[0]}'"
        raise RuntimeError("HIDE_SHEET requires COM mode")

    def _kw_unhide_sheet(self, p):
        if self._com:
            self._com.app.ActiveWorkbook.Sheets(p[0]).Visible = True
            return f"Unhidden sheet '{p[0]}'"
        raise RuntimeError("UNHIDE_SHEET requires COM mode")

    def _kw_protect_sheet(self, p):
        pwd = p[0] if p else ""
        if self._com:
            self._com.app.ActiveSheet.Protect(Password=pwd)
            return "Sheet protected"
        raise RuntimeError("PROTECT_SHEET requires COM mode")

    def _kw_unprotect_sheet(self, p):
        pwd = p[0] if p else ""
        if self._com:
            self._com.app.ActiveSheet.Unprotect(Password=pwd)
            return "Sheet unprotected"
        raise RuntimeError("UNPROTECT_SHEET requires COM mode")

    def _kw_protect_workbook(self, p):
        pwd = p[0] if p else ""
        if self._com:
            self._com.app.ActiveWorkbook.Protect(Password=pwd)
            return "Workbook protected"
        raise RuntimeError("PROTECT_WORKBOOK requires COM mode")

    def _kw_unprotect_workbook(self, p):
        pwd = p[0] if p else ""
        if self._com:
            self._com.app.ActiveWorkbook.Unprotect(Password=pwd)
            return "Workbook unprotected"
        raise RuntimeError("UNPROTECT_WORKBOOK requires COM mode")

    def _kw_clear_cell(self, p):
        if self._com:
            try:
                row, col = int(p[0]), int(p[1])
                self._com.app.ActiveSheet.Cells(row, col).ClearContents()
            except ValueError:
                self._com.app.ActiveSheet.Range(p[0]).ClearContents()
            return f"Cleared {p[0]}"
        raise RuntimeError("CLEAR_CELL requires COM mode")

    def _kw_clear_range(self, p):
        addr = p[0]
        mode = p[1].lower() if len(p) > 1 else "all"
        if self._com:
            rng = self._com.app.ActiveSheet.Range(addr)
            if mode == "contents":
                rng.ClearContents()
            elif mode == "formats":
                rng.ClearFormats()
            else:
                rng.Clear()
            return f"Cleared {addr} ({mode})"
        raise RuntimeError("CLEAR_RANGE requires COM mode")

    def _kw_copy_range(self, p):
        if self._com:
            self._com.app.ActiveSheet.Range(p[0]).Copy()
            return f"Copied {p[0]} to clipboard"
        raise RuntimeError("COPY_RANGE requires COM mode")

    def _kw_paste_range(self, p):
        row, col = int(p[0]), int(p[1])
        paste_map = {"values": -4163, "formats": -4122, "all": -4104,
                     "formulas": -4123, "comments": -4144}
        paste_type = paste_map.get((p[2].lower() if len(p) > 2 else "all"), -4104)
        if self._com:
            dest = self._com.app.ActiveSheet.Cells(row, col)
            self._com.app.ActiveSheet.Paste(Destination=dest)
            return f"Pasted at ({row},{col})"
        raise RuntimeError("PASTE_RANGE requires COM mode")

    def _kw_fill_down(self, p):
        if self._com:
            self._com.app.ActiveSheet.Range(p[0]).FillDown()
            return f"Filled down {p[0]}"
        raise RuntimeError("FILL_DOWN requires COM mode")

    def _kw_fill_right(self, p):
        if self._com:
            self._com.app.ActiveSheet.Range(p[0]).FillRight()
            return f"Filled right {p[0]}"
        raise RuntimeError("FILL_RIGHT requires COM mode")

    def _kw_fill_series(self, p):
        if self._com:
            src = self._com.app.ActiveSheet.Range(p[0])
            dst = self._com.app.ActiveSheet.Range(p[1])
            src.AutoFill(Destination=dst)
            return f"Auto-filled {p[0]} → {p[1]}"
        raise RuntimeError("FILL_SERIES requires COM mode")

    def _kw_insert_row(self, p):
        row = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            for _ in range(count):
                self._com.app.ActiveSheet.Rows(row).Insert()
            return f"Inserted {count} row(s) at {row}"
        raise RuntimeError("INSERT_ROW requires COM mode")

    def _kw_delete_row(self, p):
        row = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            for i in range(count):
                self._com.app.ActiveSheet.Rows(row).Delete()
            return f"Deleted {count} row(s) at {row}"
        raise RuntimeError("DELETE_ROW requires COM mode")

    def _kw_insert_column(self, p):
        col = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            for _ in range(count):
                self._com.app.ActiveSheet.Columns(col).Insert()
            return f"Inserted {count} column(s) at {col}"
        raise RuntimeError("INSERT_COLUMN requires COM mode")

    def _kw_delete_column(self, p):
        col = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            for i in range(count):
                self._com.app.ActiveSheet.Columns(col).Delete()
            return f"Deleted {count} column(s) at {col}"
        raise RuntimeError("DELETE_COLUMN requires COM mode")

    def _kw_hide_row(self, p):
        row = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            self._com.app.ActiveSheet.Rows(f"{row}:{row + count - 1}").Hidden = True
            return f"Hidden row(s) {row}-{row + count - 1}"
        raise RuntimeError("HIDE_ROW requires COM mode")

    def _kw_unhide_row(self, p):
        row = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            self._com.app.ActiveSheet.Rows(f"{row}:{row + count - 1}").Hidden = False
            return f"Unhidden row(s) {row}-{row + count - 1}"
        raise RuntimeError("UNHIDE_ROW requires COM mode")

    def _kw_hide_column(self, p):
        col = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            self._com.app.ActiveSheet.Columns(f"{col}:{col + count - 1}").Hidden = True
            return f"Hidden column(s) {col}-{col + count - 1}"
        raise RuntimeError("HIDE_COLUMN requires COM mode")

    def _kw_unhide_column(self, p):
        col = int(p[0])
        count = int(p[1]) if len(p) > 1 else 1
        if self._com:
            self._com.app.ActiveSheet.Columns(f"{col}:{col + count - 1}").Hidden = False
            return f"Unhidden column(s) {col}-{col + count - 1}"
        raise RuntimeError("UNHIDE_COLUMN requires COM mode")

    def _kw_set_row_height(self, p):
        row, height = int(p[0]), float(p[1])
        if self._com:
            self._com.app.ActiveSheet.Rows(row).RowHeight = height
            return f"Row {row} height = {height}"
        raise RuntimeError("SET_ROW_HEIGHT requires COM mode")

    def _kw_set_column_width(self, p):
        col, width = int(p[0]), float(p[1])
        if self._com:
            self._com.app.ActiveSheet.Columns(col).ColumnWidth = width
            return f"Column {col} width = {width}"
        raise RuntimeError("SET_COLUMN_WIDTH requires COM mode")

    def _kw_set_font(self, p):
        addr = p[0]
        if not self._com:
            raise RuntimeError("SET_FONT requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        if len(p) > 1 and p[1]:
            rng.Font.Name = p[1]
        if len(p) > 2 and p[2]:
            rng.Font.Size = float(p[2])
        if len(p) > 3 and p[3]:
            rng.Font.Bold = p[3].lower() == "true"
        if len(p) > 4 and p[4]:
            rng.Font.Italic = p[4].lower() == "true"
        if len(p) > 5 and p[5]:
            rng.Font.Underline = 2 if p[5].lower() == "true" else -4142
        if len(p) > 6 and p[6]:
            rng.Font.Color = int(p[6], 16) if len(p[6]) == 6 else int(p[6])
        return f"Font set on {addr}"

    def _kw_set_number_format(self, p):
        addr, fmt = p[0], p[1]
        if self._com:
            self._com.app.ActiveSheet.Range(addr).NumberFormat = fmt
            return f"Number format '{fmt}' on {addr}"
        raise RuntimeError("SET_NUMBER_FORMAT requires COM mode")

    def _kw_set_alignment(self, p):
        addr = p[0]
        h_map = {"left": -4131, "center": -4108, "right": -4152, "justify": -4130}
        v_map = {"top": -4160, "center": -4108, "bottom": -4107}
        if not self._com:
            raise RuntimeError("SET_ALIGNMENT requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        if len(p) > 1 and p[1]:
            rng.HorizontalAlignment = h_map.get(p[1].lower(), -4108)
        if len(p) > 2 and p[2]:
            rng.VerticalAlignment = v_map.get(p[2].lower(), -4108)
        if len(p) > 3 and p[3]:
            rng.WrapText = p[3].lower() == "true"
        return f"Alignment set on {addr}"

    def _kw_set_border(self, p):
        addr = p[0]
        style_map = {"thin": 1, "medium": -4138, "thick": 4, "double": -4119,
                     "dotted": -4118, "dashed": -4115, "none": 0}
        style = style_map.get((p[1].lower() if len(p) > 1 else "thin"), 1)
        if not self._com:
            raise RuntimeError("SET_BORDER requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        edges = (p[3].lower() if len(p) > 3 else "all")
        edge_map = {"all": range(7, 13), "outline": [7, 8, 9, 10],
                    "top": [8], "bottom": [9], "left": [7], "right": [10]}
        for edge_id in edge_map.get(edges, range(7, 13)):
            border = rng.Borders(edge_id)
            border.LineStyle = style
        return f"Border '{p[1] if len(p) > 1 else 'thin'}' on {addr}"

    def _kw_merge_cells(self, p):
        if self._com:
            self._com.app.ActiveSheet.Range(p[0]).Merge()
            return f"Merged {p[0]}"
        raise RuntimeError("MERGE_CELLS requires COM mode")

    def _kw_unmerge_cells(self, p):
        if self._com:
            self._com.app.ActiveSheet.Range(p[0]).UnMerge()
            return f"Unmerged {p[0]}"
        raise RuntimeError("UNMERGE_CELLS requires COM mode")

    def _kw_conditional_format(self, p):
        addr, rule_type = p[0], p[1].lower()
        value = p[2] if len(p) > 2 else ""
        if not self._com:
            raise RuntimeError("CONDITIONAL_FORMAT requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        if rule_type == "greaterthan":
            rng.FormatConditions.Add(Type=1, Operator=5, Formula1=str(value))
        elif rule_type == "lessthan":
            rng.FormatConditions.Add(Type=1, Operator=6, Formula1=str(value))
        elif rule_type == "equal":
            rng.FormatConditions.Add(Type=1, Operator=3, Formula1=str(value))
        elif rule_type == "between":
            v2 = p[3] if len(p) > 3 else value
            rng.FormatConditions.Add(Type=1, Operator=1, Formula1=str(value), Formula2=str(v2))
        elif rule_type == "duplicate":
            rng.FormatConditions.AddUniqueValues()
            rng.FormatConditions(rng.FormatConditions.Count).DupeUnique = 1
        elif rule_type == "colorscale":
            rng.FormatConditions.AddColorScale(ColorScaleType=3)
        elif rule_type == "databar":
            rng.FormatConditions.AddDatabar()
        elif rule_type == "iconset":
            rng.FormatConditions.AddIconSetCondition()
        else:
            rng.FormatConditions.Add(Type=2, Formula1=str(value))
        return f"Conditional format '{rule_type}' on {addr}"

    def _kw_apply_filter(self, p):
        col_num = int(p[0])
        criteria = p[1]
        if not self._com:
            raise RuntimeError("APPLY_FILTER requires COM mode")
        ws = self._com.app.ActiveSheet
        if not ws.AutoFilterMode:
            ws.UsedRange.AutoFilter()
        ws.AutoFilter.Range.AutoFilter(Field=col_num, Criteria1=criteria)
        return f"Filtered column {col_num} by '{criteria}'"

    def _kw_clear_filter(self, p):
        if self._com:
            ws = self._com.app.ActiveSheet
            if ws.AutoFilterMode:
                ws.AutoFilterMode = False
            return "Filters cleared"
        raise RuntimeError("CLEAR_FILTER requires COM mode")

    def _kw_sort_range(self, p):
        addr = p[0]
        sort_col = int(p[1]) if len(p) > 1 else 1
        ascending = (p[2].lower() != "false") if len(p) > 2 else True
        if not self._com:
            raise RuntimeError("SORT_RANGE requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        key_cell = rng.Cells(1, sort_col)
        rng.Sort(Key1=key_cell, Order1=(1 if ascending else 2), Header=1)
        return f"Sorted {addr} by col {sort_col} ({'asc' if ascending else 'desc'})"

    def _kw_remove_duplicates(self, p):
        addr = p[0]
        cols = [int(c) for c in p[1].split(",")] if len(p) > 1 else [1]
        if self._com:
            self._com.app.ActiveSheet.Range(addr).RemoveDuplicates(Columns=cols, Header=1)
            return f"Removed duplicates in {addr}"
        raise RuntimeError("REMOVE_DUPLICATES requires COM mode")

    def _kw_data_validation(self, p):
        addr, val_type = p[0], p[1].lower()
        formula1 = p[2] if len(p) > 2 else ""
        formula2 = p[3] if len(p) > 3 else ""
        if not self._com:
            raise RuntimeError("DATA_VALIDATION requires COM mode")
        rng = self._com.app.ActiveSheet.Range(addr)
        rng.Validation.Delete()
        type_map = {"list": 3, "whole": 1, "decimal": 2, "date": 4,
                    "time": 5, "textlength": 6, "custom": 7}
        vt = type_map.get(val_type, 3)
        if formula2:
            rng.Validation.Add(Type=vt, AlertStyle=1, Operator=1,
                               Formula1=formula1, Formula2=formula2)
        else:
            rng.Validation.Add(Type=vt, AlertStyle=1, Formula1=formula1)
        return f"Validation '{val_type}' on {addr}"

    def _kw_set_zoom(self, p):
        percent = int(p[0])
        if self._com:
            self._com.app.ActiveWindow.Zoom = percent
            return f"Zoom set to {percent}%"
        raise RuntimeError("SET_ZOOM requires COM mode")

    def _kw_named_range(self, p):
        name, addr = p[0], p[1]
        scope = p[2].lower() if len(p) > 2 else "workbook"
        if self._com:
            if scope == "sheet":
                self._com.app.ActiveSheet.Names.Add(Name=name, RefersTo=f"={addr}")
            else:
                self._com.app.ActiveWorkbook.Names.Add(Name=name, RefersTo=f"={addr}")
            return f"Named range '{name}' → {addr}"
        raise RuntimeError("NAMED_RANGE requires COM mode")

    def _kw_delete_named_range(self, p):
        if self._com:
            self._com.app.ActiveWorkbook.Names(p[0]).Delete()
            return f"Deleted named range '{p[0]}'"
        raise RuntimeError("DELETE_NAMED_RANGE requires COM mode")

    def _kw_add_comment(self, p):
        row, col = int(p[0]), int(p[1])
        text = p[2]
        if self._com:
            cell = self._com.app.ActiveSheet.Cells(row, col)
            try:
                cell.Comment.Delete()
            except Exception:
                pass
            cell.AddComment(text)
            return f"Comment added at ({row},{col})"
        raise RuntimeError("ADD_COMMENT requires COM mode")

    def _kw_delete_comment(self, p):
        row, col = int(p[0]), int(p[1])
        if self._com:
            self._com.app.ActiveSheet.Cells(row, col).Comment.Delete()
            return f"Comment deleted at ({row},{col})"
        raise RuntimeError("DELETE_COMMENT requires COM mode")

    def _kw_add_hyperlink(self, p):
        row, col = int(p[0]), int(p[1])
        url = p[2]
        display = p[3] if len(p) > 3 else url
        if self._com:
            cell = self._com.app.ActiveSheet.Cells(row, col)
            self._com.app.ActiveSheet.Hyperlinks.Add(
                Anchor=cell, Address=url, TextToDisplay=display)
            return f"Hyperlink '{url}' at ({row},{col})"
        raise RuntimeError("ADD_HYPERLINK requires COM mode")

    def _kw_add_chart(self, p):
        data_range = p[0]
        chart_type_map = {
            "column": -4100, "bar": 57, "line": 4, "pie": 5,
            "area": 1, "scatter": -4169, "doughnut": -4120,
            "radar": -4151, "surface": 83, "bubble": 15,
        }
        ct = p[1].lower() if len(p) > 1 else "column"
        title = p[2] if len(p) > 2 else ""
        if not self._com:
            raise RuntimeError("ADD_CHART requires COM mode")
        ws = self._com.app.ActiveSheet
        chart = ws.Shapes.AddChart2(-1, chart_type_map.get(ct, -4100)).Chart
        chart.SetSourceData(ws.Range(data_range))
        if title:
            chart.HasTitle = True
            chart.ChartTitle.Text = title
        return f"Chart '{ct}' from {data_range}"

    def _kw_add_image(self, p):
        image_path = os.path.abspath(p[0])
        cell_addr = p[1] if len(p) > 1 else "A1"
        width = float(p[2]) if len(p) > 2 else -1
        height = float(p[3]) if len(p) > 3 else -1
        if not self._com:
            raise RuntimeError("ADD_IMAGE requires COM mode")
        ws = self._com.app.ActiveSheet
        cell = ws.Range(cell_addr)
        pic = ws.Shapes.AddPicture(
            image_path, False, True,
            cell.Left, cell.Top,
            width if width > 0 else -1,
            height if height > 0 else -1)
        if width <= 0:
            pic.ScaleWidth(1, True)
        if height <= 0:
            pic.ScaleHeight(1, True)
        return f"Image inserted at {cell_addr}"

    def _kw_set_print_area(self, p):
        if self._com:
            self._com.app.ActiveSheet.PageSetup.PrintArea = p[0]
            return f"Print area set to {p[0]}"
        raise RuntimeError("SET_PRINT_AREA requires COM mode")

    def _kw_set_page_setup(self, p):
        if not self._com:
            raise RuntimeError("SET_PAGE_SETUP requires COM mode")
        ps = self._com.app.ActiveSheet.PageSetup
        orient = p[0].lower() if p else "portrait"
        ps.Orientation = 2 if orient == "landscape" else 1
        if len(p) > 1 and p[1]:
            ps.PaperSize = int(p[1])
        if len(p) > 2 and p[2]:
            ps.FitToPagesWide = int(p[2])
        if len(p) > 3 and p[3]:
            ps.FitToPagesTall = int(p[3])
        return f"Page setup: {orient}"

    def _kw_print_preview(self, p):
        if self._com:
            self._com.app.ActiveSheet.PrintPreview()
            return "Print preview shown"
        raise RuntimeError("PRINT_PREVIEW requires COM mode")

    # ═══════════════════════════════════════════════════════════════════════
    # New popup / UI operations
    # ═══════════════════════════════════════════════════════════════════════

    def _kw_popup_double_click(self, p):
        ctrl_name = p[0]
        title_pat = p[1] if len(p) > 1 else ".*"
        ctrl = self._find_uia_control(ctrl_name, title_pat)
        ctrl.double_click_input()
        return f"Double-clicked '{ctrl_name}'"

    def _kw_popup_right_click(self, p):
        ctrl_name = p[0]
        title_pat = p[1] if len(p) > 1 else ".*"
        ctrl = self._find_uia_control(ctrl_name, title_pat)
        ctrl.click_input(button="right")
        return f"Right-clicked '{ctrl_name}'"

    def _kw_popup_tree_select(self, p):
        node_path = p[0]
        title_pat = p[1] if len(p) > 1 else ".*"
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    import re
                    if not re.search(title_pat, win.window_text(), re.IGNORECASE):
                        continue
                    for child in win.descendants():
                        if child.element_info.control_type == "Tree":
                            parts = node_path.split("|")
                            item = child.get_item(parts[0])
                            for part in parts[1:]:
                                item.expand()
                                time.sleep(0.3)
                                item = item.get_child(part)
                            item.select()
                            return f"Selected tree node '{node_path}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"TreeView node '{node_path}' not found")

    def _kw_popup_slider(self, p):
        slider_name = p[0]
        value = float(p[1])
        title_pat = p[2] if len(p) > 2 else ".*"
        ctrl = self._find_uia_control(slider_name, title_pat, "Slider")
        ctrl.set_value(value)
        return f"Slider '{slider_name}' set to {value}"

    def _kw_popup_date_pick(self, p):
        picker_name = p[0]
        date_val = p[1]
        title_pat = p[2] if len(p) > 2 else ".*"
        ctrl = self._find_uia_control(picker_name, title_pat)
        try:
            from pywinauto.controls.uia_controls import DateTimePickerWrapper
            ctrl.set_time(date_val)
        except Exception:
            ctrl.type_keys(date_val, with_spaces=True)
        return f"Date picker '{picker_name}' set to {date_val}"

    def _kw_popup_scroll(self, p):
        direction = p[0].lower()
        amount = int(p[1]) if len(p) > 1 else 3
        title_pat = p[2] if len(p) > 2 else ".*"
        try:
            from pywinauto import Desktop
            import re
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    if not re.search(title_pat, win.window_text(), re.IGNORECASE):
                        continue
                    if direction in ("up", "down"):
                        clicks = amount if direction == "down" else -amount
                        win.scroll(direction="down", amount=abs(clicks))
                    elif direction in ("left", "right"):
                        clicks = amount if direction == "right" else -amount
                        win.scroll(direction="right", amount=abs(clicks))
                    return f"Scrolled {direction} x{amount}"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"Scroll failed on '{title_pat}'")

    def _kw_popup_close(self, p):
        title_pat = p[0] if p else ".*"
        method = p[1].lower() if len(p) > 1 else "close"
        try:
            from pywinauto import Desktop
            import re
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    if not re.search(title_pat, win.window_text(), re.IGNORECASE):
                        continue
                    if method == "escape":
                        win.type_keys("{ESC}")
                    elif method == "alt_f4":
                        win.type_keys("%{F4}")
                    else:
                        win.close()
                    return f"Closed popup (method={method})"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"No popup matching '{title_pat}'")

    def _kw_popup_menu_select(self, p):
        menu_item = p[0]
        submenu = p[1] if len(p) > 1 else None
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    if win.element_info.class_name == "#32768":
                        for child in win.descendants():
                            if (child.element_info.control_type == "MenuItem" and
                                    child.element_info.name and
                                    menu_item.lower() in child.element_info.name.lower()):
                                child.click_input()
                                if submenu:
                                    time.sleep(0.3)
                                    for win2 in desk.windows():
                                        if win2.element_info.class_name == "#32768":
                                            for c2 in win2.descendants():
                                                if (c2.element_info.control_type == "MenuItem" and
                                                        c2.element_info.name and
                                                        submenu.lower() in c2.element_info.name.lower()):
                                                    c2.click_input()
                                                    return f"Selected menu '{menu_item}' > '{submenu}'"
                                return f"Selected menu '{menu_item}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"Menu item '{menu_item}' not found")

    def _kw_popup_get_text(self, p):
        ctrl_name = p[0]
        var_name = p[1]
        title_pat = p[2] if len(p) > 2 else ".*"
        ctrl = self._find_uia_control(ctrl_name, title_pat)
        text = ctrl.window_text()
        self._variables[var_name] = text
        return f"${{{var_name}}} = '{text}'"

    def _kw_popup_wait_close(self, p):
        title_pat = p[0]
        timeout = float(p[1]) if len(p) > 1 else 30.0
        deadline = time.time() + timeout
        while time.time() < deadline:
            hwnd = self._find_popup_hwnd(title_pat)
            if not hwnd:
                return f"Popup '{title_pat}' closed"
            time.sleep(0.5)
        raise TimeoutError(f"POPUP_WAIT_CLOSE: '{title_pat}' still open after {timeout}s")

    def _kw_popup_drag(self, p):
        fx, fy, tx, ty = int(p[0]), int(p[1]), int(p[2]), int(p[3])
        title_pat = p[4] if len(p) > 4 else ".*"
        try:
            from pywinauto import Desktop
            import re
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    if not re.search(title_pat, win.window_text(), re.IGNORECASE):
                        continue
                    rect = win.rectangle()
                    abs_fx = rect.left + fx
                    abs_fy = rect.top + fy
                    abs_tx = rect.left + tx
                    abs_ty = rect.top + ty
                    win.drag_mouse_input(
                        dst=(abs_tx, abs_ty),
                        src=(abs_fx, abs_fy),
                        button="left",
                    )
                    return f"Dragged ({fx},{fy}) → ({tx},{ty})"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"POPUP_DRAG failed on '{title_pat}'")

    def _kw_file_dialog_select(self, p):
        file_path = os.path.abspath(p[0])
        title_pat = p[1] if len(p) > 1 else ".*"
        try:
            from pywinauto import Desktop
            desk = Desktop(backend="uia")
            import re
            for win in desk.windows():
                try:
                    title = win.window_text()
                    if not re.search(title_pat, title, re.IGNORECASE):
                        continue
                    cls = win.element_info.class_name
                    if cls in ("#32770", "ToolbarWindow32", ""):
                        edit = win.child_window(control_type="Edit")
                        edit.set_text(file_path)
                        time.sleep(0.3)
                        try:
                            btn = win.child_window(title_re="(Open|Save|OK)", control_type="Button")
                            btn.click_input()
                        except Exception:
                            win.type_keys("{ENTER}")
                        return f"File dialog: selected '{file_path}'"
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"File dialog not found for '{title_pat}'")

    # ═══════════════════════════════════════════════════════════════════════
    # Flow control
    # ═══════════════════════════════════════════════════════════════════════

    def _kw_if_cell_equals(self, p):
        row, col = int(p[0]), int(p[1])
        expected = p[2]
        goto_step = p[3]
        actual = self._excel.read_data(row, col)
        if str(actual) == str(expected):
            return f"BRANCH: cell ({row},{col}) == '{expected}' → goto {goto_step}"
        return f"NO BRANCH: cell ({row},{col}) = '{actual}' != '{expected}'"

    def _kw_loop_range(self, p):
        self._variables["_loop_start"] = int(p[0])
        self._variables["_loop_end"] = int(p[1])
        self._variables["_loop_label"] = p[2] if len(p) > 2 else ""
        self._variables["_loop_current"] = int(p[0])
        return f"Loop {p[0]}..{p[1]}"

    def _kw_end_loop(self, p):
        curr = self._variables.get("_loop_current", 0)
        end = self._variables.get("_loop_end", 0)
        if curr < end:
            self._variables["_loop_current"] = curr + 1
            return f"Loop iteration {curr + 1}"
        return "Loop complete"

    # ═══════════════════════════════════════════════════════════════════════
    # UIA helper for new popup keywords
    # ═══════════════════════════════════════════════════════════════════════

    def _find_uia_control(self, ctrl_name: str, title_pattern: str = ".*",
                          control_type: Optional[str] = None):
        """Find a UIA control by name across visible dialogs."""
        try:
            from pywinauto import Desktop
            import re
            desk = Desktop(backend="uia")
            for win in desk.windows():
                try:
                    title = win.window_text()
                    if not re.search(title_pattern, title, re.IGNORECASE):
                        continue
                    criteria = {"title_re": f".*{re.escape(ctrl_name)}.*"}
                    if control_type:
                        criteria["control_type"] = control_type
                    ctrl = win.child_window(**criteria)
                    if ctrl.exists():
                        return ctrl
                except Exception:
                    continue
        except ImportError:
            pass
        raise RuntimeError(f"Control '{ctrl_name}' not found in dialog '{title_pattern}'")

    @staticmethod
    def _auto_type(val: str) -> Any:
        if not isinstance(val, str):
            return val
        low = val.lower()
        if low in ("true", "yes"):
            return True
        if low in ("false", "no"):
            return False
        try:
            return int(val)
        except ValueError:
            pass
        try:
            return float(val)
        except ValueError:
            pass
        return val

    @classmethod
    def print_keyword_reference(cls):
        print("\n" + "=" * 70)
        print("  KEYWORD REFERENCE")
        print("=" * 70)
        for kw, desc in sorted(cls.KEYWORD_HELP.items()):
            print(f"  {kw:20s}  {desc}")
        print("=" * 70 + "\n")
