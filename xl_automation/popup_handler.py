"""
Popup Handler Module
Runs a background thread that watches for Excel dialog windows and
interacts with them based on configurable rules: clicking buttons,
filling form fields, selecting dropdowns, toggling checkboxes, etc.

Requires: pywinauto, pywin32
"""

import threading
import time
import logging
import re
import os
from dataclasses import dataclass, field
from typing import List, Optional, Callable, Any, Dict, Union
from enum import Enum

try:
    from pywinauto import Desktop, Application, findwindows, timings
    from pywinauto.controls.uia_controls import (
        ButtonWrapper, EditWrapper, ComboBoxWrapper, ListItemWrapper,
    )
    from pywinauto.controls.uiawrapper import UIAWrapper
    _HAS_PYWINAUTO = True
except ImportError:
    _HAS_PYWINAUTO = False

try:
    import win32gui
    import win32process
    import win32con
    _HAS_WIN32GUI = True
except ImportError:
    _HAS_WIN32GUI = False


logger = logging.getLogger("popup_handler")


# ---------------------------------------------------------------------------
# Action types -- each describes one interaction step inside a dialog
# ---------------------------------------------------------------------------

class ActionType(Enum):
    CLICK_BUTTON = "click_button"
    CLICK_AT = "click_at"
    FILL_FIELD = "fill_field"
    SELECT_COMBO = "select_combo"
    CHECK_BOX = "check_box"
    UNCHECK_BOX = "uncheck_box"
    SEND_KEYS = "send_keys"
    CLOSE_WINDOW = "close_window"
    IMAGE_CLICK = "image_click"
    CUSTOM = "custom"


@dataclass
class PopupAction:
    """A single interaction step inside a popup dialog."""
    action_type: ActionType
    target: str = ""
    value: str = ""
    x_offset: int = 0
    y_offset: int = 0
    image_path: str = ""
    custom_fn: Optional[Callable] = None
    delay_before: float = 0.3
    delay_after: float = 0.3


def click_button(button_text: str, delay_before: float = 0.3) -> PopupAction:
    """Click a button identified by its visible text (OK, Yes, Enable, Edit, Save ...)."""
    return PopupAction(ActionType.CLICK_BUTTON, target=button_text, delay_before=delay_before)


def fill_field(field_label: str, value: str, delay_before: float = 0.2) -> PopupAction:
    """Type a value into a text field identified by its label or automation id."""
    return PopupAction(ActionType.FILL_FIELD, target=field_label, value=value, delay_before=delay_before)


def select_combo(combo_label: str, item_text: str) -> PopupAction:
    """Select an item from a dropdown/combo box."""
    return PopupAction(ActionType.SELECT_COMBO, target=combo_label, value=item_text)


def check_box(checkbox_label: str) -> PopupAction:
    """Check a checkbox."""
    return PopupAction(ActionType.CHECK_BOX, target=checkbox_label)


def uncheck_box(checkbox_label: str) -> PopupAction:
    """Uncheck a checkbox."""
    return PopupAction(ActionType.UNCHECK_BOX, target=checkbox_label)


def send_keys(keys: str, delay_before: float = 0.2) -> PopupAction:
    """Send raw keystrokes to the focused window (e.g. '{ENTER}', '{TAB}', '%y')."""
    return PopupAction(ActionType.SEND_KEYS, value=keys, delay_before=delay_before)


def close_window(delay_before: float = 0.1) -> PopupAction:
    """Force-close the popup window."""
    return PopupAction(ActionType.CLOSE_WINDOW, delay_before=delay_before)


def custom_action(fn: Callable[[Any], None], delay_before: float = 0.1) -> PopupAction:
    """Run arbitrary code with the dialog wrapper passed as argument."""
    return PopupAction(ActionType.CUSTOM, custom_fn=fn, delay_before=delay_before)


def click_at(x_offset: int, y_offset: int, delay_before: float = 0.3) -> PopupAction:
    """
    Click at a fixed (x, y) offset relative to the dialog's top-left corner.
    Use this when a control has no identifiable text or automation ID —
    common with custom VB UserForms and owner-drawn controls.
    """
    return PopupAction(ActionType.CLICK_AT, x_offset=x_offset, y_offset=y_offset,
                       delay_before=delay_before)


def image_click(image_path: str, delay_before: float = 0.5) -> PopupAction:
    """
    Locate a button/control by matching a reference screenshot snippet,
    then click its centre.  Requires Pillow (and optionally opencv-python
    for sub-image matching).  Fall back to coordinate click if no match.
    """
    return PopupAction(ActionType.IMAGE_CLICK, image_path=image_path,
                       delay_before=delay_before)


# ---------------------------------------------------------------------------
# PopupRule -- defines HOW to recognise a popup and WHAT to do with it
# ---------------------------------------------------------------------------

@dataclass
class PopupRule:
    """
    Defines how to match a popup window and what actions to perform on it.

    Matching:
        match_title     : regex or substring to match the window title
        match_any_text  : regex or substring found in ANY child control's text
        match_class     : window class name (e.g. '#32770' for standard dialogs)
        match_condition : optional callable(window_wrapper) -> bool for custom logic

    Behaviour:
        actions         : ordered list of PopupAction to execute
        max_uses        : how many times this rule may fire (0 = unlimited)
        priority        : lower number = matched first
        name            : human-readable label for logging
    """
    match_title: str = ""
    match_any_text: str = ""
    match_class: str = ""
    match_condition: Optional[Callable] = None
    actions: List[PopupAction] = field(default_factory=list)
    max_uses: int = 0
    priority: int = 100
    name: str = ""

    _use_count: int = field(default=0, init=False, repr=False)


# ---------------------------------------------------------------------------
# Convenience rule builders for common popup categories
# ---------------------------------------------------------------------------

def security_ok_rule(title_pattern: str = ".*", priority: int = 50, name: str = "security_ok") -> PopupRule:
    """Auto-click OK / Enable Content on security popups."""
    return PopupRule(
        match_title=title_pattern,
        match_any_text=r"(?i)(security|macro|enable|protected|trust|blocked)",
        actions=[click_button("OK"), click_button("Yes"), click_button("Enable Content")],
        priority=priority,
        name=name,
    )


def enable_editing_rule(priority: int = 40, name: str = "enable_editing") -> PopupRule:
    """Click 'Enable Editing' on Protected View bar."""
    return PopupRule(
        match_any_text=r"(?i)enable editing",
        actions=[click_button("Enable Editing")],
        priority=priority,
        name=name,
    )


def update_links_rule(choice: str = "Don't Update", priority: int = 45, name: str = "update_links") -> PopupRule:
    """Handle the 'Update Links' dialog."""
    return PopupRule(
        match_any_text=r"(?i)(update|links|linked)",
        actions=[click_button(choice)],
        priority=priority,
        name=name,
    )


def readonly_edit_rule(priority: int = 42, name: str = "readonly_edit") -> PopupRule:
    """Click 'Edit' when a Read-Only prompt appears."""
    return PopupRule(
        match_any_text=r"(?i)(read.only|locked for editing|in use by)",
        actions=[click_button("Edit"), click_button("Yes"), click_button("OK")],
        priority=priority,
        name=name,
    )


def save_prompt_rule(choice: str = "Don't Save", priority: int = 60, name: str = "save_prompt") -> PopupRule:
    """Handle 'Do you want to save?' prompts."""
    return PopupRule(
        match_any_text=r"(?i)(save changes|do you want to save|save.*before)",
        actions=[click_button(choice)],
        priority=priority,
        name=name,
    )


def form_fill_rule(
    title_pattern: str,
    field_values: Dict[str, str],
    submit_button: str = "OK",
    priority: int = 70,
    name: str = "form_fill",
) -> PopupRule:
    """
    Fill a form popup: type values into labelled fields, then click submit.

    Args:
        title_pattern: regex to match the dialog title
        field_values: dict mapping field label -> value to type
        submit_button: button text to click after filling fields
    """
    actions: List[PopupAction] = []
    for label, value in field_values.items():
        actions.append(fill_field(label, value))
    actions.append(click_button(submit_button))
    return PopupRule(
        match_title=title_pattern,
        actions=actions,
        priority=priority,
        name=name,
    )


def generic_click_rule(
    title_pattern: str,
    button_text: str,
    priority: int = 80,
    name: str = "",
) -> PopupRule:
    """Click a specific button on any dialog matching the title."""
    return PopupRule(
        match_title=title_pattern,
        actions=[click_button(button_text)],
        priority=priority,
        name=name or f"click_{button_text}",
    )


def catch_all_ok_rule(priority: int = 999, name: str = "catch_all_ok") -> PopupRule:
    """Last-resort: click OK/Yes/Close on any unmatched dialog."""
    return PopupRule(
        match_title=".*",
        match_class="#32770",
        actions=[
            click_button("OK"),
            click_button("Yes"),
            click_button("Close"),
            close_window(),
        ],
        priority=priority,
        name=name,
    )


# ---------------------------------------------------------------------------
# PopupHandler -- background thread that watches and acts
# ---------------------------------------------------------------------------

class PopupHandler:
    """
    Background watcher that monitors for Excel popup windows and
    handles them based on the configured rules.

    Usage:
        handler = PopupHandler(excel_pid=1234)
        handler.add_rule(security_ok_rule())
        handler.add_rule(form_fill_rule("Login", {"User": "admin", "Pass": "x"}))
        handler.start()

        # ... do Excel COM work ... popups are handled automatically

        handler.stop()
    """

    def __init__(
        self,
        excel_pid: Optional[int] = None,
        poll_interval: float = 0.5,
        rules: Optional[List[PopupRule]] = None,
    ):
        if not _HAS_PYWINAUTO:
            raise ImportError("pywinauto is required. Install with: pip install pywinauto")

        self._pid = excel_pid
        self._poll_interval = poll_interval
        self._rules: List[PopupRule] = sorted(rules or [], key=lambda r: r.priority)
        self._thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()
        self._handled_hwnds: set = set()
        self._lock = threading.Lock()
        self.handled_log: List[Dict[str, Any]] = []

    # -- rule management ----------------------------------------------------

    def add_rule(self, rule: PopupRule) -> None:
        with self._lock:
            self._rules.append(rule)
            self._rules.sort(key=lambda r: r.priority)

    def remove_rule(self, name: str) -> None:
        with self._lock:
            self._rules = [r for r in self._rules if r.name != name]

    def clear_rules(self) -> None:
        with self._lock:
            self._rules.clear()

    @property
    def excel_pid(self) -> Optional[int]:
        return self._pid

    @excel_pid.setter
    def excel_pid(self, pid: int) -> None:
        self._pid = pid

    # -- lifecycle ----------------------------------------------------------

    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._handled_hwnds.clear()
        self._thread = threading.Thread(target=self._watch_loop, daemon=True, name="PopupHandler")
        self._thread.start()
        logger.info("PopupHandler started (pid=%s, rules=%d)", self._pid, len(self._rules))

    def stop(self, timeout: float = 5.0) -> None:
        self._stop_event.set()
        if self._thread:
            self._thread.join(timeout=timeout)
        logger.info("PopupHandler stopped. Handled %d popups.", len(self.handled_log))

    @property
    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    # -- the watcher loop ---------------------------------------------------

    def _watch_loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                self._scan_once()
            except Exception as e:
                logger.debug("PopupHandler scan error: %s", e)
            self._stop_event.wait(self._poll_interval)

    def _scan_once(self) -> None:
        dialogs = self._find_popup_windows()
        for dlg_handle, dlg_title in dialogs:
            if dlg_handle in self._handled_hwnds:
                continue
            matched_rule = self._match_rule(dlg_handle, dlg_title)
            if matched_rule:
                logger.info("Popup matched rule '%s': title='%s' hwnd=%s",
                            matched_rule.name, dlg_title, dlg_handle)
                success = self._execute_rule(matched_rule, dlg_handle, dlg_title)
                if success:
                    self._handled_hwnds.add(dlg_handle)
                    matched_rule._use_count += 1
                    self.handled_log.append({
                        "rule": matched_rule.name,
                        "title": dlg_title,
                        "hwnd": dlg_handle,
                        "time": time.time(),
                    })

    def _find_popup_windows(self) -> List[tuple]:
        """Find dialog/popup windows belonging to the Excel process."""
        results = []
        if not _HAS_WIN32GUI:
            return results

        def _enum_callback(hwnd, _):
            if not win32gui.IsWindowVisible(hwnd):
                return
            try:
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
            except Exception:
                return
            if self._pid and pid != self._pid:
                return
            title = win32gui.GetWindowText(hwnd)
            class_name = win32gui.GetClassName(hwnd)
            is_dialog = class_name in ('#32770', 'NUIDialog', 'bosa_sdm_msword',
                                       'bosa_sdm_XL', 'ThunderDFrame', 'MsoCommandBarPopup')
            is_excel_child = 'excel' in title.lower() or 'microsoft' in title.lower()
            has_title = len(title.strip()) > 0
            if has_title and (is_dialog or is_excel_child):
                results.append((hwnd, title))

        try:
            win32gui.EnumWindows(_enum_callback, None)
        except Exception:
            pass
        return results

    def _get_all_window_text(self, hwnd: int) -> str:
        """Collect all visible text from a dialog and its children."""
        texts = []
        try:
            texts.append(win32gui.GetWindowText(hwnd))
        except Exception:
            pass

        def _enum_child(child_hwnd, _):
            try:
                text = win32gui.GetWindowText(child_hwnd)
                if text:
                    texts.append(text)
            except Exception:
                pass

        try:
            win32gui.EnumChildWindows(hwnd, _enum_child, None)
        except Exception:
            pass
        return "\n".join(texts)

    def _match_rule(self, hwnd: int, title: str) -> Optional[PopupRule]:
        all_text = None
        class_name = ""
        try:
            class_name = win32gui.GetClassName(hwnd)
        except Exception:
            pass

        with self._lock:
            for rule in self._rules:
                if rule.max_uses > 0 and rule._use_count >= rule.max_uses:
                    continue

                if rule.match_title:
                    if not re.search(rule.match_title, title, re.IGNORECASE):
                        continue

                if rule.match_class:
                    if rule.match_class.lower() != class_name.lower():
                        continue

                if rule.match_any_text:
                    if all_text is None:
                        all_text = self._get_all_window_text(hwnd)
                    if not re.search(rule.match_any_text, all_text, re.IGNORECASE):
                        continue

                if rule.match_condition:
                    try:
                        if not rule.match_condition(hwnd):
                            continue
                    except Exception:
                        continue

                return rule
        return None

    def _execute_rule(self, rule: PopupRule, hwnd: int, title: str) -> bool:
        """Execute the actions defined in a rule against the dialog window."""
        try:
            dlg = self._wrap_window(hwnd)
            if dlg is None:
                return False
        except Exception as e:
            logger.debug("Cannot wrap hwnd %s: %s", hwnd, e)
            return False

        any_success = False
        for action in rule.actions:
            try:
                time.sleep(action.delay_before)
                ok = self._do_action(action, dlg, hwnd)
                if ok:
                    any_success = True
                    time.sleep(action.delay_after)
                    if not win32gui.IsWindow(hwnd):
                        break
            except Exception as e:
                logger.debug("Action %s failed on '%s': %s", action.action_type, title, e)
                continue

        return any_success

    def _wrap_window(self, hwnd: int) -> Optional[Any]:
        """Wrap a raw HWND into a pywinauto dialog object."""
        try:
            app = Application(backend="uia").connect(handle=hwnd)
            return app.window(handle=hwnd)
        except Exception:
            pass
        try:
            app = Application(backend="win32").connect(handle=hwnd)
            return app.window(handle=hwnd)
        except Exception:
            pass
        return None

    def _do_action(self, action: PopupAction, dlg: Any, hwnd: int) -> bool:
        """Execute a single PopupAction on a dialog wrapper."""

        if action.action_type == ActionType.CLICK_BUTTON:
            return self._act_click_button(dlg, action.target)

        elif action.action_type == ActionType.CLICK_AT:
            return self._act_click_at(hwnd, action.x_offset, action.y_offset)

        elif action.action_type == ActionType.FILL_FIELD:
            return self._act_fill_field(dlg, action.target, action.value)

        elif action.action_type == ActionType.SELECT_COMBO:
            return self._act_select_combo(dlg, action.target, action.value)

        elif action.action_type == ActionType.CHECK_BOX:
            return self._act_checkbox(dlg, action.target, check=True)

        elif action.action_type == ActionType.UNCHECK_BOX:
            return self._act_checkbox(dlg, action.target, check=False)

        elif action.action_type == ActionType.SEND_KEYS:
            dlg.set_focus()
            dlg.type_keys(action.value, with_spaces=True)
            return True

        elif action.action_type == ActionType.IMAGE_CLICK:
            return self._act_image_click(hwnd, action.image_path)

        elif action.action_type == ActionType.CLOSE_WINDOW:
            try:
                dlg.close()
            except Exception:
                try:
                    dlg.type_keys("%{F4}")
                except Exception:
                    pass
            return True

        elif action.action_type == ActionType.CUSTOM:
            if action.custom_fn:
                action.custom_fn(dlg)
                return True

        return False

    # -- individual action implementations ----------------------------------

    def _act_click_button(self, dlg: Any, button_text: str) -> bool:
        """Find a button by text and click it. Tries multiple strategies."""
        for best_match in (False, True):
            try:
                btn = dlg.child_window(title=button_text, control_type="Button",
                                       best_match=best_match)
                if btn.exists(timeout=0.5):
                    btn.click_input()
                    return True
            except Exception:
                pass

        try:
            btn = dlg.child_window(title_re=f"(?i).*{re.escape(button_text)}.*",
                                    control_type="Button")
            if btn.exists(timeout=0.5):
                btn.click_input()
                return True
        except Exception:
            pass

        try:
            for child in dlg.children():
                ctrl_text = ""
                try:
                    ctrl_text = child.window_text()
                except Exception:
                    pass
                if button_text.lower() in ctrl_text.lower():
                    child.click_input()
                    return True
        except Exception:
            pass

        return False

    def _act_fill_field(self, dlg: Any, field_label: str, value: str) -> bool:
        """Find a text field by its associated label and type into it."""
        try:
            edit = dlg.child_window(title=field_label, control_type="Edit")
            if edit.exists(timeout=0.5):
                edit.set_edit_text(value)
                return True
        except Exception:
            pass

        try:
            edit = dlg.child_window(title_re=f"(?i).*{re.escape(field_label)}.*",
                                     control_type="Edit")
            if edit.exists(timeout=0.5):
                edit.set_edit_text(value)
                return True
        except Exception:
            pass

        try:
            label = dlg.child_window(title_re=f"(?i).*{re.escape(field_label)}.*",
                                      control_type="Text")
            if label.exists(timeout=0.3):
                rect = label.rectangle()
                for child in dlg.children(control_type="Edit"):
                    cr = child.rectangle()
                    if abs(cr.top - rect.top) < 40 and cr.left > rect.left:
                        child.set_edit_text(value)
                        return True
                    if cr.top > rect.bottom and cr.top - rect.bottom < 30:
                        child.set_edit_text(value)
                        return True
        except Exception:
            pass

        try:
            edits = dlg.children(control_type="Edit")
            idx = 0
            try:
                idx = int(field_label)
            except ValueError:
                pass
            if 0 <= idx < len(edits):
                edits[idx].set_edit_text(value)
                return True
        except Exception:
            pass

        return False

    def _act_select_combo(self, dlg: Any, combo_label: str, item_text: str) -> bool:
        """Select an item from a combobox/dropdown."""
        try:
            combo = dlg.child_window(title_re=f"(?i).*{re.escape(combo_label)}.*",
                                      control_type="ComboBox")
            if combo.exists(timeout=0.5):
                combo.select(item_text)
                return True
        except Exception:
            pass

        try:
            combos = dlg.children(control_type="ComboBox")
            idx = 0
            try:
                idx = int(combo_label)
            except ValueError:
                pass
            if 0 <= idx < len(combos):
                combos[idx].select(item_text)
                return True
        except Exception:
            pass

        return False

    def _act_click_at(self, hwnd: int, x_offset: int, y_offset: int) -> bool:
        """Click at absolute screen coords derived from dialog position + offset.

        Uses pywinauto.mouse.click (UIA-based) instead of ctypes mouse_event
        to avoid EDR/AV heuristics in VDI/VM environments.
        """
        try:
            rect = win32gui.GetWindowRect(hwnd)
            abs_x = rect[0] + x_offset
            abs_y = rect[1] + y_offset
            from pywinauto import mouse
            mouse.click(button="left", coords=(abs_x, abs_y))
            logger.info("CLICK_AT offset (%d, %d) → screen (%d, %d)", x_offset, y_offset, abs_x, abs_y)
            return True
        except Exception as e:
            logger.debug("click_at failed: %s", e)
            return False

    def _act_image_click(self, hwnd: int, image_path: str) -> bool:
        """Locate a control by matching a reference image within the dialog screenshot."""
        try:
            from PIL import ImageGrab
            import numpy as np
        except ImportError:
            logger.warning("IMAGE_CLICK requires Pillow: pip install Pillow")
            return False

        try:
            rect = win32gui.GetWindowRect(hwnd)
            screenshot = ImageGrab.grab(bbox=rect)
            ref_img = None
            try:
                from PIL import Image
                ref_img = Image.open(image_path)
            except Exception as e:
                logger.warning("Cannot load reference image '%s': %s", image_path, e)
                return False

            screenshot_np = np.array(screenshot)
            ref_np = np.array(ref_img.convert("RGB"))
            match_pos = self._find_subimage(screenshot_np, ref_np)

            if match_pos:
                cx = rect[0] + match_pos[0] + ref_np.shape[1] // 2
                cy = rect[1] + match_pos[1] + ref_np.shape[0] // 2
                from pywinauto import mouse
                mouse.click(button="left", coords=(cx, cy))
                logger.info("IMAGE_CLICK matched at (%d, %d)", cx, cy)
                return True
            else:
                logger.warning("IMAGE_CLICK: no match found for '%s'", image_path)
                return False
        except Exception as e:
            logger.debug("image_click failed: %s", e)
            return False

    @staticmethod
    def _find_subimage(haystack, needle, threshold: float = 0.90):
        """Sliding-window sub-image search; returns top-left (x,y) or None."""
        try:
            import cv2
            result = cv2.matchTemplate(haystack, needle, cv2.TM_CCOEFF_NORMED)
            _, max_val, _, max_loc = cv2.minMaxLoc(result)
            if max_val >= threshold:
                return max_loc
        except ImportError:
            h, w = needle.shape[:2]
            H, W = haystack.shape[:2]
            for y in range(0, H - h, 4):
                for x in range(0, W - w, 4):
                    region = haystack[y:y+h, x:x+w]
                    if region.shape == needle.shape:
                        diff = abs(region.astype(float) - needle.astype(float)).mean()
                        if diff < (255 * (1 - threshold)):
                            return (x, y)
        return None

    def _act_checkbox(self, dlg: Any, label: str, check: bool) -> bool:
        """Check or uncheck a checkbox control."""
        try:
            cb = dlg.child_window(title_re=f"(?i).*{re.escape(label)}.*",
                                   control_type="CheckBox")
            if cb.exists(timeout=0.5):
                state = cb.get_toggle_state()
                needs_toggle = (check and state != 1) or (not check and state != 0)
                if needs_toggle:
                    cb.toggle()
                return True
        except Exception:
            pass
        return False


# ---------------------------------------------------------------------------
# Utility: snapshot all visible dialogs (for debugging / rule authoring)
# ---------------------------------------------------------------------------

def snapshot_dialogs(pid: Optional[int] = None) -> List[Dict[str, Any]]:
    """
    Capture info about every visible popup/dialog for the given process.
    Useful for inspecting what popups appear so you can write matching rules.

    Returns a list of dicts with keys:
        hwnd, title, class_name, controls: [{type, text, auto_id, rect}, ...]
    """
    if not _HAS_WIN32GUI:
        raise ImportError("pywin32 is required.")

    results = []

    def _enum(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        if pid:
            try:
                _, wpid = win32process.GetWindowThreadProcessId(hwnd)
                if wpid != pid:
                    return
            except Exception:
                return
        title = win32gui.GetWindowText(hwnd)
        if not title.strip():
            return
        class_name = win32gui.GetClassName(hwnd)

        controls = []
        try:
            app = Application(backend="uia").connect(handle=hwnd)
            dlg = app.window(handle=hwnd)
            for child in dlg.descendants():
                try:
                    controls.append({
                        "type": child.element_info.control_type,
                        "text": child.window_text(),
                        "auto_id": child.element_info.automation_id,
                        "class": child.element_info.class_name,
                        "rect": str(child.rectangle()),
                    })
                except Exception:
                    pass
        except Exception:
            pass

        results.append({
            "hwnd": hwnd,
            "title": title,
            "class_name": class_name,
            "controls": controls,
        })

    try:
        win32gui.EnumWindows(_enum, None)
    except Exception:
        pass
    return results


def print_dialog_snapshot(pid: Optional[int] = None) -> None:
    """Pretty-print all visible dialogs for debugging."""
    snaps = snapshot_dialogs(pid)
    if not snaps:
        print("No visible dialogs found.")
        return
    for s in snaps:
        print(f"\n{'='*70}")
        print(f"  HWND:  {s['hwnd']}")
        print(f"  Title: {s['title']}")
        print(f"  Class: {s['class_name']}")
        print(f"  Controls ({len(s['controls'])}):")
        for c in s['controls']:
            print(f"    [{c['type']:20s}] text={c['text']!r:30s}  auto_id={c['auto_id']!r}")
        print(f"{'='*70}")


# ---------------------------------------------------------------------------
# Utility: screenshot a dialog window (for image-based matching / debug)
# ---------------------------------------------------------------------------

def screenshot_dialog(hwnd: int, output_path: str) -> Optional[str]:
    """
    Capture a screenshot of a specific dialog window and save it as PNG.
    Returns the path on success, None on failure.
    """
    try:
        from PIL import ImageGrab
    except ImportError:
        logger.warning("Pillow required for screenshots: pip install Pillow")
        return None

    try:
        rect = win32gui.GetWindowRect(hwnd)
        img = ImageGrab.grab(bbox=rect)
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        img.save(output_path)
        logger.info("Screenshot saved: %s (hwnd=%s)", output_path, hwnd)
        return output_path
    except Exception as e:
        logger.debug("Screenshot failed for hwnd %s: %s", hwnd, e)
        return None


def screenshot_all_dialogs(pid: Optional[int] = None,
                           output_dir: str = "debug_screenshots") -> List[str]:
    """
    Screenshot every visible dialog for the given process.
    Returns list of saved file paths.
    """
    saved = []
    snaps = snapshot_dialogs(pid)
    for s in snaps:
        safe_title = re.sub(r'[^\w\-]', '_', s['title'])[:40]
        path = os.path.join(output_dir, f"{safe_title}_{s['hwnd']}.png")
        result = screenshot_dialog(s['hwnd'], path)
        if result:
            saved.append(result)
    return saved


def generate_popup_rule_snippet(hwnd: int) -> str:
    """
    Inspect a live dialog and generate a copy-paste-ready popup_rule
    config snippet (YAML + Python).  Covers both identifiable and
    unidentifiable controls with appropriate fallback strategies.
    """
    if not _HAS_WIN32GUI:
        return "# pywin32 required"

    title = win32gui.GetWindowText(hwnd)
    class_name = win32gui.GetClassName(hwnd)

    controls = []
    try:
        app = Application(backend="uia").connect(handle=hwnd)
        dlg = app.window(handle=hwnd)
        for child in dlg.descendants():
            try:
                ctype = child.element_info.control_type
                ctext = child.window_text()
                auto_id = child.element_info.automation_id
                rect = child.rectangle()
                dlg_rect = dlg.rectangle()
                x_off = rect.left - dlg_rect.left + (rect.width() // 2)
                y_off = rect.top - dlg_rect.top + (rect.height() // 2)
                controls.append({
                    "type": ctype, "text": ctext, "auto_id": auto_id,
                    "x_offset": x_off, "y_offset": y_off,
                    "width": rect.width(), "height": rect.height(),
                })
            except Exception:
                pass
    except Exception:
        pass

    lines = [
        f"# ── Dialog: {title!r}  class={class_name}  hwnd={hwnd} ──",
        f"#",
        f"# YAML popup rule (add to your config's popup_rules section):",
        f"#   - rule_type: click_button",
        f"#     title_pattern: \"{re.escape(title)}\"",
    ]

    buttons = [c for c in controls if c["type"] == "Button"]
    edits = [c for c in controls if c["type"] == "Edit"]

    if buttons:
        identifiable = [b for b in buttons if b["text"].strip()]
        unidentifiable = [b for b in buttons if not b["text"].strip()]

        if identifiable:
            lines.append(f"#     button: \"{identifiable[0]['text']}\"")
            lines.append(f"#     name: handle_{re.sub(r'[^a-z0-9]', '_', title.lower())[:30]}")

        if unidentifiable:
            lines.append(f"#")
            lines.append(f"# WARNING: {len(unidentifiable)} button(s) have NO text — use coordinate fallback:")
            for b in unidentifiable:
                lines.append(f"#   - rule_type: click_at")
                lines.append(f"#     title_pattern: \"{re.escape(title)}\"")
                lines.append(f"#     x_offset: {b['x_offset']}")
                lines.append(f"#     y_offset: {b['y_offset']}")
                lines.append(f"#     name: click_at_{b['x_offset']}_{b['y_offset']}")
    else:
        lines.append(f"#")
        lines.append(f"# NO identifiable buttons found. Use coordinate or SEND_KEYS fallback.")
        lines.append(f"# Tip: press Enter = {{ENTER}}, Tab = {{TAB}}, Esc = {{ESC}}")

    if edits:
        lines.append(f"#")
        lines.append(f"# Form fields ({len(edits)}):")
        for i, e in enumerate(edits):
            label = e["text"] or e["auto_id"] or f"field_index_{i}"
            lines.append(f"#   field_values: \"{label}=YOUR_VALUE\"")

    lines.append(f"#")
    lines.append(f"# All controls with coordinates (for CLICK_AT fallback):")
    for c in controls:
        tag = ""
        if not c["text"].strip() and c["type"] in ("Button", "Edit", "ComboBox", "CheckBox"):
            tag = "  ← NO TEXT, use CLICK_AT"
        lines.append(f"#   [{c['type']:16s}] x={c['x_offset']:4d} y={c['y_offset']:4d}  "
                      f"text={c['text']!r:25s} auto_id={c['auto_id']!r}{tag}")

    return "\n".join(lines)
