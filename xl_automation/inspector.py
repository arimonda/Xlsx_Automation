"""
Interactive Popup / Dialog Inspector
====================================
Helps you debug unidentifiable popups and generate config rules.

When the recorder shows CLICK_AT (coordinate fallback) instead of
POPUP_CLICK, it means the control couldn't be identified by text.
Use this tool to inspect the dialog, get coordinates, screenshot
controls, and generate ready-to-paste popup rule snippets.

Usage:
    python inspect_popup.py                     Inspect all visible dialogs
    python inspect_popup.py --pid 12345         Inspect dialogs for a specific PID
    python inspect_popup.py --watch             Continuously watch for new dialogs
    python inspect_popup.py --excel             Attach to running Excel instance
    python inspect_popup.py --screenshot        Also save screenshots

    python run_keywords.py --inspect            (shortcut)
"""

import os
import sys
import time
import re
from typing import List, Optional, Dict, Any

try:
    import win32gui
    import win32process
    import win32com.client
    _HAS_WIN32 = True
except ImportError:
    _HAS_WIN32 = False

try:
    from pywinauto import Application
    _HAS_PYWINAUTO = True
except ImportError:
    _HAS_PYWINAUTO = False


def find_excel_pid() -> Optional[int]:
    """Find the PID of a running Excel process."""
    if not _HAS_WIN32:
        return None
    try:
        app = win32com.client.GetActiveObject("Excel.Application")
        hwnd = app.Hwnd
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        return pid
    except Exception:
        pass
    return None


def find_all_dialogs(pid: Optional[int] = None) -> List[Dict[str, Any]]:
    """Find all visible dialog windows, optionally filtered by PID."""
    if not _HAS_WIN32:
        print("ERROR: pywin32 required. pip install pywin32")
        return []

    results = []

    def _enum(hwnd, _):
        if not win32gui.IsWindowVisible(hwnd):
            return
        title = win32gui.GetWindowText(hwnd)
        if not title.strip():
            return

        if pid:
            try:
                _, wpid = win32process.GetWindowThreadProcessId(hwnd)
                if wpid != pid:
                    return
            except Exception:
                return

        class_name = win32gui.GetClassName(hwnd)
        rect = win32gui.GetWindowRect(hwnd)

        controls = []
        if _HAS_PYWINAUTO:
            try:
                app = Application(backend="uia").connect(handle=hwnd)
                dlg = app.window(handle=hwnd)
                dlg_rect = dlg.rectangle()
                for child in dlg.descendants():
                    try:
                        ctype = child.element_info.control_type
                        ctext = child.window_text()
                        auto_id = child.element_info.automation_id
                        cclass = child.element_info.class_name
                        crect = child.rectangle()
                        x_off = crect.left - dlg_rect.left + (crect.width() // 2)
                        y_off = crect.top - dlg_rect.top + (crect.height() // 2)
                        controls.append({
                            "type": ctype,
                            "text": ctext,
                            "auto_id": auto_id,
                            "class": cclass,
                            "x_offset": x_off,
                            "y_offset": y_off,
                            "width": crect.width(),
                            "height": crect.height(),
                        })
                    except Exception:
                        pass
            except Exception:
                pass

        results.append({
            "hwnd": hwnd,
            "title": title,
            "class_name": class_name,
            "rect": rect,
            "controls": controls,
        })

    try:
        win32gui.EnumWindows(_enum, None)
    except Exception:
        pass
    return results


def print_dialog_details(dialog: dict) -> None:
    """Print detailed info about a single dialog."""
    print(f"\n{'='*72}")
    print(f"  HWND:   {dialog['hwnd']}")
    print(f"  Title:  {dialog['title']}")
    print(f"  Class:  {dialog['class_name']}")
    print(f"  Rect:   {dialog['rect']}")
    print(f"  Controls ({len(dialog['controls'])}):")
    print(f"  {'─'*68}")

    for c in dialog["controls"]:
        identifiable = bool(c["text"].strip()) or bool(c["auto_id"].strip())
        tag = ""
        if not identifiable and c["type"] in ("Button", "Edit", "ComboBox", "CheckBox"):
            tag = "  ◄ UNIDENTIFIABLE — use CLICK_AT"

        print(f"    [{c['type']:16s}]  "
              f"x={c['x_offset']:4d}  y={c['y_offset']:4d}  "
              f"w={c['width']:3d}  h={c['height']:3d}  "
              f"text={c['text']!r:25s}  auto_id={c['auto_id']!r}{tag}")

    print(f"  {'─'*68}")


def generate_yaml_rules(dialog: dict) -> str:
    """Generate YAML popup_rules snippet for a dialog."""
    title = dialog["title"]
    controls = dialog["controls"]

    lines = [
        f"# Rules for dialog: {title!r}",
        f"# Class: {dialog['class_name']}",
        "",
    ]

    buttons = [c for c in controls if c["type"] == "Button"]
    edits = [c for c in controls if c["type"] == "Edit"]
    combos = [c for c in controls if c["type"] == "ComboBox"]
    checks = [c for c in controls if c["type"] == "CheckBox"]

    identifiable_buttons = [b for b in buttons if b["text"].strip()]
    unidentifiable_buttons = [b for b in buttons if not b["text"].strip()]

    safe_title = re.escape(title)

    # Identifiable button rules
    for btn in identifiable_buttons:
        lines.append(f"  - rule_type: click_button")
        lines.append(f"    title_pattern: \"{safe_title}\"")
        lines.append(f"    button: \"{btn['text']}\"")
        lines.append(f"    name: click_{re.sub(r'[^a-z0-9]', '_', btn['text'].lower())[:20]}")
        lines.append("")

    # Coordinate fallback rules for unidentifiable buttons
    for btn in unidentifiable_buttons:
        lines.append(f"  # Unidentifiable button — coordinate fallback")
        lines.append(f"  - rule_type: click_at")
        lines.append(f"    title_pattern: \"{safe_title}\"")
        lines.append(f"    x_offset: {btn['x_offset']}")
        lines.append(f"    y_offset: {btn['y_offset']}")
        lines.append(f"    name: click_at_{btn['x_offset']}_{btn['y_offset']}")
        lines.append("")

    # Form field rules
    if edits:
        field_pairs = []
        for e in edits:
            label = e["text"] or e["auto_id"] or f"field_index_0"
            field_pairs.append(f"{label}=YOUR_VALUE")
        lines.append(f"  # Form fill rule")
        lines.append(f"  - rule_type: form_fill")
        lines.append(f"    title_pattern: \"{safe_title}\"")
        lines.append(f"    field_values: \"{'; '.join(field_pairs)}\"")
        lines.append(f"    button: OK")
        lines.append(f"    name: fill_{re.sub(r'[^a-z0-9]', '_', title.lower())[:20]}")
        lines.append("")

    # SendKeys fallback note
    if not identifiable_buttons and not unidentifiable_buttons:
        lines.append(f"  # No buttons found — use SEND_KEYS fallback")
        lines.append(f"  # In the steps section:")
        lines.append(f"  #   - keyword: POPUP_SEND_KEYS")
        lines.append(f"  #     params: [\"{{ENTER}}\"]")
        lines.append("")

    # Keyword steps for unidentifiable controls
    if unidentifiable_buttons:
        lines.append(f"# -- Or use these as keyword steps instead of popup rules --")
        for btn in unidentifiable_buttons:
            lines.append(f"  - keyword: CLICK_AT")
            lines.append(f"    params: [\"{btn['x_offset']}\", \"{btn['y_offset']}\", \"{safe_title}\"]")
            lines.append(f"    description: \"Click unidentified button at ({btn['x_offset']},{btn['y_offset']})\"")
            lines.append("")

    return "\n".join(lines)


def take_screenshot(dialog: dict, output_dir: str = "debug_screenshots") -> Optional[str]:
    """Screenshot a dialog window."""
    try:
        from PIL import ImageGrab
    except ImportError:
        print("  (Pillow not installed — skipping screenshot)")
        return None

    try:
        rect = dialog["rect"]
        img = ImageGrab.grab(bbox=rect)
        safe_title = re.sub(r'[^\w\-]', '_', dialog['title'])[:40]
        os.makedirs(output_dir, exist_ok=True)
        path = os.path.join(output_dir, f"{safe_title}_{dialog['hwnd']}.png")
        img.save(path)
        print(f"  Screenshot: {path}")
        return path
    except Exception as e:
        print(f"  Screenshot error: {e}")
        return None


def run_inspector(pid: Optional[int] = None, do_screenshot: bool = False,
                  watch: bool = False) -> None:
    """Main inspector logic."""
    print()
    print("=" * 72)
    print("  POPUP / DIALOG INSPECTOR")
    if pid:
        print(f"  Filtering by PID: {pid}")
    print("=" * 72)

    seen_hwnds = set()
    iteration = 0

    while True:
        iteration += 1
        dialogs = find_all_dialogs(pid)

        new_dialogs = [d for d in dialogs if d["hwnd"] not in seen_hwnds]
        for d in dialogs:
            seen_hwnds.add(d["hwnd"])

        display = new_dialogs if watch and iteration > 1 else dialogs

        if not display:
            if not watch:
                print("\n  No visible dialogs found.")
                if not pid:
                    print("  Tip: Open an Excel file with popups, then run again.")
                    print("       Or use --excel to auto-attach to running Excel.")
                break
        else:
            for d in display:
                print_dialog_details(d)

                if do_screenshot:
                    take_screenshot(d)

                yaml_rules = generate_yaml_rules(d)
                print(f"\n  Generated YAML popup_rules:")
                print(f"  {'─'*60}")
                for line in yaml_rules.split("\n"):
                    print(f"  {line}")
                print(f"  {'─'*60}")

        if not watch:
            break

        print(f"\n  Watching for new dialogs... (Ctrl+C to stop)")
        try:
            time.sleep(1.5)
        except KeyboardInterrupt:
            print("\n  Stopped watching.")
            break

    print()


def main():
    pid = None
    do_screenshot = "--screenshot" in sys.argv or "-s" in sys.argv
    watch = "--watch" in sys.argv or "-w" in sys.argv

    if "--pid" in sys.argv:
        idx = sys.argv.index("--pid")
        if idx + 1 < len(sys.argv):
            pid = int(sys.argv[idx + 1])

    if "--excel" in sys.argv or "-e" in sys.argv:
        pid = find_excel_pid()
        if pid:
            print(f"  Found Excel process: PID {pid}")
        else:
            print("  No running Excel instance found.")

    if "--help" in sys.argv or "-h" in sys.argv:
        print(__doc__)
        return

    run_inspector(pid=pid, do_screenshot=do_screenshot, watch=watch)


if __name__ == "__main__":
    main()
