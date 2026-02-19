"""
Security Audit — keyword_engine.py (playback)
===============================================
Scans the keyword engine for EDR/AV-flagged patterns that would be
detected as security threats in VDI/VM/RDP environments.

Usage:
    python audit/security_audit_engine.py

Expected result: OVERALL: PASS (0 critical, 0 warnings)
"""

import os
import re
import sys

TARGET = os.path.join(os.path.dirname(__file__), "..", "xl_automation", "keyword_engine.py")

def run_audit():
    src = open(TARGET, encoding="utf-8").read()
    lines = src.splitlines()

    ISSUES = []
    WARNINGS = []

    def is_code_line(line):
        s = line.strip()
        if not s or s.startswith("#") or s.startswith('"""') or s.startswith("'''"):
            return False
        if s.startswith('"') and (s.endswith('",') or s.endswith('"')):
            return False
        return True

    def scan(pat):
        hits = []
        for i, line in enumerate(lines, 1):
            if re.search(pat, line) and is_code_line(line):
                hits.append((i, line.strip()))
        return hits

    print("=" * 80)
    print("  SECURITY AUDIT — xl_automation/keyword_engine.py (playback)")
    print("  Target: VDI / VM / RDP / Citrix / EDR-safe")
    print("=" * 80)

    # Critical patterns
    critical_patterns = [
        (r'SetWindowsHookEx', "Global hooks"),
        (r'GetAsyncKeyState\((?!.*VK_LBUTTON)', "Keyboard key polling"),
        (r'GetKeyboardState', "Keyboard state"),
        (r'RegisterRawInputDevices', "Raw input"),
        (r'import pynput|from pynput', "pynput import"),
        (r'import (socket|urllib\.request|requests|http\.client)', "Network import"),
        (r'base64\.b64decode|eval\(|exec\(', "Dynamic code execution"),
        (r'OpenProcess|WriteProcessMemory|CreateRemoteThread', "Process injection"),
        (r'winreg|RegOpenKey|RegSetValue', "Registry access"),
        (r'\\CurrentVersion\\Run|autostart', "Persistence mechanism"),
    ]

    for pat, label in critical_patterns:
        for ln, code in scan(pat):
            ISSUES.append(f"  [{label}] L{ln}: {code}")

    # Warning patterns
    warning_patterns = [
        (r'ctypes\.windll\.user32\.mouse_event', "mouse_event via ctypes"),
        (r'ctypes\.windll\.user32\.SetCursorPos', "SetCursorPos via ctypes"),
        (r'PostMessage\(', "PostMessage"),
        (r'\.SendMessage\(', "SendMessage"),
        (r'WM_KEYDOWN|WM_KEYUP|WM_CHAR', "Keystroke injection message"),
        (r'WM_CLOSE', "Window close message"),
        (r'WM_MOUSEWHEEL|WM_MOUSEHWHEEL', "Mouse wheel message"),
        (r'SendInput\(', "SendInput"),
        (r'keybd_event\(', "keybd_event"),
        (r'WM_LBUTTONDOWN|WM_LBUTTONUP', "Mouse injection message"),
    ]

    for pat, label in warning_patterns:
        for ln, code in scan(pat):
            WARNINGS.append(f"  [{label}] L{ln}: {code}")

    # ── REPORT ────────────────────────────────────────────────────────
    print("\n" + "=" * 80)
    print("  AUDIT RESULTS — keyword_engine.py")
    print("=" * 80)

    if ISSUES:
        print(f"\n  CRITICAL: {len(ISSUES)}")
        for i in ISSUES:
            print(f"    [FAIL] {i}")
    else:
        print("\n  CRITICAL: 0 — CLEAN")

    if WARNINGS:
        print(f"\n  WARNINGS: {len(WARNINGS)}")
        for w in WARNINGS:
            print(f"    [WARN] {w}")
    else:
        print("\n  WARNINGS: 0 — CLEAN")

    overall = "PASS" if not ISSUES else "FAIL"
    print(f"\n  OVERALL: {overall}")
    print("=" * 80)
    return 0 if overall == "PASS" else 1


if __name__ == "__main__":
    sys.exit(run_audit())
