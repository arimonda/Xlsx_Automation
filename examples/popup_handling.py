"""
Example: Handling Interactive Popups in .xlsb Files
=====================================================
Shows how to configure rules for every type of popup:
  - Security prompts   → click OK / Enable
  - Form dialogs       → fill fields, then click Submit
  - Decision prompts   → click Edit / Save / Don't Save
  - Catch-all fallback → click OK on anything unexpected

Run this file to see the configuration.  Replace the file path and
field values with your own.
"""

from xl_automation import ExcelAutomation, ExcelCOMAutomation
from xl_automation.popup_handler import (
    PopupHandler,
    PopupRule,
    # Pre-built rule factories
    security_ok_rule,
    enable_editing_rule,
    update_links_rule,
    readonly_edit_rule,
    save_prompt_rule,
    form_fill_rule,
    generic_click_rule,
    catch_all_ok_rule,
    # Action builders
    click_button,
    fill_field,
    select_combo,
    check_box,
    send_keys,
    close_window,
    custom_action,
    # Debugging helper
    print_dialog_snapshot,
)


# ── STEP 1: Define your popup rules ──────────────────────────────────────

popup_rules = [

    # ── Security / Macro popups ───────────────────────────────────────
    # Matches any dialog whose text contains "security", "macro",
    # "enable", "protected", etc.  Clicks OK then Yes then Enable Content.
    security_ok_rule(),

    # ── "Enable Editing" bar (Protected View) ─────────────────────────
    enable_editing_rule(),

    # ── "Update Links?" dialog ────────────────────────────────────────
    # Change to "Update" if you want to refresh external links.
    update_links_rule(choice="Don't Update"),

    # ── "Read-Only" / "Locked for editing" ────────────────────────────
    # Clicks Edit → Yes → OK to get write access.
    readonly_edit_rule(),

    # ── "Do you want to save?" on close ───────────────────────────────
    save_prompt_rule(choice="Don't Save"),

    # ── FORM POPUP: fill fields then submit ───────────────────────────
    # Example: a VBA UserForm titled "Login" with fields User and Password.
    # Replace title and field names with what YOUR xlsb file shows.
    form_fill_rule(
        title_pattern="Login",                       # regex match on dialog title
        field_values={
            "User":     "your_username",             # label → value
            "Password": "your_password",
        },
        submit_button="OK",                          # button to click after filling
        name="login_form",
    ),

    # ── FORM POPUP: another example with dropdown ─────────────────────
    PopupRule(
        match_title="Select Report Period",
        actions=[
            select_combo("Period", "Q1 2026"),       # pick from dropdown
            fill_field("Notes", "Automated run"),     # type into text field
            check_box("Include Summary"),             # tick a checkbox
            click_button("Generate"),                 # submit
        ],
        name="report_period_form",
    ),

    # ── DECISION POPUP: click a specific button ───────────────────────
    # Example: "This file was last saved in an older format..."
    generic_click_rule(
        title_pattern="Compatibility Checker",
        button_text="Continue",
        name="compat_continue",
    ),

    # ── DECISION POPUP: custom logic ──────────────────────────────────
    # When you need full control, use a custom_action with a lambda or
    # function that receives the pywinauto dialog wrapper.
    PopupRule(
        match_title="Confirm Overwrite",
        actions=[
            custom_action(lambda dlg: (
                dlg.child_window(title="Yes", control_type="Button").click_input()
            )),
        ],
        name="overwrite_yes",
    ),

    # ── CATCH-ALL FALLBACK (lowest priority) ──────────────────────────
    # If a dialog pops up that no other rule matches, tries OK/Yes/Close.
    catch_all_ok_rule(),
]


# ── STEP 2: Open the .xlsb file with popup handling ──────────────────────

def main():
    # Replace with your actual file path
    xlsb_path = r"C:\path\to\your\file.xlsb"

    print("Opening .xlsb with popup handling...")
    print(f"  File:  {xlsb_path}")
    print(f"  Rules: {len(popup_rules)}")
    print()

    # --- Option A: through ExcelAutomation (simplest) ---
    excel = ExcelAutomation(
        xlsb_path,
        visible=True,           # set True so you can see popups being handled
        popup_rules=popup_rules,
    )
    excel.load_workbook()
    excel.select_sheet(sheet_index=0)

    # Do your work ...
    value = excel.read_data(1, 1)
    print(f"Cell A1 = {value}")

    # Check what the handler dealt with
    if excel._com and excel._com.popup_handler:
        log = excel._com.popup_handler.handled_log
        print(f"\nPopups handled: {len(log)}")
        for entry in log:
            print(f"  Rule '{entry['rule']}' → title '{entry['title']}'")

    excel.save_workbook()
    excel.close()

    # --- Option B: use ExcelCOMAutomation directly + context manager ---
    # with ExcelCOMAutomation(xlsb_path, visible=True, popup_rules=popup_rules) as com:
    #     com.select_sheet(sheet_index=0)
    #     data = com.read_range(1, 1, 10, 5)
    #     com.run_macro("MyMacro")
    #     com.save_workbook()


# ── STEP 3 (optional): Debug — see what popups exist right now ────────────

def debug_popups():
    """
    Run this while the .xlsb file is open and a popup is visible.
    It prints every dialog window and all its controls (buttons, fields,
    labels, dropdowns) so you know exactly what to target in your rules.
    """
    print("Scanning for visible popup windows...\n")
    print_dialog_snapshot(pid=None)  # pass excel PID to filter


if __name__ == "__main__":
    import sys

    if len(sys.argv) > 1 and sys.argv[1] == "--debug":
        debug_popups()
    else:
        print("=" * 60)
        print("Excel Popup Handling — Configuration Example")
        print("=" * 60)
        print()
        print("This file shows how to configure popup rules.")
        print("Edit the rules and file path above, then run:")
        print()
        print("  python example_popup_handling.py")
        print()
        print("To inspect what popups are currently visible:")
        print()
        print("  python example_popup_handling.py --debug")
        print()
        print("─" * 60)
        print("QUICK REFERENCE — Rule types:")
        print("─" * 60)
        print()
        print("  security_ok_rule()          → click OK/Yes/Enable on security dialogs")
        print("  enable_editing_rule()       → click 'Enable Editing' (Protected View)")
        print("  update_links_rule('Update') → handle 'Update Links?' prompt")
        print("  readonly_edit_rule()        → click Edit on read-only prompts")
        print("  save_prompt_rule('Save')    → handle 'Save changes?' prompt")
        print()
        print("  form_fill_rule(             → fill a form popup")
        print("      title_pattern='Login',")
        print("      field_values={'User': 'admin', 'Pass': 'secret'},")
        print("      submit_button='OK'")
        print("  )")
        print()
        print("  generic_click_rule(         → click one button on a named dialog")
        print("      title_pattern='Confirm',")
        print("      button_text='Yes'")
        print("  )")
        print()
        print("  catch_all_ok_rule()         → fallback: click OK/Yes/Close on anything")
        print()
        print("─" * 60)
        print("ACTION types you can use inside a PopupRule:")
        print("─" * 60)
        print()
        print("  click_button('OK')          → click a button by its text")
        print("  fill_field('Name', 'John')  → type into a text field")
        print("  select_combo('Type', 'A')   → pick from a dropdown")
        print("  check_box('Remember me')    → tick a checkbox")
        print("  uncheck_box('Auto-save')    → untick a checkbox")
        print("  send_keys('{ENTER}')        → send raw keystrokes")
        print("  close_window()              → force close the dialog")
        print("  custom_action(my_func)      → run your own code")
