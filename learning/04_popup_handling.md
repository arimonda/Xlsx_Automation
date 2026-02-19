# 04 - Popup Handling Deep Dive

Business Excel files (`.xlsb`, `.xlsm`) generate many types of popups:
security warnings, update prompts, VB forms, password dialogs, and more.

This guide explains every popup handling strategy and what to do when
a popup can't be identified automatically.

---

## How Popup Handling Works

When you open a file with COM mode, the framework:

1. Starts a **PopupHandler** background thread
2. The thread polls every 0.5 seconds for visible dialog windows
3. Each dialog is matched against your **popup_rules** (in order of priority)
4. When matched, the rule's **actions** are executed (click, fill, select, etc.)

```
  ┌─────────────┐     ┌──────────────┐     ┌──────────────┐
  │ Excel opens  │ ──► │ Popup appears│ ──► │ Rule matched │ ──► Action
  │ .xlsb file   │     │ "Security"   │     │ security_ok  │     click OK
  └─────────────┘     └──────────────┘     └──────────────┘
```

---

## The 6 Types of Popups

### Type 1: Security Warnings

> "Macros have been disabled" / "Enable Content"

```yaml
popup_rules:
  - rule_type: security_ok
    name: handle_security
```

Matches any dialog containing words like "security", "macro", "enable",
"protected", "trust", "blocked" and clicks OK/Yes/Enable Content.

### Type 2: Protected View / Enable Editing

> "This file was opened from a network location"

```yaml
popup_rules:
  - rule_type: enable_editing
    name: handle_protected_view
```

### Type 3: Update Links

> "This workbook contains links to other data sources"

```yaml
popup_rules:
  - rule_type: update_links
    button: "Don't Update"
    name: skip_links
```

### Type 4: Read-Only Prompts

> "This file is locked for editing by another user"

```yaml
popup_rules:
  - rule_type: readonly_edit
    name: handle_readonly
```

Clicks Edit, then Yes, then OK (trying each in order).

### Type 5: Save Prompts

> "Do you want to save changes?"

```yaml
popup_rules:
  - rule_type: save_prompt
    button: "Don't Save"
    name: handle_save_prompt
```

### Type 6: Custom VB Forms (UserForms)

These are the tricky ones. A VBA developer built a custom dialog
with text fields, dropdowns, checkboxes, and buttons.

```yaml
popup_rules:
  - rule_type: form_fill
    title_pattern: "Data Entry Form"
    field_values: "Employee ID=EMP001; Department=Finance; Amount=50000"
    button: "Submit"
    name: fill_data_entry
```

---

## Writing Popup Rules in Your Config

### YAML Format

```yaml
popup_rules:
  - rule_type: security_ok
    name: handle_security

  - rule_type: click_button
    title_pattern: "Confirmation"
    button: "Proceed"
    name: click_proceed

  - rule_type: form_fill
    title_pattern: "Login"
    field_values: "Username=admin; Password=secret123"
    button: "OK"
    name: auto_login

  - rule_type: catch_all
    name: handle_anything_else
```

### Excel Config Format

In the `popup_rules` sheet of your `.xlsx` config:

| rule_type | title_pattern | match_text | button | field_values | name |
|---|---|---|---|---|---|
| security_ok | | | | | handle_security |
| click_button | Confirmation | | Proceed | | click_proceed |
| form_fill | Login | | OK | Username=admin; Password=secret123 | auto_login |
| catch_all | | | | | handle_anything |

---

## Rule Priority

Rules are checked in this order (lower number = higher priority):

| Priority | Rule Type | Description |
|---|---|---|
| 40 | enable_editing | Protected View bar |
| 42 | readonly_edit | Read-Only prompts |
| 45 | update_links | Link update dialogs |
| 50 | security_ok | Security/macro warnings |
| 60 | save_prompt | Save changes prompts |
| 70 | form_fill | Custom form filling |
| 80 | click_button | Generic button clicks |
| 999 | catch_all | Last resort: click OK/Yes/Close |

The `catch_all` rule runs last and tries OK, Yes, Close, then
force-closes the window.

---

## When Popups Can't Be Identified

This happens with:
- Custom VB UserForms with **owner-drawn controls** (no readable text)
- **ActiveX buttons** with blank Window text
- Non-standard dialog classes
- Third-party add-in dialogs

### The 4-Layer Fallback System

The recorder and handler try these strategies in order:

| Layer | Strategy | How It Works |
|---|---|---|
| 1 | **Text-based** | Read button/field text via Windows API |
| 2 | **UIA probe** | Use UI Automation for richer metadata |
| 3 | **Coordinate click** | Click at (x,y) offset from dialog corner |
| 4 | **Image matching** | Match a screenshot snippet of the control |

### Strategy 3: Coordinate Click (CLICK_AT)

When the recorder can't read a button's text, it records `CLICK_AT`
with the mouse position relative to the dialog window:

```yaml
# In the recorded config, you'll see:
- keyword: CLICK_AT
  params: ["150", "85", "Custom Dialog"]
  description: "Coordinate click at (150,85)"
```

Or as a popup_rule for automatic handling:

```yaml
popup_rules:
  - rule_type: click_at
    title_pattern: "VB Form Title"
    x_offset: 150
    y_offset: 85
    name: click_vb_ok_button
```

**How to find coordinates:**

1. During recording, press **Ctrl+Shift+D** — dumps all controls with coordinates
2. Or run the inspector: `python run_keywords.py --inspect --excel --screenshot`
3. Look at the output for lines like:

```
  [Button          ]  x= 150  y=  85  w= 80  h= 25  text=''  auto_id=''  < UNIDENTIFIABLE
```

### Strategy 4: Image Click (IMAGE_CLICK)

Take a screenshot of the button you want to click, then use it as a reference:

```yaml
# Step 1: Save a screenshot during debugging
- keyword: SCREENSHOT
  params: ["debug_screenshots"]

# Step 2: Crop the button image from the screenshot
# Save as "ok_button.png"

# Step 3: Use it in your config
- keyword: IMAGE_CLICK
  params: ["debug_screenshots/ok_button.png", "Custom Dialog"]
```

Or as a popup_rule:

```yaml
popup_rules:
  - rule_type: image_click
    title_pattern: "Custom Dialog"
    image_path: "debug_screenshots/ok_button.png"
    name: click_by_image
```

Requires Pillow (`pip install Pillow`). OpenCV optional for better matching.

### Last Resort: SEND_KEYS

When nothing else works, send raw keystrokes:

```yaml
# Press Enter (usually clicks the focused/default button)
- keyword: POPUP_SEND_KEYS
  params: ["{ENTER}"]

# Tab through fields, type, and submit
- keyword: POPUP_SEND_KEYS
  params: ["{TAB}admin{TAB}password{ENTER}"]

# Press Escape to close
- keyword: POPUP_SEND_KEYS
  params: ["{ESC}"]

# Alt+key shortcuts (Alt+Y for Yes, Alt+N for No)
- keyword: POPUP_SEND_KEYS
  params: ["%y"]
```

Key codes:
| Code | Key |
|---|---|
| `{ENTER}` | Enter |
| `{TAB}` | Tab |
| `{ESC}` | Escape |
| `{DELETE}` | Delete |
| `{BACKSPACE}` | Backspace |
| `%` | Alt modifier |
| `^` | Ctrl modifier |
| `+` | Shift modifier |
| `{F1}` - `{F12}` | Function keys |

---

## Debugging Unidentifiable Popups

### Method 1: Ctrl+Shift+D During Recording

While the recorder is running and a popup is visible:

1. Press **Ctrl+Shift+D**
2. The console prints every control with its type, text, coordinates
3. Screenshots are saved to `debug_screenshots/`
4. Ready-to-paste YAML rules are generated

### Method 2: The Inspector Tool

```bash
python run_keywords.py --inspect --excel --screenshot
```

Or with continuous monitoring:

```bash
python run_keywords.py --inspect --excel --watch
```

This will:
- Attach to your running Excel instance
- List every visible dialog
- Flag unidentifiable controls with coordinate suggestions
- Save screenshots for IMAGE_CLICK authoring
- Generate YAML popup rule snippets

### Method 3: INSPECT_POPUP Keyword

Add this step in your config to dump dialog info during execution:

```yaml
- keyword: OPEN_FILE
  params: ["problem_file.xlsb", "true", "true"]

- keyword: WAIT
  params: ["3"]
  description: "Wait for popups to appear"

- keyword: INSPECT_POPUP
  description: "Dump all visible dialogs to the log"

- keyword: SCREENSHOT
  params: ["debug_output"]
  description: "Save screenshots"
```

---

## Complete Example: Handling Every Popup Type

```yaml
settings:
  log_file: reports/popup_debug.txt
  report_file: reports/popup_report.xlsx
  stop_on_failure: "false"

popup_rules:
  # Automatic handlers (background thread)
  - rule_type: security_ok
    name: security

  - rule_type: enable_editing
    name: protected_view

  - rule_type: update_links
    button: "Don't Update"
    name: links

  - rule_type: readonly_edit
    name: readonly

  - rule_type: form_fill
    title_pattern: "Login"
    field_values: "User=admin; Pass=secret"
    button: "OK"
    name: auto_login

  # Coordinate fallback for a known VB form
  - rule_type: click_at
    title_pattern: "CustomForm"
    x_offset: 200
    y_offset: 150
    name: vb_form_ok

  - rule_type: catch_all
    name: fallback

steps:
  - keyword: OPEN_FILE
    params: ["business_app.xlsb", "true", "true"]

  - keyword: WAIT
    params: ["5"]
    description: "Let all popups appear and get handled"

  - keyword: RUN_MACRO
    params: ["ProcessQuarter", "Q4"]

  - keyword: WAIT
    params: ["10"]
    description: "Macro runs, more popups may appear"

  - keyword: SAVE_FILE
  - keyword: CLOSE_FILE
```

---

## Next

- [05 - Recording & Replay](05_recording_and_replay.md) — Let the recorder discover popups
- [06 - Business Scenarios](06_business_scenarios.md) — Real-world patterns
