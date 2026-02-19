# Learning Materials — Excel Automation Framework

Step-by-step tutorials for automating `.xlsb` and `.xlsm` business
applications. No Python coding experience required.

---

## Tutorials (read in order)

| # | Guide | What You'll Learn |
|---|---|---|
| 01 | [Getting Started](01_getting_started.md) | Install, first run, create your first config |
| 02 | [Keyword Reference](02_keyword_reference.md) | Every keyword with parameters and examples |
| 03 | [XLSB/XLSM Basics](03_xlsb_xlsm_basics.md) | COM mode, opening binary files, running VBA macros |
| 04 | [Popup Handling](04_popup_handling.md) | Security dialogs, VB forms, coordinate/image fallbacks |
| 05 | [Recording & Replay](05_recording_and_replay.md) | Record manual actions, edit config, replay forever |
| 06 | [Business Scenarios](06_business_scenarios.md) | 7 real-world automation examples with full configs |
| 07 | [Troubleshooting](07_troubleshooting.md) | Common errors, COM issues, popup problems, fixes |

---

## Sample Configs (ready to run)

Each config in `sample_configs/` is a working example you can customize:

| Config | Description |
|---|---|
| [01_hello_world.yaml](sample_configs/01_hello_world.yaml) | Create an Excel file with headers, data, formulas |
| [02_xlsb_read_write.yaml](sample_configs/02_xlsb_read_write.yaml) | Open a `.xlsb`, read cells, write data |
| [03_run_macro.yaml](sample_configs/03_run_macro.yaml) | Open `.xlsm`, execute VBA macro, check results |
| [04_popup_handling.yaml](sample_configs/04_popup_handling.yaml) | Every popup type and fallback strategy |
| [05_monthly_report.yaml](sample_configs/05_monthly_report.yaml) | Monthly report generation workflow |
| [06_data_consolidation.yaml](sample_configs/06_data_consolidation.yaml) | Merge regional `.xlsb` files into one report |
| [07_complex_vb_forms.yaml](sample_configs/07_complex_vb_forms.yaml) | Handle unidentifiable VB forms with fallbacks |

Run any sample:
```
python run_keywords.py learning/sample_configs/01_hello_world.yaml
```

---

## Quick Reference

### Three Ways to Automate

| Method | Best For | Command |
|---|---|---|
| **Keyword Config** | Repeatable workflows | `python run_keywords.py config.yaml` |
| **Record & Replay** | Discovering steps | `python run_keywords.py --record output.yaml` |
| **Interactive Menu** | One-off tasks | `python main.py` |

### Essential Commands

```bash
# Run a config
python run_keywords.py my_config.yaml

# Record your actions
python run_keywords.py --record recording.yaml --file data.xlsb

# See all keywords
python run_keywords.py --keywords

# Inspect popup dialogs
python run_keywords.py --inspect --excel --screenshot

# Generate template configs
python run_keywords.py --create-template
```

### Popup Handling Cheat Sheet

| Popup Type | Rule | Fallback |
|---|---|---|
| Security warning | `security_ok` | `POPUP_CLICK "OK"` |
| Protected View | `enable_editing` | `POPUP_CLICK "Enable Editing"` |
| Update Links | `update_links` | `POPUP_CLICK "Don't Update"` |
| Read-Only | `readonly_edit` | `POPUP_CLICK "Edit"` |
| Save prompt | `save_prompt` | `POPUP_CLICK "Save"` |
| Custom VB form | `form_fill` | `POPUP_FILL field value` |
| No-text button | `click_at` | `CLICK_AT x y` |
| Owner-drawn control | `image_click` | `IMAGE_CLICK image.png` |
| Unknown dialog | `catch_all` | `POPUP_SEND_KEYS "{ENTER}"` |

### Hotkeys During Recording

| Hotkey | Action |
|---|---|
| **Ctrl+Shift+Q** | Stop recording |
| **Ctrl+Shift+D** | Snapshot dialogs (debug unidentifiable popups) |
