# Excel Automation Framework

A professional Python framework for automating Excel business applications.
Supports `.xlsx`, `.xls`, `.xlsb`, and `.xlsm` files with keyword-driven
configs, COM popup handling, and record-and-replay.

---

## Features

| Feature | Description |
|---|---|
| **Keyword-Driven** | Automate Excel with config files — no coding needed |
| **Record & Replay** | Record manual actions, replay them unattended |
| **XLSB/XLSM Support** | Full COM automation for binary and macro-enabled workbooks |
| **Popup Handling** | Auto-click security dialogs, fill VB forms, handle decisions |
| **Fallback Strategies** | Coordinate clicks, image matching, SendKeys for unidentifiable controls |
| **Bulk Operations** | Merge, split, convert, find-replace across files |
| **Report Generation** | Create formatted reports with styling and formulas |

---

## Project Structure

```
Xlsx_Automation/
├── main.py                          # Interactive CLI menu
├── run_keywords.py                  # Keyword runner & recorder CLI
├── requirements.txt                 # Python dependencies
│
├── xl_automation/                  # Core library package
│   ├── __init__.py                  # Public API exports
│   ├── core.py                      # ExcelAutomation, BulkOps, Reporter
│   ├── popup_handler.py             # Background popup detection & actions
│   ├── keyword_engine.py            # Keyword config parser & executor
│   ├── recorder.py                  # Excel action recorder
│   └── inspector.py                 # Live dialog inspector
│
├── examples/                         # Example scripts
│   ├── basic_operations.py
│   ├── bulk_operations.py
│   ├── reporting.py
│   ├── popup_handling.py
│   └── quick_start.py
│
├── tools/                            # Utility scripts
│   ├── setup_environment.py         # Install & verify dependencies
│   └── create_template_config.py    # Generate sample config files
│
├── templates/                        # Config file templates
│   ├── sample_config.yaml
│   └── sample_config.xlsx
│
├── learning/                         # Tutorials & sample configs
│   ├── README.md                    # Learning guide index
│   ├── 01_getting_started.md
│   ├── 02_keyword_reference.md
│   ├── 03_xlsb_xlsm_basics.md
│   ├── 04_popup_handling.md
│   ├── 05_recording_and_replay.md
│   ├── 06_business_scenarios.md
│   ├── 07_troubleshooting.md
│   └── sample_configs/              # Ready-to-run YAML configs
│
├── input/                            # Place input files here
├── output/                           # Generated output files
└── reports/                          # Execution reports
```

---

## Quick Start

### 1. Install

```bash
pip install -r requirements.txt
```

Or use the setup tool:

```bash
python tools/setup_environment.py
```

### 2. Run (pick one)

**Interactive menu:**
```bash
python main.py
```

**Keyword config (no coding):**
```bash
python run_keywords.py templates/sample_config.yaml
```

**Record & replay:**
```bash
python run_keywords.py --record my_recording.yaml --file data.xlsb
# Do your work in Excel, press Ctrl+Shift+Q to stop
python run_keywords.py my_recording.yaml
```

### 3. Import in Python

```python
from xl_automation import ExcelAutomation

excel = ExcelAutomation("data.xlsx")
excel.load_workbook()
excel.select_sheet(sheet_index=0)
excel.write_data(1, 1, "Hello")
excel.save_workbook()
```

---

## Command Reference

```bash
python run_keywords.py <config>           # Run a YAML or Excel config
python run_keywords.py --record <output>  # Record Excel actions
python run_keywords.py --inspect --excel  # Inspect popup dialogs
python run_keywords.py --keywords         # Print all keywords
python run_keywords.py --create-template  # Generate sample configs
python run_keywords.py --help             # Full help
```

---

## Supported Keywords (35)

| Category | Keywords |
|---|---|
| **File** | `OPEN_FILE`, `SAVE_FILE`, `CLOSE_FILE`, `CONVERT_FILE` |
| **Sheet** | `SELECT_SHEET`, `CREATE_SHEET`, `DELETE_SHEET`, `LIST_SHEETS` |
| **Cell** | `READ_CELL`, `WRITE_CELL`, `READ_RANGE`, `WRITE_ROW`, `WRITE_COLUMN` |
| **Formula/Style** | `ADD_FORMULA`, `STYLE_CELL`, `AUTO_SIZE` |
| **Bulk** | `MERGE_FILES`, `SPLIT_FILE`, `FIND_REPLACE`, `TO_CSV` |
| **Popup** | `POPUP_CLICK`, `POPUP_FILL`, `POPUP_SELECT`, `POPUP_CHECK`, `POPUP_UNCHECK`, `POPUP_SEND_KEYS` |
| **Fallback** | `CLICK_AT`, `IMAGE_CLICK`, `WAIT_POPUP`, `SCREENSHOT`, `INSPECT_POPUP` |
| **Control** | `SET_VARIABLE`, `LOG`, `WAIT`, `RUN_MACRO`, `GENERATE_REPORT` |

---

## File Format Support

| Format | Read | Write | COM | Macros | Popups |
|---|---|---|---|---|---|
| `.xlsx` | openpyxl | openpyxl | Optional | No | If COM |
| `.xls` | xlrd | xlwt | No | No | No |
| `.xlsb` | pyxlsb | **COM** | **Required** | Yes | Yes |
| `.xlsm` | openpyxl | **COM** | **Required** | Yes | Yes |

---

## Learning Materials

See the [`learning/`](learning/README.md) folder for step-by-step tutorials:

1. **Getting Started** — Install, first run, create your first config
2. **Keyword Reference** — Every keyword with parameters and examples
3. **XLSB/XLSM Basics** — COM mode, macros, protected workbooks
4. **Popup Handling** — Security dialogs, VB forms, coordinate/image fallbacks
5. **Recording & Replay** — Record manual actions, edit config, replay
6. **Business Scenarios** — 7 real-world automation examples
7. **Troubleshooting** — Common errors and solutions

---

## Documentation

See the [`doc/`](doc/) folder:

| Document | Audience | Description |
|---|---|---|
| [USER_GUIDE.md](doc/USER_GUIDE.md) | End users | Step-by-step guide for common tasks |
| [USER_MANUAL.md](doc/USER_MANUAL.md) | All users | Complete reference for every feature |
| [TROUBLESHOOTING.md](doc/TROUBLESHOOTING.md) | All users | Symptom-based error diagnosis and fixes |
| [ARCHITECTURE.md](doc/ARCHITECTURE.md) | Developers | System design, diagrams, module dependencies |
| [API_REFERENCE.md](doc/API_REFERENCE.md) | Developers | Full API for every class, method, and function |

---

## Requirements

- Python 3.8+
- Windows 10/11 (for COM automation)
- Microsoft Excel (for `.xlsb`/`.xlsm` and popup handling)

## License

Open source — available for educational and commercial use.
