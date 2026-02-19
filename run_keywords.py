"""
Keyword-Driven Excel Automation Runner
=======================================
Zero Python coding needed.  Just edit a config file and run:

    python run_keywords.py  config.yaml                         single file
    python run_keywords.py  tests/smoke_*.yaml                  glob pattern
    python run_keywords.py  tests/                              entire folder
    python run_keywords.py  tests/ --pattern "regression_*"     filtered folder

Pytest mode (screenshots, video, retry handled by pytest listeners):
    python run_keywords.py  --pytest config.yaml
    python run_keywords.py  --pytest tests/
    python run_keywords.py  --pytest tests/ --xl-retry 2 --xl-video on_failure

Config formats supported:
    .yaml / .yml   — YAML text file   (see templates/sample_config.yaml)
    .xlsx          — Excel spreadsheet (see templates/sample_config.xlsx)
"""

import sys
import os
import glob
import time
from datetime import datetime


CONFIG_EXTENSIONS = (".yaml", ".yml", ".xlsx", ".xls")


def print_banner():
    print()
    print("=" * 62)
    print("  KEYWORD-DRIVEN EXCEL AUTOMATION")
    print("  No coding needed — just edit a config file and run!")
    print("=" * 62)
    print()


def print_usage():
    print_banner()
    print("USAGE:")
    print("  python run_keywords.py  <target>                    Run with engine")
    print("  python run_keywords.py  --pytest <target>           Run with pytest")
    print("  python run_keywords.py  --record <output>           Record actions")
    print()
    print("  <target> can be:")
    print("    config.yaml            — single config file")
    print("    tests/                 — all configs in a folder (recursive)")
    print("    tests/smoke_*.yaml     — glob pattern")
    print()
    print("  Additional options for folder/pattern:")
    print("    --pattern <glob>       Filter files in folder (e.g. \"smoke_*\")")
    print("    --no-recurse           Do not search sub-folders")
    print()
    print("OPTIONS:")
    print("  --help             Show this help message")
    print("  --keywords         Print all supported keywords")
    print("  --create-template  Generate sample config files in templates/")
    print("  --record <output>  Record Excel actions into a config file")
    print("    [--file <path>]    Optional: open this file when recording starts")
    print("  --inspect          Inspect visible dialogs (debug unidentifiable popups)")
    print("    [--excel]          Auto-attach to running Excel")
    print("    [--watch]          Continuously watch for new dialogs")
    print("    [--screenshot]     Save dialog screenshots")
    print()
    print("PYTEST MODE:")
    print("  --pytest <target>  Run steps via pytest (proper test framework)")
    print("    [--xl-retry N]     Retry failed steps N times")
    print("    [--xl-video MODE]  Video: disabled | on_failure | full")
    print("    [--xl-no-screenshot]  Disable failure screenshots")
    print("    [--xl-screenshot-dir DIR]  Screenshot directory")
    print("    [--xl-report PATH]  Custom HTML report path")
    print()
    print("EXAMPLES:")
    print("  # Single file")
    print("  python run_keywords.py  config.yaml")
    print()
    print("  # All configs in a folder")
    print("  python run_keywords.py  tests/")
    print()
    print("  # Glob pattern")
    print("  python run_keywords.py  \"tests/smoke_*.yaml\"")
    print()
    print("  # Folder with filter")
    print("  python run_keywords.py  tests/ --pattern \"regression_*\"")
    print()
    print("  # Pytest — single, folder, or pattern")
    print("  python run_keywords.py  --pytest config.yaml")
    print("  python run_keywords.py  --pytest tests/")
    print("  python run_keywords.py  --pytest tests/ --xl-retry 2")
    print()
    print("RECORD & REPLAY:")
    print("  1. python run_keywords.py --record recorded.yaml --file data.xlsb")
    print("  2. Do your work in Excel (the recorder captures everything)")
    print("  3. Press Ctrl+Shift+Q to stop recording")
    print("  4. python run_keywords.py recorded.yaml              (engine mode)")
    print("  5. python run_keywords.py --pytest recorded.yaml     (pytest mode)")
    print()


# ═══════════════════════════════════════════════════════════════════════════
# File resolution — single file, folder, or glob pattern
# ═══════════════════════════════════════════════════════════════════════════

def resolve_config_targets(target: str, pattern: str = "",
                           recurse: bool = True) -> list:
    """
    Resolve a target argument into a sorted list of config file paths.

    Accepts:
      - A single file path:   "config.yaml"
      - A directory:           "tests/"      (scans for .yaml/.yml/.xlsx)
      - A glob pattern:        "tests/smoke_*.yaml"

    Parameters
    ----------
    target : str
        File path, directory, or glob expression.
    pattern : str
        Optional filename filter when *target* is a directory
        (e.g. "smoke_*" to match only smoke_*.yaml files).
    recurse : bool
        Whether to search sub-directories when *target* is a directory.

    Returns
    -------
    list of str
        Absolute paths to matching config files, sorted alphabetically.
    """
    # --- single file ---
    if os.path.isfile(target):
        return [os.path.abspath(target)]

    # --- directory ---
    if os.path.isdir(target):
        found = []
        if recurse:
            for root, _dirs, files in os.walk(target):
                for f in files:
                    if _matches(f, pattern):
                        found.append(os.path.abspath(os.path.join(root, f)))
        else:
            for f in os.listdir(target):
                full = os.path.join(target, f)
                if os.path.isfile(full) and _matches(f, pattern):
                    found.append(os.path.abspath(full))
        found.sort()
        return found

    # --- glob pattern ---
    matched = sorted(glob.glob(target, recursive=True))
    return [os.path.abspath(p) for p in matched
            if os.path.isfile(p) and _is_config_file(p)]


def _is_config_file(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in CONFIG_EXTENSIONS


def _matches(filename: str, pattern: str) -> bool:
    """Check if filename is a config file and matches an optional pattern."""
    if not _is_config_file(filename):
        return False
    if not pattern:
        return True
    import fnmatch
    base = os.path.splitext(filename)[0]
    return (fnmatch.fnmatch(filename, pattern) or
            fnmatch.fnmatch(base, pattern) or
            fnmatch.fnmatch(filename, f"{pattern}.*"))


def _extract_option(args: list, flag: str, has_value: bool = True):
    """Pop a --flag [value] from an args list and return (value, remaining)."""
    if flag not in args:
        return (None, args)
    idx = args.index(flag)
    new_args = args[:idx]
    if has_value and idx + 1 < len(args):
        val = args[idx + 1]
        new_args.extend(args[idx + 2:])
        return (val, new_args)
    elif not has_value:
        new_args.extend(args[idx + 1:])
        return (True, new_args)
    new_args.extend(args[idx + 1:])
    return (None, new_args)


# ═══════════════════════════════════════════════════════════════════════════
# Engine-mode batch runner
# ═══════════════════════════════════════════════════════════════════════════

def run_engine_batch(config_files: list) -> int:
    """Run multiple configs sequentially with the KeywordEngine."""
    from xl_automation.keyword_engine import KeywordEngine, load_config

    total_files = len(config_files)
    all_results = []
    file_summaries = []

    print(f"  Batch: {total_files} config file(s)")
    print("-" * 62)

    for file_idx, cfg_path in enumerate(config_files, 1):
        rel = os.path.relpath(cfg_path)
        print(f"\n  [{file_idx}/{total_files}]  {rel}")
        print(f"  {'─' * 58}")

        config = load_config(cfg_path)
        engine = KeywordEngine(config)
        file_start = time.time()

        try:
            results = engine.run()
        except KeyboardInterrupt:
            print("\n\nInterrupted by user.")
            results = engine._results
        except Exception as e:
            print(f"\n  FATAL ERROR in {rel}: {e}")
            import traceback
            traceback.print_exc()
            results = engine._results
        finally:
            engine.cleanup()

        file_elapsed = time.time() - file_start
        passed = sum(1 for r in results if r.get("status") == "PASS")
        failed = sum(1 for r in results if r.get("status") == "FAIL")
        all_results.extend(results)
        file_summaries.append({
            "file": rel, "passed": passed, "failed": failed,
            "total": len(results), "time": file_elapsed,
        })

    _print_batch_summary(file_summaries)
    total_failed = sum(s["failed"] for s in file_summaries)
    return 1 if total_failed > 0 else 0


def _print_batch_summary(summaries: list):
    print()
    print("=" * 62)
    print("  BATCH EXECUTION SUMMARY")
    print("=" * 62)
    print(f"  {'File':<36} {'Pass':>6} {'Fail':>6} {'Time':>8}")
    print(f"  {'─' * 36} {'─' * 6} {'─' * 6} {'─' * 8}")
    for s in summaries:
        status = "PASS" if s["failed"] == 0 else "FAIL"
        name = s["file"]
        if len(name) > 35:
            name = "..." + name[-32:]
        print(f"  {name:<36} {s['passed']:>6} {s['failed']:>6} {s['time']:>7.1f}s  {status}")
    print(f"  {'─' * 36} {'─' * 6} {'─' * 6} {'─' * 8}")
    total_pass = sum(s["passed"] for s in summaries)
    total_fail = sum(s["failed"] for s in summaries)
    total_time = sum(s["time"] for s in summaries)
    overall = "ALL PASSED" if total_fail == 0 else f"{total_fail} FAILED"
    print(f"  {'TOTAL':<36} {total_pass:>6} {total_fail:>6} {total_time:>7.1f}s  {overall}")
    print("=" * 62)
    print()


# ═══════════════════════════════════════════════════════════════════════════
# Main
# ═══════════════════════════════════════════════════════════════════════════

def main():
    if len(sys.argv) < 2 or sys.argv[1] in ("--help", "-h"):
        print_usage()
        return

    if sys.argv[1] == "--keywords":
        from xl_automation.keyword_engine import KeywordEngine
        KeywordEngine.print_keyword_reference()
        return

    if sys.argv[1] == "--create-template":
        print_banner()
        print("Generating template config files...")
        print()
        from tools import create_template_config
        create_template_config.main()
        print()
        print("YAML template: templates/sample_config.yaml")
        print("Excel template: templates/sample_config.xlsx")
        print()
        print("Next: Edit a template and run:")
        print("  python run_keywords.py templates/sample_config.xlsx")
        return

    # ── Inspect mode ─────────────────────────────────────────────────
    if sys.argv[1] == "--inspect":
        from xl_automation.inspector import run_inspector, find_excel_pid

        pid = None
        if "--pid" in sys.argv:
            idx = sys.argv.index("--pid")
            if idx + 1 < len(sys.argv):
                pid = int(sys.argv[idx + 1])
        if "--excel" in sys.argv:
            pid = find_excel_pid()
            if pid:
                print(f"  Found Excel: PID {pid}")
            else:
                print("  No running Excel found.")

        run_inspector(
            pid=pid,
            do_screenshot="--screenshot" in sys.argv,
            watch="--watch" in sys.argv,
        )
        return

    # ── Record mode ──────────────────────────────────────────────────
    if sys.argv[1] == "--record":
        if len(sys.argv) < 3:
            print("ERROR: --record requires an output file path.")
            print("  python run_keywords.py --record output.yaml")
            sys.exit(1)

        output_path = sys.argv[2]
        file_to_open = None
        if "--file" in sys.argv:
            idx = sys.argv.index("--file")
            if idx + 1 < len(sys.argv):
                file_to_open = sys.argv[idx + 1]
            else:
                print("ERROR: --file requires a file path.")
                sys.exit(1)

        from xl_automation.recorder import run_recorder
        run_recorder(output_path, file_to_open)
        return

    # ── Pytest mode ─────────────────────────────────────────────────
    if sys.argv[1] == "--pytest":
        if len(sys.argv) < 3:
            print("ERROR: --pytest requires a target (file, folder, or pattern).")
            print("  python run_keywords.py --pytest config.yaml")
            print("  python run_keywords.py --pytest tests/")
            sys.exit(1)

        target = sys.argv[2]
        extra_args = sys.argv[3:]

        pattern, extra_args = _extract_option(extra_args, "--pattern")
        no_recurse, extra_args = _extract_option(extra_args, "--no-recurse",
                                                  has_value=False)
        recurse = not no_recurse

        config_files = resolve_config_targets(target, pattern=pattern or "",
                                              recurse=recurse)
        if not config_files:
            print(f"ERROR: No config files found for: {target}")
            if pattern:
                print(f"  (pattern filter: {pattern})")
            sys.exit(1)

        print_banner()

        from xl_automation.pytest_runner import run_with_pytest

        if len(config_files) == 1:
            print(f"Config (pytest): {os.path.relpath(config_files[0])}")
            print()
            exit_code = run_with_pytest(config_files[0],
                                        extra_args if extra_args else None)
            sys.exit(exit_code)

        print(f"Batch (pytest): {len(config_files)} config file(s)")
        for f in config_files:
            print(f"  • {os.path.relpath(f)}")
        print()

        exit_code = run_with_pytest(
            config_files,
            extra_args if extra_args else None,
        )
        sys.exit(exit_code)

    # ── Engine mode (default) ─────────────────────────────────────
    target = sys.argv[1]
    extra_args = sys.argv[2:]

    pattern, extra_args = _extract_option(extra_args, "--pattern")
    no_recurse, extra_args = _extract_option(extra_args, "--no-recurse",
                                              has_value=False)
    recurse = not no_recurse

    config_files = resolve_config_targets(target, pattern=pattern or "",
                                          recurse=recurse)
    if not config_files:
        print(f"ERROR: No config files found for: {target}")
        if pattern:
            print(f"  (pattern filter: {pattern})")
        sys.exit(1)

    print_banner()

    if len(config_files) == 1:
        print(f"Config: {os.path.relpath(config_files[0])}")
        print()

        from xl_automation.keyword_engine import KeywordEngine, load_config

        config = load_config(config_files[0])
        engine = KeywordEngine(config)

        try:
            results = engine.run()
        except KeyboardInterrupt:
            print("\n\nInterrupted by user.")
            results = []
        except Exception as e:
            print(f"\nFATAL ERROR: {e}")
            import traceback
            traceback.print_exc()
            results = []
        finally:
            engine.cleanup()

        failed = sum(1 for r in results if r.get("status") == "FAIL")
        sys.exit(1 if failed > 0 else 0)

    exit_code = run_engine_batch(config_files)
    sys.exit(exit_code)


if __name__ == "__main__":
    main()
