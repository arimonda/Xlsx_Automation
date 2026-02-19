"""
Pytest-Based Test Runner for XL Automation
==========================================
Wraps keyword-driven YAML/Excel configs into proper ``pytest`` test cases.
All evidence collection (screenshots, video, retry, HTML report) is handled
by pytest hooks and fixtures — the YAML stays simple.

Usage (CLI):
    python run_keywords.py --pytest config.yaml
    python run_keywords.py --pytest tests/
    python run_keywords.py --pytest "tests/smoke_*.yaml" --xl-retry 2

Direct pytest invocation:
    pytest --xl-config=config.yaml -v
    pytest --xl-config=tests/ --xl-retry=3 --xl-video=on_failure

Supports:
  - Single file, directory, or glob pattern via ``--xl-config``
  - Screenshot capture on failure  (``pytest_runtest_makereport`` hook)
  - Optional video recording       (``pytest_configure`` / ``pytest_unconfigure``)
  - Retry failed steps              (``pytest_collection_modifyitems`` hook)
  - Rich HTML report generation     (``pytest_unconfigure`` hook)
"""

import os
import glob as glob_mod
import time
import logging
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

import pytest

logger = logging.getLogger("xl_pytest")

CONFIG_EXTENSIONS = {".yaml", ".yml", ".xlsx", ".xls"}


# ═══════════════════════════════════════════════════════════════════════════
# Pytest command-line options
# ═══════════════════════════════════════════════════════════════════════════

def pytest_addoption(parser):
    group = parser.getgroup("xl_automation", "XL Automation Options")
    group.addoption(
        "--xl-config", action="store", default=None,
        help="Config target: file, directory, or glob pattern",
    )
    group.addoption(
        "--xl-screenshot", action="store_true", default=True,
        help="Capture screenshot on step failure (default: enabled)",
    )
    group.addoption(
        "--xl-no-screenshot", action="store_true", default=False,
        help="Disable screenshot capture on failure",
    )
    group.addoption(
        "--xl-screenshot-dir", action="store", default="reports/screenshots",
        help="Directory for failure screenshots",
    )
    group.addoption(
        "--xl-screenshot-on-pass", action="store_true", default=False,
        help="Also capture screenshots on PASS",
    )
    group.addoption(
        "--xl-retry", action="store", type=int, default=0,
        help="Number of retries for failed steps (default: 0)",
    )
    group.addoption(
        "--xl-retry-delay", action="store", type=float, default=3.0,
        help="Seconds to wait between retries (default: 3.0)",
    )
    group.addoption(
        "--xl-video", action="store", default="disabled",
        choices=["disabled", "on_failure", "full"],
        help="Video recording mode (default: disabled)",
    )
    group.addoption(
        "--xl-video-dir", action="store", default="reports/videos",
        help="Directory for video files",
    )
    group.addoption(
        "--xl-video-fps", action="store", type=int, default=5,
        help="Video frames per second (default: 5)",
    )
    group.addoption(
        "--xl-report", action="store", default=None,
        help="Path for the HTML execution report (auto-generated if omitted)",
    )


# ═══════════════════════════════════════════════════════════════════════════
# Config resolution — single file, directory, or glob
# ═══════════════════════════════════════════════════════════════════════════

def _resolve_config_paths(target: str) -> List[str]:
    """Resolve --xl-config target into a sorted list of absolute paths.

    Accepts:
      - single file path
      - directory (scans recursively)
      - glob pattern
      - comma-separated list of absolute paths (from batch runner)
    """
    if not target:
        return []

    if "," in target:
        parts = [p.strip() for p in target.split(",") if p.strip()]
        return [p for p in parts if os.path.isfile(p)]

    if os.path.isfile(target):
        return [os.path.abspath(target)]

    if os.path.isdir(target):
        found = []
        for root, _dirs, files in os.walk(target):
            for f in files:
                if os.path.splitext(f)[1].lower() in CONFIG_EXTENSIONS:
                    found.append(os.path.abspath(os.path.join(root, f)))
        found.sort()
        return found

    matched = sorted(glob_mod.glob(target, recursive=True))
    return [os.path.abspath(p) for p in matched
            if os.path.isfile(p) and os.path.splitext(p)[1].lower() in CONFIG_EXTENSIONS]


# ═══════════════════════════════════════════════════════════════════════════
# Shared state — per-file engines
# ═══════════════════════════════════════════════════════════════════════════

class XLSession:
    """
    Holds keyword engines for one or more config files.

    When running multiple files, each config gets its own engine so that
    variables, open workbooks, and popup rules are isolated.
    """

    def __init__(self):
        self._engines: Dict[str, Any] = {}
        self.config_paths: List[str] = []
        self.results: List[dict] = []
        self.start_time: float = 0.0
        self.video_recorder = None

    def register(self, config_path: str):
        """Register a config file (engine is created lazily on first use)."""
        abs_path = os.path.abspath(config_path)
        if abs_path not in self._engines:
            self._engines[abs_path] = None
            self.config_paths.append(abs_path)

    def _ensure_engine(self, config_path: str):
        abs_path = os.path.abspath(config_path)
        if self._engines.get(abs_path) is None:
            from .keyword_engine import KeywordEngine, load_config
            config = load_config(abs_path)
            config.setdefault("settings", {})
            config["settings"]["stop_on_failure"] = "false"
            engine = KeywordEngine(config)
            self._engines[abs_path] = engine
        return self._engines[abs_path]

    def dispatch(self, config_path: str, keyword: str, params: list) -> Any:
        engine = self._ensure_engine(config_path)
        resolved = [engine._resolve(p) for p in params]
        return engine._dispatch(keyword, resolved)

    def cleanup(self):
        for engine in self._engines.values():
            if engine:
                try:
                    engine.cleanup()
                except Exception:
                    pass
        self._engines.clear()

    def is_known_config(self, file_path: str) -> bool:
        return os.path.abspath(file_path) in self._engines


_session = XLSession()


@pytest.fixture(scope="session")
def xl_session():
    """Session-scoped fixture: provides the shared XLSession to custom tests."""
    yield _session


# ═══════════════════════════════════════════════════════════════════════════
# Lifecycle hooks — configure / unconfigure
# ═══════════════════════════════════════════════════════════════════════════

def pytest_configure(config):
    """Early init: resolve config targets, set up video recorder."""
    target = config.getoption("--xl-config", default=None)
    if not target:
        return

    paths = _resolve_config_paths(target)
    if not paths:
        return

    _session.start_time = time.time()
    for p in paths:
        _session.register(p)

    count = len(paths)
    if count == 1:
        logger.info("XL config: %s", paths[0])
    else:
        logger.info("XL batch: %d config files", count)

    video_mode = config.getoption("--xl-video", default="disabled")
    if video_mode != "disabled":
        try:
            from .evidence import VideoRecorder
            _session.video_recorder = VideoRecorder(
                mode=video_mode,
                output_dir=config.getoption("--xl-video-dir"),
                fps=config.getoption("--xl-video-fps"),
            )
            _session.video_recorder.start()
        except Exception as e:
            logger.warning("Video recorder init failed: %s", e)


def pytest_unconfigure(config):
    """Teardown: stop video, cleanup engines, write consolidated report."""
    video_path = None
    if _session.video_recorder:
        video_path = _session.video_recorder.stop()

    _session.cleanup()

    if not _session.results:
        return

    report_path = config.getoption("--xl-report", default=None)
    if not report_path:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        report_path = os.path.join("reports", f"pytest_report_{ts}.html")
    try:
        from .evidence import generate_html_report
        elapsed = time.time() - _session.start_time
        n_files = len(_session.config_paths)
        title = "XL Automation — Pytest Execution Report"
        if n_files > 1:
            title += f" ({n_files} configs)"
        generate_html_report(
            _session.results, report_path,
            title=title,
            execution_time=elapsed,
            video_path=video_path,
        )
        print(f"\n  XL Automation HTML report: {report_path}")
    except Exception as e:
        logger.warning("Report generation failed: %s", e)


# ═══════════════════════════════════════════════════════════════════════════
# Dynamic test collection — convert YAML steps to pytest items
# ═══════════════════════════════════════════════════════════════════════════

class XLStepItem(pytest.Item):
    """A single keyword step as a pytest test item."""

    def __init__(self, name, parent, step_data: dict, step_index: int,
                 config_file: str = ""):
        super().__init__(name, parent)
        self.step_data = step_data
        self.step_index = step_index
        self.config_file = config_file
        self._result_record: Optional[dict] = None
        self._is_retry = False
        self._retry_attempt = 0

    def runtest(self):
        keyword = self.step_data["keyword"]
        params = self.step_data.get("params", [])
        desc = self.step_data.get("description", "")

        step_start = time.time()
        detail = _session.dispatch(self.config_file, keyword, params)
        duration = time.time() - step_start

        self._result_record = {
            "step": self.step_index,
            "keyword": keyword,
            "params": params,
            "description": desc,
            "status": "PASS",
            "detail": str(detail) if detail is not None else "",
            "duration": duration,
            "screenshot": None,
            "video_clip": None,
            "retry_count": 0,
            "assertion": "",
            "assertion_result": "",
            "config_file": os.path.basename(self.config_file),
        }

    def reportinfo(self):
        kw = self.step_data.get("keyword", "?")
        desc = self.step_data.get("description", "")
        cfg = os.path.basename(self.config_file)
        label = f"[{cfg}] Step {self.step_index}: {kw}"
        if desc:
            label += f" — {desc}"
        return self.path, self.step_index, label

    def repr_failure(self, excinfo, style=None):
        kw = self.step_data.get("keyword", "?")
        params = self.step_data.get("params", [])
        cfg = os.path.basename(self.config_file)
        return (
            f"[{cfg}] Step {self.step_index} FAILED: {kw}\n"
            f"  Params: {params}\n"
            f"  Error: {excinfo.value}"
        )


class XLStepFile(pytest.File):
    """Collector that reads a YAML/Excel config and yields XLStepItem instances."""

    def collect(self):
        from .keyword_engine import load_config
        config = load_config(str(self.path))
        steps = config.get("steps", [])
        config_abs = os.path.abspath(str(self.path))
        for idx, step in enumerate(steps, 1):
            kw = step.get("keyword", "UNKNOWN")
            desc = step.get("description", "")
            short_desc = desc[:40].replace(" ", "_") if desc else ""
            name = f"step_{idx:03d}_{kw}"
            if short_desc:
                name += f"__{short_desc}"
            yield XLStepItem.from_parent(
                self, name=name, step_data=step,
                step_index=idx, config_file=config_abs,
            )


def pytest_collect_file(parent, file_path):
    """Discover registered config files as test collections."""
    abs_path = os.path.abspath(str(file_path))
    if _session.is_known_config(abs_path):
        return XLStepFile.from_parent(parent, path=file_path)
    return None


# ═══════════════════════════════════════════════════════════════════════════
# Hooks — the "listeners" that handle evidence collection
# ═══════════════════════════════════════════════════════════════════════════

@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_makereport(item, call):
    """
    Listener: after each test step, capture screenshot on failure,
    save video clip, and record the result.
    """
    outcome = yield
    report = outcome.get_result()

    if not isinstance(item, XLStepItem):
        return

    if report.when == "call":
        result_record = getattr(item, "_result_record", None) or {
            "step": item.step_index,
            "keyword": item.step_data.get("keyword", "?"),
            "params": item.step_data.get("params", []),
            "description": item.step_data.get("description", ""),
            "status": "FAIL",
            "detail": "",
            "duration": 0.0,
            "screenshot": None,
            "video_clip": None,
            "retry_count": 0,
            "assertion": "",
            "assertion_result": "",
            "config_file": os.path.basename(item.config_file),
        }

        if report.failed:
            result_record["status"] = "FAIL"
            result_record["detail"] = str(call.excinfo.value) if call.excinfo else "Unknown error"

            no_screenshot = item.config.getoption("--xl-no-screenshot", default=False)
            if not no_screenshot:
                try:
                    from .evidence import screenshot_for_step
                    screenshot_dir = item.config.getoption("--xl-screenshot-dir")
                    path = screenshot_for_step(screenshot_dir, item.step_index, "fail")
                    if path:
                        result_record["screenshot"] = path
                        report.extra_screenshot = path
                except Exception:
                    pass

            if _session.video_recorder and _session.video_recorder.mode == "on_failure":
                try:
                    clip = _session.video_recorder.save_failure_clip(item.step_index)
                    if clip:
                        result_record["video_clip"] = clip
                except Exception:
                    pass

        else:
            if item.config.getoption("--xl-screenshot-on-pass", default=False):
                try:
                    from .evidence import screenshot_for_step
                    screenshot_dir = item.config.getoption("--xl-screenshot-dir")
                    path = screenshot_for_step(screenshot_dir, item.step_index, "pass")
                    if path:
                        result_record["screenshot"] = path
                except Exception:
                    pass

        _session.results.append(result_record)


# ═══════════════════════════════════════════════════════════════════════════
# Retry mechanism via collection expansion
# ═══════════════════════════════════════════════════════════════════════════

class _RetryState:
    """Tracks retry attempts per step item."""
    attempts: Dict[str, int] = {}
    max_retries: int = 0
    retry_delay: float = 3.0

_retry = _RetryState()


@pytest.hookimpl(trylast=True)
def pytest_collection_modifyitems(session, config, items):
    """Listener: expand XLStepItem entries to support retries."""
    _retry.max_retries = config.getoption("--xl-retry", default=0)
    _retry.retry_delay = config.getoption("--xl-retry-delay", default=3.0)
    if _retry.max_retries <= 0:
        return

    expanded = []
    for item in items:
        if isinstance(item, XLStepItem):
            expanded.append(item)
            for attempt in range(1, _retry.max_retries + 1):
                retry_item = XLStepItem.from_parent(
                    item.parent,
                    name=f"{item.name}__retry_{attempt}",
                    step_data=item.step_data,
                    step_index=item.step_index,
                    config_file=item.config_file,
                )
                retry_item._retry_attempt = attempt
                retry_item._is_retry = True
                expanded.append(retry_item)
        else:
            expanded.append(item)
    items[:] = expanded


@pytest.hookimpl(tryfirst=True)
def pytest_runtest_setup(item):
    """Listener: skip retry items if the original already passed."""
    if not isinstance(item, XLStepItem):
        return
    if getattr(item, "_is_retry", False):
        step_key = f"{item.config_file}::{item.step_index}"
        if _retry.attempts.get(step_key) == -1:
            pytest.skip("Original attempt passed — retry not needed")
        time.sleep(_retry.retry_delay)


@pytest.hookimpl(hookwrapper=True)
def pytest_runtest_call(item):
    """Listener: track pass/fail for retry gating."""
    outcome = yield
    if not isinstance(item, XLStepItem):
        return

    step_key = f"{item.config_file}::{item.step_index}"
    excinfo = outcome.excinfo

    if excinfo is None:
        _retry.attempts[step_key] = -1
        attempt_num = getattr(item, "_retry_attempt", 0)
        rec = getattr(item, "_result_record", None)
        if rec and attempt_num > 0:
            rec["retry_count"] = attempt_num
    else:
        current = _retry.attempts.get(step_key, 0)
        if current != -1:
            _retry.attempts[step_key] = current + 1


# ═══════════════════════════════════════════════════════════════════════════
# Terminal summary
# ═══════════════════════════════════════════════════════════════════════════

def pytest_terminal_summary(terminalreporter, exitstatus, config):
    if not _session.results:
        return

    passed = sum(1 for r in _session.results if r["status"] == "PASS")
    failed = sum(1 for r in _session.results if r["status"] == "FAIL")
    retried = sum(1 for r in _session.results if r.get("retry_count", 0) > 0)
    n_files = len(_session.config_paths)

    terminalreporter.write_sep("=", "XL Automation Summary")
    if n_files > 1:
        terminalreporter.write_line(f"  Configs: {n_files}")
    terminalreporter.write_line(
        f"  Steps: {len(_session.results)}  |  "
        f"Passed: {passed}  |  Failed: {failed}  |  Retried: {retried}"
    )


# ═══════════════════════════════════════════════════════════════════════════
# Programmatic entry point — called by run_keywords.py --pytest
# ═══════════════════════════════════════════════════════════════════════════

def run_with_pytest(config_target: Union[str, List[str]],
                    extra_args: Optional[List[str]] = None) -> int:
    """
    Run keyword config(s) through pytest programmatically.

    Parameters
    ----------
    config_target : str or list of str
        Single path, directory, glob pattern, or pre-resolved list of paths.
    extra_args : list, optional
        Additional pytest args (e.g. ["--xl-retry=2", "--xl-video=full"]).

    Returns
    -------
    int
        Exit code (0 = all passed).
    """
    if isinstance(config_target, list):
        paths = config_target
        target_arg = os.path.dirname(paths[0]) or "."
    else:
        paths = _resolve_config_paths(config_target)
        target_arg = config_target

    if not paths:
        print(f"ERROR: No config files resolved from: {config_target}")
        return 1

    args = [
        "--xl-config", target_arg if os.path.isdir(target_arg) else (
            paths[0] if len(paths) == 1 else os.path.dirname(paths[0]) or "."
        ),
        "-v",
        "--tb=short",
        "-p", "xl_automation.pytest_runner",
    ]

    if isinstance(config_target, list) or len(paths) > 1:
        joined = ",".join(paths)
        args[1] = joined

    for p in paths:
        args.insert(0, p)

    if extra_args:
        args.extend(extra_args)

    return pytest.main(args)
