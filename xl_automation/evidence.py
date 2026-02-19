"""
Evidence Collection — Screenshots, Video, Assertions, HTML Report
=================================================================
Captures visual evidence during keyword-driven execution:
  - Screenshots on step failure (or every step)
  - Optional screen-recording video (full run or failure-only)
  - Assertion evaluation for step validation
  - Rich HTML execution report with embedded screenshots
"""

import os
import re
import time
import base64
import threading
import logging
from datetime import datetime
from typing import Any, Dict, List, Optional

logger = logging.getLogger("keyword_engine")

# ---------------------------------------------------------------------------
# Optional imports — degrade gracefully
# ---------------------------------------------------------------------------
_HAS_PIL = False
try:
    from PIL import ImageGrab
    _HAS_PIL = True
except ImportError:
    pass

_HAS_MSS = False
try:
    import mss
    import mss.tools
    _HAS_MSS = True
except ImportError:
    pass

_HAS_CV2 = False
try:
    import cv2
    import numpy as np
    _HAS_CV2 = True
except ImportError:
    pass


# ═══════════════════════════════════════════════════════════════════════════
# Screenshot Capture
# ═══════════════════════════════════════════════════════════════════════════

def capture_screenshot(output_path: str) -> Optional[str]:
    """Capture full-screen screenshot. Returns saved path or None."""
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    try:
        if _HAS_MSS:
            with mss.mss() as sct:
                sct.shot(output=output_path)
            return output_path
        if _HAS_PIL:
            img = ImageGrab.grab()
            img.save(output_path)
            return output_path
    except Exception as e:
        logger.debug("Screenshot failed: %s", e)
    return None


def screenshot_for_step(screenshot_dir: str, step_num: int, tag: str = "") -> Optional[str]:
    """Capture a timestamped screenshot for a given step number."""
    ts = datetime.now().strftime("%H%M%S")
    suffix = f"_{tag}" if tag else ""
    filename = f"step_{step_num:03d}{suffix}_{ts}.png"
    return capture_screenshot(os.path.join(screenshot_dir, filename))


# ═══════════════════════════════════════════════════════════════════════════
# Assertion Engine
# ═══════════════════════════════════════════════════════════════════════════

class AssertionResult:
    __slots__ = ("passed", "expression", "actual", "message")

    def __init__(self, passed: bool, expression: str, actual: Any, message: str):
        self.passed = passed
        self.expression = expression
        self.actual = actual
        self.message = message

    def __repr__(self):
        tag = "PASS" if self.passed else "FAIL"
        return f"[{tag}] {self.message}"


def evaluate_assertion(expression: str, actual_value: Any) -> AssertionResult:
    """
    Evaluate an assertion expression against an actual value.

    Supported expressions:
        equals:<expected>       — exact match (string comparison)
        not_empty               — value is not None / empty-string
        contains:<substring>    — actual contains substring
        not_contains:<substr>   — actual does NOT contain substring
        greater_than:<number>   — numeric greater-than
        less_than:<number>      — numeric less-than
        matches:<regex>         — regex match
        true                    — value is truthy
        false                   — value is falsy
    """
    expr = expression.strip()
    actual_str = str(actual_value) if actual_value is not None else ""

    if expr.lower().startswith("equals:"):
        expected = expr.split(":", 1)[1].strip()
        ok = actual_str == expected
        return AssertionResult(ok, expr, actual_value,
                               f"equals: expected '{expected}', got '{actual_str}'" if not ok
                               else f"equals '{expected}' — OK")

    if expr.lower() == "not_empty":
        ok = actual_value is not None and actual_str != ""
        return AssertionResult(ok, expr, actual_value,
                               "not_empty: value is empty/None" if not ok
                               else "not_empty — OK")

    if expr.lower().startswith("contains:"):
        substring = expr.split(":", 1)[1].strip()
        ok = substring in actual_str
        return AssertionResult(ok, expr, actual_value,
                               f"contains: '{substring}' not found in '{actual_str}'" if not ok
                               else f"contains '{substring}' — OK")

    if expr.lower().startswith("not_contains:"):
        substring = expr.split(":", 1)[1].strip()
        ok = substring not in actual_str
        return AssertionResult(ok, expr, actual_value,
                               f"not_contains: '{substring}' found in '{actual_str}'" if not ok
                               else f"not_contains '{substring}' — OK")

    if expr.lower().startswith("greater_than:"):
        threshold = float(expr.split(":", 1)[1].strip())
        try:
            val = float(actual_str)
            ok = val > threshold
        except (ValueError, TypeError):
            ok = False
            val = actual_str
        return AssertionResult(ok, expr, actual_value,
                               f"greater_than: {val} <= {threshold}" if not ok
                               else f"greater_than {threshold} — OK ({val})")

    if expr.lower().startswith("less_than:"):
        threshold = float(expr.split(":", 1)[1].strip())
        try:
            val = float(actual_str)
            ok = val < threshold
        except (ValueError, TypeError):
            ok = False
            val = actual_str
        return AssertionResult(ok, expr, actual_value,
                               f"less_than: {val} >= {threshold}" if not ok
                               else f"less_than {threshold} — OK ({val})")

    if expr.lower().startswith("matches:"):
        pattern = expr.split(":", 1)[1].strip()
        ok = bool(re.search(pattern, actual_str))
        return AssertionResult(ok, expr, actual_value,
                               f"matches: pattern '{pattern}' not matched in '{actual_str}'" if not ok
                               else f"matches '{pattern}' — OK")

    if expr.lower() == "true":
        ok = bool(actual_value)
        return AssertionResult(ok, expr, actual_value,
                               f"true: value is falsy ({actual_str})" if not ok
                               else "true — OK")

    if expr.lower() == "false":
        ok = not bool(actual_value)
        return AssertionResult(ok, expr, actual_value,
                               f"false: value is truthy ({actual_str})" if not ok
                               else "false — OK")

    return AssertionResult(False, expr, actual_value,
                           f"Unknown assertion expression: '{expr}'")


# ═══════════════════════════════════════════════════════════════════════════
# Video Recorder (background thread — rolling buffer or full capture)
# ═══════════════════════════════════════════════════════════════════════════

class VideoRecorder:
    """
    Records screen to video file.

    Modes:
        "full"       — record the entire execution to a single file
        "on_failure" — keep a rolling buffer; save segment on demand
        "disabled"   — no recording (default)
    """

    def __init__(self, mode: str = "disabled", output_dir: str = "reports/videos",
                 fps: int = 5, buffer_secs: int = 30):
        self.mode = mode.lower()
        self.output_dir = output_dir
        self.fps = fps
        self.buffer_secs = buffer_secs

        self._thread: Optional[threading.Thread] = None
        self._stop_event = threading.Event()
        self._frames: List = []
        self._lock = threading.Lock()
        self._full_path: Optional[str] = None
        self._writer = None
        self._screen_size = (0, 0)

    @property
    def is_active(self) -> bool:
        return self.mode in ("full", "on_failure")

    def start(self):
        if not self.is_active:
            return
        if not _HAS_CV2 or not _HAS_MSS:
            logger.warning("Video recording requires opencv-python and mss. "
                           "Install with: pip install opencv-python mss")
            self.mode = "disabled"
            return

        os.makedirs(self.output_dir, exist_ok=True)
        self._stop_event.clear()

        with mss.mss() as sct:
            monitor = sct.monitors[1]
            self._screen_size = (monitor["width"], monitor["height"])

        if self.mode == "full":
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            self._full_path = os.path.join(self.output_dir, f"execution_{ts}.avi")
            fourcc = cv2.VideoWriter_fourcc(*"XVID")
            self._writer = cv2.VideoWriter(
                self._full_path, fourcc, self.fps,
                self._screen_size
            )

        self._thread = threading.Thread(target=self._capture_loop, daemon=True)
        self._thread.start()
        logger.info("Video recording started (mode=%s, fps=%d)", self.mode, self.fps)

    def stop(self) -> Optional[str]:
        if not self._thread:
            return None
        self._stop_event.set()
        self._thread.join(timeout=5)
        self._thread = None

        if self._writer:
            self._writer.release()
            self._writer = None
            logger.info("Full execution video saved: %s", self._full_path)
            return self._full_path
        return None

    def save_failure_clip(self, step_num: int) -> Optional[str]:
        """Save the rolling buffer as a clip for a failed step."""
        if self.mode != "on_failure" or not _HAS_CV2:
            return None

        with self._lock:
            if not self._frames:
                return None
            frames_copy = list(self._frames)

        ts = datetime.now().strftime("%H%M%S")
        clip_path = os.path.join(self.output_dir, f"failure_step_{step_num:03d}_{ts}.avi")
        fourcc = cv2.VideoWriter_fourcc(*"XVID")
        writer = cv2.VideoWriter(clip_path, fourcc, self.fps, self._screen_size)
        for frame in frames_copy:
            writer.write(frame)
        writer.release()
        logger.info("Failure video clip saved: %s (%d frames)", clip_path, len(frames_copy))
        return clip_path

    def _capture_loop(self):
        max_buffer = self.fps * self.buffer_secs
        interval = 1.0 / self.fps

        try:
            with mss.mss() as sct:
                monitor = sct.monitors[1]
                while not self._stop_event.is_set():
                    t0 = time.time()
                    img = sct.grab(monitor)
                    frame = np.array(img)
                    frame = cv2.cvtColor(frame, cv2.COLOR_BGRA2BGR)

                    if self.mode == "full" and self._writer:
                        self._writer.write(frame)

                    if self.mode == "on_failure":
                        with self._lock:
                            self._frames.append(frame)
                            while len(self._frames) > max_buffer:
                                self._frames.pop(0)

                    elapsed = time.time() - t0
                    sleep_time = interval - elapsed
                    if sleep_time > 0:
                        self._stop_event.wait(sleep_time)
        except Exception as e:
            logger.debug("Video capture loop error: %s", e)


# ═══════════════════════════════════════════════════════════════════════════
# HTML Execution Report
# ═══════════════════════════════════════════════════════════════════════════

def _img_to_base64(path: str) -> str:
    """Read an image file and return a base64-encoded data URI."""
    try:
        with open(path, "rb") as f:
            data = base64.b64encode(f.read()).decode("ascii")
        return f"data:image/png;base64,{data}"
    except Exception:
        return ""


def generate_html_report(results: List[dict], output_path: str,
                         title: str = "Execution Report",
                         execution_time: float = 0.0,
                         video_path: Optional[str] = None):
    """
    Generate a rich HTML report with embedded screenshots.

    Each result dict may contain:
      step, keyword, params, description, status, detail,
      assertion, assertion_result, screenshot, retry_count,
      duration, video_clip
    """
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)

    total = len(results)
    passed = sum(1 for r in results if r.get("status") == "PASS")
    failed = sum(1 for r in results if r.get("status") == "FAIL")
    retried = sum(1 for r in results if r.get("retry_count", 0) > 0)
    pass_rate = (passed / total * 100) if total else 0

    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    rows_html = []
    for r in results:
        status = r.get("status", "")
        css_class = "pass" if status == "PASS" else "fail"
        screenshot_html = ""
        if r.get("screenshot"):
            b64 = _img_to_base64(r["screenshot"])
            if b64:
                screenshot_html = (
                    f'<a href="{b64}" target="_blank">'
                    f'<img src="{b64}" class="thumb" alt="screenshot"/></a>'
                )
            else:
                screenshot_html = f'<small>{os.path.basename(r["screenshot"])}</small>'

        video_html = ""
        if r.get("video_clip"):
            video_html = f'<small>Video: {os.path.basename(r["video_clip"])}</small>'

        assertion_html = ""
        ar = r.get("assertion_result", "")
        if ar:
            a_css = "assert-pass" if "OK" in str(ar) else "assert-fail"
            assertion_html = f'<span class="{a_css}">{ar}</span>'

        retry_html = ""
        rc = r.get("retry_count", 0)
        if rc > 0:
            retry_html = f'<span class="retry">retried {rc}x</span>'

        duration_html = ""
        dur = r.get("duration", 0)
        if dur:
            duration_html = f"{dur:.2f}s"

        rows_html.append(f"""
        <tr class="{css_class}">
          <td>{r.get('step', '')}</td>
          <td><code>{r.get('keyword', '')}</code></td>
          <td class="params">{r.get('description', '') or ', '.join(r.get('params', []))}</td>
          <td class="status-cell"><span class="badge {css_class}">{status}</span> {retry_html}</td>
          <td>{r.get('detail', '')[:200]}</td>
          <td>{assertion_html}</td>
          <td>{duration_html}</td>
          <td class="screenshot-cell">{screenshot_html}{video_html}</td>
        </tr>""")

    video_section = ""
    if video_path and os.path.exists(video_path):
        video_section = f"""
        <div class="video-section">
          <h3>Execution Video</h3>
          <p>Full recording: <code>{os.path.basename(video_path)}</code>
             ({os.path.getsize(video_path) / 1024 / 1024:.1f} MB)</p>
        </div>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
<title>{title}</title>
<style>
  :root {{
    --pass: #28a745; --fail: #dc3545; --bg: #f8f9fa;
    --border: #dee2e6; --text: #212529;
  }}
  * {{ margin:0; padding:0; box-sizing:border-box; }}
  body {{ font-family: 'Segoe UI', system-ui, sans-serif; background:var(--bg);
         color:var(--text); padding:20px; }}
  .container {{ max-width:1400px; margin:0 auto; }}
  h1 {{ font-size:1.8rem; margin-bottom:4px; }}
  .meta {{ color:#6c757d; margin-bottom:20px; font-size:.9rem; }}
  .summary {{ display:flex; gap:16px; flex-wrap:wrap; margin-bottom:24px; }}
  .card {{ background:#fff; border:1px solid var(--border); border-radius:8px;
           padding:16px 24px; min-width:140px; text-align:center; }}
  .card .num {{ font-size:2rem; font-weight:700; }}
  .card .lbl {{ font-size:.8rem; color:#6c757d; text-transform:uppercase; }}
  .card.pass .num {{ color:var(--pass); }}
  .card.fail .num {{ color:var(--fail); }}
  .card.rate .num {{ color:#0d6efd; }}
  table {{ width:100%; border-collapse:collapse; background:#fff;
           border:1px solid var(--border); border-radius:8px; overflow:hidden; }}
  th {{ background:#343a40; color:#fff; padding:10px 12px; text-align:left;
       font-size:.85rem; text-transform:uppercase; letter-spacing:.5px; }}
  td {{ padding:8px 12px; border-bottom:1px solid var(--border);
       font-size:.85rem; vertical-align:top; }}
  tr.fail {{ background:#fff5f5; }}
  tr:hover {{ background:#e9ecef; }}
  .badge {{ padding:2px 10px; border-radius:12px; font-weight:600;
            font-size:.75rem; color:#fff; }}
  .badge.pass {{ background:var(--pass); }}
  .badge.fail {{ background:var(--fail); }}
  .retry {{ background:#ffc107; color:#000; padding:1px 6px; border-radius:8px;
            font-size:.7rem; margin-left:4px; }}
  .assert-pass {{ color:var(--pass); font-size:.8rem; }}
  .assert-fail {{ color:var(--fail); font-weight:600; font-size:.8rem; }}
  .thumb {{ max-width:120px; max-height:80px; border:1px solid var(--border);
            border-radius:4px; cursor:pointer; }}
  .params {{ max-width:200px; word-break:break-all; }}
  .screenshot-cell {{ min-width:130px; }}
  code {{ background:#e9ecef; padding:1px 5px; border-radius:3px; font-size:.82rem; }}
  .video-section {{ background:#fff; border:1px solid var(--border); border-radius:8px;
                    padding:16px; margin-top:20px; }}
  .footer {{ text-align:center; color:#adb5bd; font-size:.75rem; margin-top:30px; }}
</style>
</head>
<body>
<div class="container">
  <h1>{title}</h1>
  <div class="meta">Generated: {ts} &nbsp;|&nbsp; Duration: {execution_time:.1f}s</div>

  <div class="summary">
    <div class="card"><div class="num">{total}</div><div class="lbl">Total Steps</div></div>
    <div class="card pass"><div class="num">{passed}</div><div class="lbl">Passed</div></div>
    <div class="card fail"><div class="num">{failed}</div><div class="lbl">Failed</div></div>
    <div class="card"><div class="num">{retried}</div><div class="lbl">Retried</div></div>
    <div class="card rate"><div class="num">{pass_rate:.0f}%</div><div class="lbl">Pass Rate</div></div>
  </div>

  <table>
    <thead>
      <tr>
        <th>#</th><th>Keyword</th><th>Description / Params</th><th>Status</th>
        <th>Detail</th><th>Assertion</th><th>Duration</th><th>Evidence</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows_html)}
    </tbody>
  </table>

  {video_section}

  <div class="footer">XL Automation Framework — Execution Report</div>
</div>
</body>
</html>"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html)
    return output_path
