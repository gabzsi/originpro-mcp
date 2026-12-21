"""OriginPro 2025 automation bridge using official originpro (OriginExt) + COM.

Architecture mirrors igormcp's safety invariants:
- Never auto-starts OriginPro on read-only status checks (checks running processes first).
- Serializes Origin COM operations through a dedicated worker lock and daemon worker thread.
- Enforces bounded timeouts with an "unknown-outcome lock hold": if a worker outlives its
  timeout, a reaper thread holds the lock until the worker exits so mutating calls never overlap.
- Calls pythoncom.CoInitialize() / CoUninitialize() per worker thread.
"""

from __future__ import annotations

import base64
import csv
import fnmatch
import math
import os
import platform
import queue
import re
import subprocess
import sys
import tempfile
import threading
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable

from .config import (
    COM_IDLE_DETACH_SECONDS,
    COMMAND_WORKER_LOCK_WAIT_SECONDS,
    DEFAULT_COMMAND_TIMEOUT_SECONDS,
    MAX_CAPTURE_IMAGE_BYTES,
    MAX_COLUMN_POINTS,
    MAX_IMPORT_FILE_BYTES,
    MAX_LABTALK_BYTES,
    MAX_USER_TIMEOUT_SECONDS,
    MIN_USER_TIMEOUT_SECONDS,
    STARTUP_POLL_SECONDS,
    STARTUP_TIMEOUT_SECONDS,
    find_origin_executable,
    get_max_cells,
    get_max_rows,
)
from .dialogs import (
    get_origin_dialogs,
    list_origin_processes,
    show_window_no_activate,
)
from .preferences import get_user_preferences, hex_to_rgb, sample_palette
from .safety import (
    check_labtalk_preflight,
    check_xfunction_preflight,
    redact_paths,
    validate_path_in_allowed_dirs,
)

# Sentinel indicating lazy Windows-only modules have not been imported yet.
_UNSET: Any = object()
pythoncom: Any = _UNSET
_PYTHONCOM_IMPORT_ERROR: str | None = None
_op: Any = _UNSET
_ORIGINPRO_IMPORT_ERROR: str | None = None


def _get_pythoncom() -> Any:
    """Lazily import pythoncom on Windows; honor direct test patches on module globals."""
    global pythoncom, _PYTHONCOM_IMPORT_ERROR
    if pythoncom is not _UNSET:
        return pythoncom
    if sys.platform != "win32":
        pythoncom = None
        _PYTHONCOM_IMPORT_ERROR = "pywin32/pythoncom COM automation is only supported on Windows."
        return None
    try:
        import pythoncom as _mod  # type: ignore[import-untyped]
    except Exception as exc:  # noqa: BLE001
        pythoncom = None
        _PYTHONCOM_IMPORT_ERROR = str(exc)
        return None
    pythoncom = _mod
    _PYTHONCOM_IMPORT_ERROR = None
    return pythoncom


def _get_originpro() -> Any:
    """Lazily import originpro on Windows; honor direct test patches on module globals."""
    global _op, _ORIGINPRO_IMPORT_ERROR
    if _op is not _UNSET:
        return _op
    if sys.platform != "win32":
        _op = None
        _ORIGINPRO_IMPORT_ERROR = (
            "OriginPro COM automation via 'originpro' is only supported on Windows with OriginPro installed."
        )
        return None
    try:
        import originpro as _mod  # type: ignore[import-untyped]
    except Exception as exc:  # noqa: BLE001
        _op = None
        _ORIGINPRO_IMPORT_ERROR = str(exc)
        return None
    _op = _mod
    _ORIGINPRO_IMPORT_ERROR = None
    return _op

_SAFE_XF_NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_SAFE_VAR_NAME_RE = re.compile(r"^[A-Za-z_%@][A-Za-z0-9_.%@$]*$")
_RANGE_EXPR_RE = re.compile(r"^\[[^\[\];\r\n]+\][^\[\];\r\n]*![^;\r\n\"']+$")
_ANGLE_KEYWORD_RE = re.compile(r"^<[A-Za-z_][A-Za-z0-9_]*>$")
_PROJECT_EXTENSIONS = frozenset({".opju", ".opj", ".ogwu", ".oggu", ".ogmu"})
_IMPORT_EXTENSIONS = frozenset({".csv", ".tsv", ".txt", ".dat"})
_VALID_PLOT_TYPES = frozenset({"?", "l", "s", "y", "c", "contour", "line", "scatter", "linesymbol", "column"})
_AXIS_SCALE_NAMES = {
    1: "linear",
    2: "log10",
    3: "probability",
    4: "probit",
    5: "reciprocal",
    6: "offset_reciprocal",
    7: "logit",
    8: "ln",
    9: "log2",
}
_AXIS_SCALE_CODES = {name: code for code, name in _AXIS_SCALE_NAMES.items()}

_worker_lock = threading.Lock()
_com_worker_init_lock = threading.Lock()
_com_worker: "_ComWorker | None" = None
_attached_pid: int | None = None


class _ComWorker:
    """Single persistent STA COM worker thread so OriginExt proxies stay valid across calls."""

    def __init__(self) -> None:
        self._queue: queue.Queue[
            tuple[
                Callable[[], dict[str, Any]],
                dict[str, Any],
                list[BaseException],
                threading.Event,
                threading.Event,
            ]
        ] = queue.Queue()
        self._thread = threading.Thread(
            target=self._loop,
            name="originpro-mcp-com-worker",
            daemon=True,
        )
        self._thread.start()

    def _loop(self) -> None:
        with _com_apartment():
            while True:
                idle_timeout = COM_IDLE_DETACH_SECONDS if _is_origin_attached_sta() else None
                try:
                    if idle_timeout is not None and idle_timeout > 0:
                        item = self._queue.get(timeout=idle_timeout)
                    else:
                        item = self._queue.get()
                except queue.Empty:
                    if _worker_lock.acquire(blocking=False):
                        try:
                            if self._queue.empty():
                                _detach_origin_locked_sta()
                        finally:
                            _worker_lock.release()
                    continue

                fn, result_box, error_box, started_event, finished_event = item
                started_event.set()
                try:
                    result_box["value"] = fn()
                except BaseException as exc:  # noqa: BLE001
                    error_box.append(exc)
                finally:
                    finished_event.set()

    def submit(
        self,
        fn: Callable[[], dict[str, Any]],
        result_box: dict[str, Any],
        error_box: list[BaseException],
        started_event: threading.Event,
        finished_event: threading.Event,
    ) -> None:
        self._queue.put((fn, result_box, error_box, started_event, finished_event))


def _get_com_worker() -> _ComWorker:
    global _com_worker
    with _com_worker_init_lock:
        if _com_worker is None:
            _com_worker = _ComWorker()
        return _com_worker


def _clamp_timeout(timeout: float | None, default: float = DEFAULT_COMMAND_TIMEOUT_SECONDS) -> float:
    if timeout is None:
        return default
    return max(MIN_USER_TIMEOUT_SECONDS, min(float(timeout), MAX_USER_TIMEOUT_SECONDS))


def _require_originpro() -> Any:
    op = _get_originpro()
    if op is None:
        raise RuntimeError(
            f"The 'originpro' Python package is unavailable: {_ORIGINPRO_IMPORT_ERROR}"
        )
    return op


def _sanitize_json_value(val: Any) -> Any:
    if isinstance(val, float):
        # OriginPro uses -1.23456789e-300 as its internal missing-value sentinel (NANUM)
        if math.isnan(val) or math.isinf(val) or abs(val + 1.23456789e-300) < 1e-306:
            return None
        return val
    if isinstance(val, (int, str, bool)) or val is None:
        return val
    if isinstance(val, (list, tuple)):
        return [_sanitize_json_value(x) for x in val]
    if isinstance(val, dict):
        return {str(k): _sanitize_json_value(v) for k, v in val.items()}
    return str(val)


@contextmanager
def _com_apartment():
    pc = _get_pythoncom()
    if pc is not None:
        pc.CoInitialize()
    try:
        yield
    finally:
        if pc is not None:
            try:
                pc.CoUninitialize()
            except Exception:
                pass


def _is_origin_attached_sta() -> bool:
    """Return True if the STA worker currently holds an OriginPro COM reference."""
    if _attached_pid is not None:
        return True
    try:
        op = None if _op is _UNSET else _op
        return op is not None and bool(op.po)
    except Exception:
        return False


def _detach_origin_locked_sta() -> None:
    """Release OriginPro COM proxy on the STA worker thread so Origin can close cleanly."""
    global _attached_pid
    try:
        op = None if _op is _UNSET else _op
        if op is not None and bool(op.po):
            op.detach()
    except Exception:
        pass
    finally:
        _attached_pid = None


def _attach_existing_origin() -> Any:
    """Attach to a running OriginPro instance. Fails if no Origin process is running."""
    global _attached_pid
    procs = list_origin_processes()
    if not procs:
        raise RuntimeError(
            "OriginPro is not running. Call ensure_origin first to launch or attach."
        )
    op = _require_originpro()
    visible_procs = [p for p in procs if p.get("visible")]
    target = visible_procs[0] if visible_procs else procs[0]
    pid = target["pid"]
    # Attach to existing instance via OriginExt.ApplicationSI
    if not bool(op.po) or _attached_pid != pid:
        op.attach()
        _attached_pid = pid
    return op


def run_serialized(
    operation_name: str,
    fn: Callable[[], dict[str, Any]],
    *,
    timeout: float | None = None,
    check_dialogs_before: bool = True,
) -> dict[str, Any]:
    """Run an Origin COM operation on a serialized worker thread with unknown-outcome lock hold."""
    bound_timeout = _clamp_timeout(timeout)
    if check_dialogs_before:
        dialogs = get_origin_dialogs()
        if dialogs:
            return {
                "ok": False,
                "error": (
                    f"Blocked before '{operation_name}': {len(dialogs)} visible Origin dialog(s) detected. "
                    "Inspect with get_origin_dialogs or close safely with dismiss_origin_dialogs."
                ),
                "dialogs": dialogs,
            }

    acquired = _worker_lock.acquire(timeout=COMMAND_WORKER_LOCK_WAIT_SECONDS)
    if not acquired:
        return {
            "ok": False,
            "error": (
                f"OriginPro worker is busy with a previous operation; cannot start '{operation_name}'. "
                "Wait for it to finish or inspect get_origin_state / get_origin_dialogs."
            ),
            "dialogs": get_origin_dialogs(),
        }

    result_box: dict[str, Any] = {}
    error_box: list[BaseException] = []
    started_event = threading.Event()
    finished_event = threading.Event()

    _get_com_worker().submit(fn, result_box, error_box, started_event, finished_event)
    finished = finished_event.wait(timeout=bound_timeout)

    if not finished:
        # Unknown-outcome lock hold: keep _worker_lock held until worker actually finishes
        def _reaper() -> None:
            try:
                finished_event.wait()
            finally:
                _worker_lock.release()

        threading.Thread(target=_reaper, name="originpro-mcp-reaper", daemon=True).start()
        return {
            "ok": False,
            "outcome_known": False,
            "operation_started": started_event.is_set(),
            "error": (
                f"Operation '{operation_name}' timed out after {bound_timeout:.1f}s. "
                "The worker lock remains held until Origin finishes to prevent overlapping calls."
            ),
            "dialogs": get_origin_dialogs(),
        }

    _worker_lock.release()

    if error_box:
        return {
            "ok": False,
            "error": redact_paths(str(error_box[0])),
            "dialogs": get_origin_dialogs(),
        }

    return result_box.get("value", {"ok": False, "error": "Worker returned no result."})


# ---------------------------------------------------------------------------
# High-level OriginPro operations
# ---------------------------------------------------------------------------

def origin_status() -> dict[str, Any]:
    """Read-only diagnostic status. Never launches OriginPro."""
    procs = list_origin_processes()
    dialogs = get_origin_dialogs()
    exe_path = find_origin_executable()
    op = _get_originpro()
    pc = _get_pythoncom()

    base_info: dict[str, Any] = {
        "ok": True,
        "running": bool(procs),
        "processes": procs,
        "dialogs": dialogs,
        "origin_exe": redact_paths(str(exe_path)) if exe_path else None,
        "originpro_available": op is not None,
        "originpro_error": redact_paths(_ORIGINPRO_IMPORT_ERROR) if _ORIGINPRO_IMPORT_ERROR else None,
        "pythoncom_available": pc is not None,
        "pythoncom_error": redact_paths(_PYTHONCOM_IMPORT_ERROR) if _PYTHONCOM_IMPORT_ERROR else None,
        "worker_busy": _worker_lock.locked(),
    }

    if not procs or op is None or dialogs or _worker_lock.locked():
        return base_info

    def _probe() -> dict[str, Any]:
        op = _attach_existing_origin()
        ver = op.org_ver()
        proj_path = op.get_lt_str("%X") + op.get_lt_str("%G")
        active_fld = ""
        try:
            active_fld = op.pe.search()
        except Exception:
            pass
        return {
            **base_info,
            "connected": True,
            "origin_version": ver,
            "project_path": proj_path,
            "active_folder": active_fld,
        }

    res = run_serialized("origin_status", _probe, timeout=8.0, check_dialogs_before=False)
    if res.get("ok"):
        return res
    base_info["connected"] = False
    base_info["probe_error"] = res.get("error")
    return base_info


def _launch_origin_detached(exe_path: Path, show: bool = True) -> None:
    """Launch Origin64.exe outside the current Windows Job Object when possible."""
    popen_kwargs: dict[str, Any] = {
        "stdin": subprocess.DEVNULL,
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
        "close_fds": True,
    }

    if show and os.name == "nt":
        # Hand off to desktop explorer.exe so Origin64.exe spawns outside any
        # strict KILL_ON_JOB_CLOSE Job Object owned by the MCP host.
        try:
            launcher = subprocess.Popen(["explorer.exe", str(exe_path)], **popen_kwargs)
            try:
                launcher.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                pass
            return
        except OSError:
            pass

    startupinfo_cls = getattr(subprocess, "STARTUPINFO", None)
    if startupinfo_cls is not None:
        startupinfo = startupinfo_cls()
        startupinfo.dwFlags |= getattr(subprocess, "STARTF_USESHOWWINDOW", 1)
        startupinfo.wShowWindow = 4 if show else 0  # SW_SHOWNOACTIVATE or SW_HIDE
    else:
        startupinfo = None

    base_flags = (
        getattr(subprocess, "DETACHED_PROCESS", 0)
        | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    )
    breakaway_flag = getattr(
        subprocess,
        "CREATE_BREAKAWAY_FROM_JOB",
        0x01000000 if os.name == "nt" else 0,
    )

    if breakaway_flag:
        try:
            subprocess.Popen(
                [str(exe_path)],
                **popen_kwargs,
                startupinfo=startupinfo,
                creationflags=base_flags | breakaway_flag,
            )
            return
        except OSError:
            pass

    subprocess.Popen(
        [str(exe_path)],
        **popen_kwargs,
        startupinfo=startupinfo,
        creationflags=base_flags,
    )


def ensure_origin(
    timeout: float = STARTUP_TIMEOUT_SECONDS,
    show: bool = True,
) -> dict[str, Any]:
    """Attach to running OriginPro or launch Origin64.exe without stealing focus."""
    bound_timeout = _clamp_timeout(timeout, STARTUP_TIMEOUT_SECONDS)
    deadline = time.monotonic() + bound_timeout

    exe_path = find_origin_executable()
    procs = list_origin_processes()
    launched = False

    if not procs:
        if exe_path is None or not exe_path.is_file():
            return {
                "ok": False,
                "error": (
                    "OriginPro is not running and Origin64.exe could not be found. "
                    "Set ORIGIN_PRO_EXE to the path of Origin64.exe."
                ),
            }

        _launch_origin_detached(exe_path, show=show)
        launched = True

        while time.monotonic() < deadline:
            procs = list_origin_processes()
            if procs:
                visible_proc = next((p for p in procs if p.get("main_hwnd")), None)
                if not show:
                    break
                if visible_proc is not None:
                    show_window_no_activate(visible_proc["main_hwnd"])
                    break
            remaining_sleep = deadline - time.monotonic()
            if remaining_sleep <= 0:
                break
            time.sleep(min(STARTUP_POLL_SECONDS, remaining_sleep))

        if not procs:
            return {
                "ok": False,
                "error": f"Launched {exe_path}, but OriginPro did not appear within {bound_timeout:.1f}s.",
            }

    headless_only = not launched and not any(p.get("visible") for p in procs)
    attach_deadline = min(deadline, time.monotonic() + 5.0) if headless_only else deadline

    def _attach() -> dict[str, Any]:
        last_err = ""
        while True:
            try:
                op = _attach_existing_origin()
                if show and not op.get_show():
                    op.set_show(True)
                visible = bool(op.get_show())
                current_procs = list_origin_processes() or procs
                visible_procs = [p for p in current_procs if p.get("visible")]
                target_proc = visible_procs[0] if visible_procs else current_procs[0]
                ver = op.org_ver()
                return {
                    "ok": True,
                    "launched": launched,
                    "visible": visible,
                    "pid": target_proc["pid"],
                    "origin_version": ver,
                    "project_path": op.get_lt_str("%X") + op.get_lt_str("%G"),
                    "active_folder": op.pe.search(),
                }
            except Exception as exc:
                last_err = str(exc)
                remaining_sleep = attach_deadline - time.monotonic()
                if remaining_sleep <= 0:
                    break
                time.sleep(min(STARTUP_POLL_SECONDS, remaining_sleep))
        return {"ok": False, "error": f"Could not attach to OriginPro COM server: {last_err}"}

    remaining_timeout = max(0.1, attach_deadline - time.monotonic())
    res = run_serialized("ensure_origin", _attach, timeout=remaining_timeout, check_dialogs_before=False)
    if not res.get("ok") and headless_only:
        current_procs = list_origin_processes() or procs
        if current_procs and not any(p.get("visible") for p in current_procs):
            headless_pids = [p["pid"] for p in current_procs]
            res["headless_pids"] = headless_pids
            res["error"] = (
                f"{res.get('error', 'Could not attach to OriginPro COM server.')} "
                f"Only headless/zombie OriginPro process(es) detected (PIDs: {headless_pids}); "
                "stop those headless process(es) and retry ensure_origin."
            )
    return res


def execute_labtalk(
    script: str,
    timeout: float | None = None,
    *,
    _preflight_checked: bool = False,
) -> dict[str, Any]:
    """Execute LabTalk script in OriginPro and return status."""
    if not isinstance(script, str) or not script.strip():
        return {"ok": False, "error": "script must be a non-empty LabTalk string."}
    if len(script.encode("utf-8")) > MAX_LABTALK_BYTES:
        return {"ok": False, "error": f"script exceeds {MAX_LABTALK_BYTES} UTF-8 bytes."}

    preflight_warning: str | None = None
    if not _preflight_checked:
        pf = check_labtalk_preflight(script)
        if not pf["allowed"]:
            return {
                "ok": False,
                "error": pf["message"],
                "preflight_findings": pf["findings"],
                "preflight_mode": pf["mode"],
            }
        if pf["message"]:
            preflight_warning = pf["message"]

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        ok = bool(op.lt_exec(script))
        payload: dict[str, Any] = {
            "ok": ok,
            "executed": True,
            "error": None if ok else "OriginPro reported LabTalk execution failure.",
        }
        if preflight_warning:
            payload["preflight_warning"] = preflight_warning
        return payload

    res = run_serialized("execute_labtalk", _op_fn, timeout=timeout)
    if preflight_warning and "preflight_warning" not in res:
        res["preflight_warning"] = preflight_warning
    return res


def run_xfunction(
    name: str,
    args: dict[str, Any] | None = None,
    flags: str = "",
    timeout: float | None = None,
) -> dict[str, Any]:
    """Invoke an Origin X-Function with named LabTalk parameters."""
    clean_name = (name or "").strip()
    if not _SAFE_XF_NAME_RE.match(clean_name):
        return {"ok": False, "error": f"Invalid X-Function name: '{name}'."}

    parts = [clean_name]
    if flags and flags.strip():
        parts.append(flags.strip())
    for k, v in (args or {}).items():
        key = str(k).strip()
        if not re.match(r"^[A-Za-z_][A-Za-z0-9_.]*$", key):
            return {"ok": False, "error": f"Invalid X-Function argument name: '{key}'."}
        if isinstance(v, bool):
            parts.append(f"{key}:={1 if v else 0}")
        elif isinstance(v, (int, float)):
            parts.append(f"{key}:={v}")
        else:
            sval = str(v)
            if _RANGE_EXPR_RE.match(sval) or _ANGLE_KEYWORD_RE.match(sval):
                parts.append(f"{key}:={sval}")
            else:
                escaped = sval.replace('"', '""')
                parts.append(f'{key}:="{escaped}"')

    cmd = " ".join(parts) + ";"
    pf = check_xfunction_preflight(clean_name, cmd)
    if not pf["allowed"]:
        return {
            "ok": False,
            "error": pf["message"],
            "command": cmd,
            "preflight_findings": pf["findings"],
            "preflight_mode": pf["mode"],
        }
    res = execute_labtalk(cmd, timeout=timeout, _preflight_checked=True)
    if pf["message"]:
        res["preflight_warning"] = pf["message"]
    res["command"] = cmd
    return res


def open_project(
    path: str,
    readonly: bool = False,
    ask_save: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Open an Origin project (.opju / .opj)."""
    file_path, scope_err = validate_path_in_allowed_dirs(path)
    if scope_err or file_path is None:
        return {"ok": False, "error": scope_err or "Invalid project path."}
    if not file_path.is_file():
        return {"ok": False, "error": f"File not found: {redact_paths(str(file_path))}"}
    if file_path.suffix.lower() not in _PROJECT_EXTENSIONS:
        return {
            "ok": False,
            "error": f"Unsupported extension '{file_path.suffix}'. Expected one of {sorted(_PROJECT_EXTENSIONS)}.",
        }

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        ok = bool(op.open(str(file_path), readonly=readonly, asksave=ask_save))
        return {
            "ok": ok,
            "path": redact_paths(str(file_path)),
            "readonly": readonly,
            "error": None if ok else f"OriginPro failed to open {redact_paths(str(file_path))}",
        }

    return run_serialized("open_project", _op_fn, timeout=timeout or 60.0)


def save_project(
    path: str = "",
    overwrite: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Save current Origin project (or Save As to a given .opju path)."""
    target = ""
    if path and path.strip():
        p, scope_err = validate_path_in_allowed_dirs(path)
        if scope_err or p is None:
            return {"ok": False, "error": scope_err or "Invalid save path."}
        if p.suffix.lower() not in (".opju", ".opj"):
            return {"ok": False, "error": "Save path must end with .opju or .opj."}
        if p.exists() and not overwrite:
            return {
                "ok": False,
                "error": (
                    f"Refusing to overwrite existing project file '{p.name}'. "
                    "Pass overwrite=True to replace it or choose a new filename."
                ),
            }
        p.parent.mkdir(parents=True, exist_ok=True)
        target = str(p)

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        ok = bool(op.save(target))
        current = op.get_lt_str("%X") + op.get_lt_str("%G")
        return {
            "ok": ok,
            "saved_path": redact_paths(target or current),
            "error": None if ok else "OriginPro failed to save the project.",
        }

    return run_serialized("save_project", _op_fn, timeout=timeout or 60.0)


def _validate_import_file(path: str) -> tuple[Path | None, str | None]:
    file_path, scope_err = validate_path_in_allowed_dirs(path)
    if scope_err or file_path is None:
        return None, scope_err or "Invalid import path."
    if not file_path.is_file():
        return None, f"File not found: {redact_paths(str(file_path))}"
    if file_path.suffix.lower() not in _IMPORT_EXTENSIONS:
        return (
            None,
            f"Unsupported file extension '{file_path.suffix}'. Expected {sorted(_IMPORT_EXTENSIONS)}.",
        )
    size = file_path.stat().st_size
    if size > MAX_IMPORT_FILE_BYTES:
        return None, f"File exceeds {MAX_IMPORT_FILE_BYTES} bytes limit."
    return file_path, None


def _natural_sort_key(path: Path) -> list[Any]:
    """Return a natural sort key splitting numeric substrings as integers."""
    parts = re.split(r"(\d+)", path.name.lower())
    return [int(part) if part.isdigit() else part for part in parts]


def _normalize_import_dtype(dtype: str) -> tuple[str | None, str | None]:
    norm = (dtype or "double").strip().lower()
    if norm not in {"double", "float", "auto"}:
        return None, f"Unsupported dtype '{dtype}'. Expected 'double', 'float', or 'auto'."
    return norm, None


def import_delimited_text(
    path: str,
    book_name: str = "",
    sheet_name: str = "",
    dtype: str = "double",
    keep_dc: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Validate and import a delimited text file (CSV/TSV/TXT) into an Origin worksheet."""
    file_path, err = _validate_import_file(path)
    if err or file_path is None:
        return {"ok": False, "error": err or "Invalid import path."}
    dtype_norm, dtype_err = _normalize_import_dtype(dtype)
    if dtype_err or dtype_norm is None:
        return {"ok": False, "error": dtype_err or "Invalid dtype."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        if book_name:
            wb = op.find_book("w", book_name)
            if wb is None:
                wb = op.new_book("w", book_name)
            wks = wb[sheet_name] if sheet_name else wb[0]
        else:
            wks = op.new_sheet("w")
            wb = wks.get_book()

        wks.from_file(str(file_path), keep_DC=bool(keep_dc))
        if dtype_norm == "float":
            wks.lt_exec(
                "loop(ii, 1, wks.ncols) { if(wks.col$(ii).format == 1) wks.col$(ii).numerictype = 2; }"
            )
        return {
            "ok": True,
            "book": wb.name,
            "book_long_name": wb.lname,
            "sheet": wks.name,
            "rows": int(wks.rows),
            "cols": int(wks.cols),
            "dtype": dtype_norm,
            "keep_dc": bool(keep_dc),
            "source_file": str(file_path),
        }

    return run_serialized("import_delimited_text", _op_fn, timeout=timeout or 60.0)


def import_multiple_files(
    paths: list[str] | None = None,
    book_name: str = "",
    shared_x: bool = True,
    baseline_path: str = "",
    folder: str = "",
    pattern: str = "*.txt",
    dtype: str = "double",
    keep_dc: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Import multiple delimited text files into one Origin workbook with optional baseline subtraction."""
    dtype_norm, dtype_err = _normalize_import_dtype(dtype)
    if dtype_err or dtype_norm is None:
        return {"ok": False, "error": dtype_err or "Invalid dtype."}

    raw_paths = list(paths or [])
    folder_str = folder.strip()
    if raw_paths and folder_str:
        return {"ok": False, "error": "Specify either paths or folder, not both."}
    if not raw_paths and not folder_str:
        return {"ok": False, "error": "Provide either non-empty paths or a folder path."}

    base_file: Path | None = None
    if baseline_path.strip():
        base_file, base_err = _validate_import_file(baseline_path)
        if base_err or base_file is None:
            return {"ok": False, "error": base_err or f"Invalid baseline path: {baseline_path}"}

    file_paths: list[Path] = []
    if folder_str:
        folder_path, scope_err = validate_path_in_allowed_dirs(folder_str)
        if scope_err or folder_path is None:
            return {"ok": False, "error": scope_err or "Invalid folder path."}
        if not folder_path.is_dir():
            return {"ok": False, "error": f"Folder not found: {redact_paths(str(folder_path))}"}
        pat = pattern.strip() or "*.txt"
        candidates = sorted(
            (p for p in folder_path.iterdir() if p.is_file() and fnmatch.fnmatch(p.name, pat)),
            key=_natural_sort_key,
        )
        if base_file is not None:
            candidates = [p for p in candidates if p.resolve() != base_file]
        if not candidates:
            return {"ok": False, "error": f"No files matching '{pat}' found in {folder_path}"}
        for cand in candidates:
            fp, err = _validate_import_file(str(cand))
            if err or fp is None:
                return {"ok": False, "error": err or f"Invalid import path: {cand}"}
            file_paths.append(fp)
    else:
        for raw in raw_paths:
            fp, err = _validate_import_file(raw)
            if err or fp is None:
                return {"ok": False, "error": err or f"Invalid import path: {raw}"}
            file_paths.append(fp)

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        if book_name:
            wb = op.find_book("w", book_name)
            if wb is None:
                wb = op.new_book("w", book_name)
            wks = wb[0]
        else:
            wks = op.new_sheet("w")
            wb = wks.get_book()

        wks.from_file(str(file_paths[0]), keep_DC=bool(keep_dc))
        wks.set_label(1, file_paths[0].stem, "L")
        y_col_indices = [1]

        for idx, fp in enumerate(file_paths[1:], start=1):
            tmp_wks = wb.add_sheet(f"_tmp_import_{idx}")
            try:
                tmp_wks.from_file(str(fp), keep_DC=False)
                target_col = int(wks.cols)
                if shared_x:
                    wks.cols = target_col + 1
                    wks.from_list(target_col, tmp_wks.to_list(1), lname=fp.stem, axis="Y")
                    y_col_indices.append(target_col)
                else:
                    wks.cols = target_col + 2
                    wks.from_list(target_col, tmp_wks.to_list(0), lname=f"{fp.stem}_X", axis="X")
                    wks.from_list(target_col + 1, tmp_wks.to_list(1), lname=fp.stem, axis="Y")
                    y_col_indices.append(target_col + 1)
            finally:
                tmp_wks.destroy()

        if base_file is not None:
            base_wks = wb.add_sheet("_baseline_tmp")
            try:
                base_wks.from_file(str(base_file), keep_DC=False)
                for col_idx in y_col_indices:
                    col_1based = col_idx + 1
                    op.lt_exec(
                        f'range _r_tgt = [{wb.name}]"{wks.name}"!{col_1based}; '
                        f'range _r_base = [{wb.name}]"{base_wks.name}"!2; '
                        "_r_tgt -= _r_base;"
                    )
            finally:
                base_wks.destroy()

        if dtype_norm == "float":
            for col_idx in y_col_indices:
                col_1based = col_idx + 1
                wks.lt_exec(f"wks.col{col_1based}.numerictype = 2;")

        return {
            "ok": True,
            "book": wb.name,
            "book_long_name": wb.lname,
            "sheet": wks.name,
            "rows": int(wks.rows),
            "cols": int(wks.cols),
            "files_imported": [str(fp) for fp in file_paths],
            "file_stems": [fp.stem for fp in file_paths],
            "shared_x": bool(shared_x),
            "dtype": dtype_norm,
            "keep_dc": bool(keep_dc),
            "baseline_subtracted": bool(base_file),
            "baseline_file": str(base_file) if base_file else None,
        }

    return run_serialized("import_multiple_files", _op_fn, timeout=timeout or 90.0)


def inspect_project(max_depth: int = 5, max_folders: int = 100) -> dict[str, Any]:
    """Single-shot Project Explorer hierarchy + open windows + project metadata."""
    max_depth = max(1, min(int(max_depth), 10))
    max_folders = max(1, min(int(max_folders), 200))

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        proj_dir = op.get_lt_str("%X")
        proj_file = op.get_lt_str("%G")
        active_folder = op.pe.search()

        folders_visited = 0

        def _walk_folder(folder_obj: Any, depth: int) -> dict[str, Any]:
            nonlocal folders_visited
            folders_visited += 1
            path_str = getattr(folder_obj, "Path", "")
            if callable(path_str):
                path_str = path_str()
            pages_list = []
            try:
                for pg in folder_obj.PageBases():
                    pages_list.append(
                        {
                            "name": pg.GetName(),
                            "long_name": pg.GetLongName(),
                            "type": pg.GetType(),
                        }
                    )
            except Exception:
                pass

            subfolders = []
            if depth < max_depth and folders_visited < max_folders:
                try:
                    sub_coll = folder_obj.Folders
                    for sub in sub_coll:
                        if folders_visited >= max_folders:
                            break
                        subfolders.append(_walk_folder(sub, depth + 1))
                except Exception:
                    pass

            return {
                "path": str(path_str),
                "pages": pages_list,
                "subfolders": subfolders,
            }

        root = op.pe.root_folder()
        tree = _walk_folder(root.obj, 1)

        windows = {
            "workbooks": [{"name": b.name, "long_name": b.lname} for b in op.pages("w")],
            "graphs": [{"name": g.name, "long_name": g.lname} for g in op.pages("g")],
            "matrices": [{"name": m.name, "long_name": m.lname} for m in op.pages("m")],
        }
        return {
            "ok": True,
            "origin_version": op.org_ver(),
            "project_dir": proj_dir,
            "project_file": proj_file,
            "active_folder": active_folder,
            "folders_visited": folders_visited,
            "folder_tree": tree,
            "windows": windows,
        }

    return run_serialized("inspect_project", _op_fn)


def list_workbooks(include_sheets: bool = True) -> dict[str, Any]:
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        books = []
        for wb in op.pages("w"):
            entry: dict[str, Any] = {
                "name": wb.name,
                "long_name": wb.lname,
            }
            if include_sheets:
                sheets = []
                for wks in wb:
                    sheets.append(
                        {
                            "name": wks.name,
                            "rows": int(wks.rows),
                            "cols": int(wks.cols),
                        }
                    )
                entry["sheets"] = sheets
            books.append(entry)
        return {"ok": True, "count": len(books), "workbooks": books}

    return run_serialized("list_workbooks", _op_fn)


def _resolve_worksheet(op: Any, book: str = "", sheet: str | int = 0) -> Any:
    if book:
        wb = op.find_book("w", book)
        if wb is None:
            raise ValueError(f"Workbook '{book}' not found.")
        return wb[sheet]
    wks = op.find_sheet("w")
    if wks is None:
        raise ValueError("No active worksheet found.")
    return wks


def list_columns(book: str = "", sheet: str | int = 0) -> dict[str, Any]:
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        cols = []
        for idx in range(int(wks.cols)):
            cobj = wks.obj[idx]
            cols.append(
                {
                    "index": idx,
                    "short_name": cobj.GetName(),
                    "long_name": cobj.GetLongName(),
                    "units": cobj.GetUnits(),
                    "comments": cobj.GetComments(),
                    "type": cobj.GetType(),
                }
            )
        return {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "rows": int(wks.rows),
            "cols": len(cols),
            "columns": cols,
        }

    return run_serialized("list_columns", _op_fn)


def get_column_data(
    col: str | int = 0,
    book: str = "",
    sheet: str | int = 0,
    start: int = 0,
    max_points: int = 1000,
) -> dict[str, Any]:
    """Paginated reader for a worksheet column, bounded by ORIGIN_MAX_ROWS / ORIGIN_MAX_CELLS."""
    start = max(0, int(start))
    effective_cap = min(MAX_COLUMN_POINTS, get_max_rows(), get_max_cells())
    requested = max(1, int(max_points))
    bound_points = min(requested, effective_cap)
    capped = requested > effective_cap

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        raw = wks.to_list(col)
        total = len(raw)
        sliced = [_sanitize_json_value(v) for v in raw[start : start + bound_points]]
        next_start = start + len(sliced) if start + len(sliced) < total else None
        payload: dict[str, Any] = {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "column": col,
            "start": start,
            "returned": len(sliced),
            "total_points": total,
            "next_start": next_start,
            "data": sliced,
        }
        if capped:
            payload["capped_by_limit"] = effective_cap
        return payload

    return run_serialized("get_column_data", _op_fn)


def set_column_data(
    data: list[Any],
    col: str | int = 0,
    book: str = "",
    sheet: str | int = 0,
    long_name: str = "",
    units: str = "",
    comments: str = "",
    axis: str = "",
    create_if_missing: bool = True,
) -> dict[str, Any]:
    """Write numeric or string data and optional metadata to an Origin worksheet column."""
    if not isinstance(data, list):
        return {"ok": False, "error": "data must be a list."}
    if len(data) > 1_000_000:
        return {"ok": False, "error": "data exceeds 1,000,000 rows limit."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        if book:
            wb = op.find_book("w", book)
            if wb is None:
                if not create_if_missing:
                    raise ValueError(f"Workbook '{book}' not found.")
                wb = op.new_book("w", book)
            wks = wb[sheet]
        else:
            wks = op.find_sheet("w")
            if wks is None:
                if not create_if_missing:
                    raise ValueError("No active worksheet found.")
                wks = op.new_sheet("w")
            wb = wks.get_book()

        wks.from_list(
            col,
            data,
            lname=long_name,
            units=units,
            comments=comments,
            axis=axis,
        )
        return {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "column": col,
            "rows_written": len(data),
        }

    return run_serialized("set_column_data", _op_fn)


def read_variable(name: str, as_string: bool = False) -> dict[str, Any]:
    """Read a LabTalk numeric or string variable (or expression)."""
    clean = (name or "").strip()
    if not clean or not _SAFE_VAR_NAME_RE.match(clean):
        return {"ok": False, "error": f"Invalid LabTalk variable name: '{name}'."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        if as_string or clean.endswith("$") or clean.startswith("%"):
            val = op.get_lt_str(clean)
            return {"ok": True, "name": clean, "type": "string", "value": val}
        val = _sanitize_json_value(op.lt_float(clean))
        return {"ok": True, "name": clean, "type": "number", "value": val}

    return run_serialized("read_variable", _op_fn)


def list_windows(window_type: str = "all", match: str = "*") -> dict[str, Any]:
    """List open Origin pages filtered by type (all|workbook|graph|matrix|image) and wildcard."""
    type_map = {"workbook": "w", "graph": "g", "matrix": "m", "image": "i"}
    if window_type != "all" and window_type not in type_map:
        return {
            "ok": False,
            "error": "window_type must be one of: all, workbook, graph, matrix, image.",
        }

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        t_arg = "" if window_type == "all" else type_map[window_type]
        items = []
        for pg in op.pages(t_arg):
            if fnmatch.fnmatch(pg.name, match) or fnmatch.fnmatch(pg.lname or "", match):
                items.append(
                    {
                        "name": pg.name,
                        "long_name": pg.lname,
                        "class": type(pg).__name__,
                    }
                )
        return {"ok": True, "count": len(items), "windows": items}

    return run_serialized("list_windows", _op_fn)


def capture_window(
    graph_name: str = "",
    width: int = 1200,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Export an Origin graph page as PNG and return base64 bytes + metadata."""
    width = max(200, min(int(width), 4096))

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        gp = op.find_graph(graph_name) if graph_name else op.find_graph()
        if gp is None:
            raise ValueError(
                f"Graph '{graph_name}' not found." if graph_name else "No active graph found."
            )
        with tempfile.TemporaryDirectory(prefix="originpro_mcp_cap_") as tmpdir:
            out_path = Path(tmpdir) / f"{gp.name}.png"
            exported = gp.save_fig(str(out_path), type="png", replace=True, width=width)
            target = Path(exported) if exported and Path(exported).is_file() else out_path
            if not target.is_file():
                raise RuntimeError(f"OriginPro did not produce exported PNG at {out_path}")
            raw = target.read_bytes()
            if len(raw) > MAX_CAPTURE_IMAGE_BYTES:
                raise RuntimeError(f"Captured PNG exceeds {MAX_CAPTURE_IMAGE_BYTES} bytes.")
            return {
                "ok": True,
                "graph": gp.name,
                "long_name": gp.lname,
                "width_requested": width,
                "bytes": len(raw),
                "image_base64": base64.b64encode(raw).decode("ascii"),
            }

    return run_serialized("capture_window", _op_fn, timeout=timeout or 45.0)


def copy_graph_ole(
    graph_name: str = "",
    ratio: int = 100,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Copy an OriginPro graph page to the Windows clipboard as an editable OLE object."""
    bound_ratio = max(10, min(int(ratio), 400))

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        gp = op.find_graph(graph_name) if graph_name else op.find_graph()
        if gp is None:
            raise ValueError(
                f"Graph '{graph_name}' not found." if graph_name else "No active graph found."
            )
        gp.copy_page("OLE", ratio=bound_ratio)
        return {
            "ok": True,
            "graph": gp.name,
            "long_name": gp.lname,
            "format": "OLE",
            "ratio": bound_ratio,
        }

    return run_serialized("copy_graph_ole", _op_fn, timeout=timeout or 30.0)


def get_system_information() -> dict[str, Any]:
    """Return OriginPro version, Python/originpro environment, and host OS details."""
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        return {
            "ok": True,
            "origin_version": op.org_ver(),
            "origin_program_folder": op.path("e"),
            "origin_user_files_folder": op.path("u"),
            "project_dir": op.get_lt_str("%X"),
            "project_file": op.get_lt_str("%G"),
            "active_folder": op.pe.search(),
            "python_version": sys.version.split()[0],
            "platform": platform.platform(),
            "cpu_count": os.cpu_count(),
        }

    return run_serialized("get_system_information", _op_fn)


def list_notes() -> dict[str, Any]:
    """List Notes windows via LabTalk doc -e N."""
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        op.lt_exec('string __mcp_notes$ = ""; doc -e N { __mcp_notes$ = __mcp_notes$ + "%H|"; };')
        raw = op.get_lt_str("__mcp_notes$")
        names = [n for n in raw.split("|") if n]
        return {"ok": True, "count": len(names), "notes": names}

    return run_serialized("list_notes", _op_fn)


def read_note(name: str = "") -> dict[str, Any]:
    """Read text content of a Notes window."""
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        nt = op.find_notes(name) if name else op.find_notes()
        if nt is None:
            raise ValueError(f"Notes window '{name}' not found." if name else "No active Notes window.")
        return {
            "ok": True,
            "name": nt.name,
            "syntax": nt.syntax,
            "text": nt.text,
        }

    return run_serialized("read_note", _op_fn)


def write_note(
    text: str,
    name: str = "",
    append: bool = False,
    syntax: int | None = None,
) -> dict[str, Any]:
    """Create or update an Origin Notes window."""
    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        nt = op.find_notes(name) if name else None
        created = False
        if nt is None:
            nt = op.new_notes(name)
            created = True
        if append and not created:
            nt.append(text)
        else:
            nt.text = text
        if syntax is not None:
            nt.syntax = int(syntax)
        return {
            "ok": True,
            "name": nt.name,
            "created": created,
            "chars": len(nt.text),
        }

    return run_serialized("write_note", _op_fn)


def _collect_xy_series(
    wks: Any,
    x_col: str | int,
    y_cols: list[str | int],
) -> list[tuple[list[float], list[float]]]:
    """Extract finite numeric (x, y) series pairs from a worksheet for legend placement."""
    series: list[tuple[list[float], list[float]]] = []
    try:
        raw_x = wks.to_list(x_col)
        if not isinstance(raw_x, (list, tuple)):
            return series
        for y_col in y_cols:
            raw_y = wks.to_list(y_col)
            if not isinstance(raw_y, (list, tuple)):
                continue
            xs: list[float] = []
            ys: list[float] = []
            for xv, yv in zip(raw_x, raw_y):
                if isinstance(xv, bool) or isinstance(yv, bool):
                    continue
                if isinstance(xv, (int, float)) and isinstance(yv, (int, float)):
                    xf = float(xv)
                    yf = float(yv)
                    if math.isfinite(xf) and math.isfinite(yf):
                        xs.append(xf)
                        ys.append(yf)
            if xs:
                series.append((xs, ys))
    except Exception:
        pass
    return series


def _choose_legend_corner(
    x_lo: float,
    x_hi: float,
    y_lo: float,
    y_hi: float,
    dx: float,
    dy: float,
    xy_series: list[tuple[list[float], list[float]]],
) -> tuple[str, float, float]:
    """Pick the clearest inner corner inside the axis box for the legend."""
    x_span = x_hi - x_lo
    y_span = y_hi - y_lo
    eff_dx = min(max(dx, 0.18 * x_span), 0.85 * x_span)
    eff_dy = min(max(dy, 0.14 * y_span), 0.85 * y_span)
    pad_x = min(0.04 * x_span, max(0.0, (x_span - eff_dx) * 0.45))
    pad_y = min(0.05 * y_span, max(0.0, (y_span - eff_dy) * 0.45))

    candidates = [
        ("top-right", x_hi - pad_x - eff_dx / 2.0, y_hi - pad_y - eff_dy / 2.0, 1, 1),
        ("top-left", x_lo + pad_x + eff_dx / 2.0, y_hi - pad_y - eff_dy / 2.0, -1, 1),
        ("bottom-right", x_hi - pad_x - eff_dx / 2.0, y_lo + pad_y + eff_dy / 2.0, 1, -1),
        ("bottom-left", x_lo + pad_x + eff_dx / 2.0, y_lo + pad_y + eff_dy / 2.0, -1, -1),
    ]

    norm_points: list[tuple[float, float]] = []
    for xs, ys in xy_series:
        pts = [((x - x_lo) / x_span, (y - y_lo) / y_span) for x, y in zip(xs, ys)]
        norm_points.extend(pts)
        # Include segment midpoints so sparse lines crossing a corner are penalized too.
        for i in range(len(pts) - 1):
            norm_points.append(((pts[i][0] + pts[i + 1][0]) * 0.5, (pts[i][1] + pts[i + 1][1]) * 0.5))

    best_score: tuple[int, int, int] | None = None
    best_choice = (candidates[0][0], candidates[0][1], candidates[0][2])
    margin = 0.03
    for pref_idx, (name, cx, cy, qx_sign, qy_sign) in enumerate(candidates):
        bx0 = ((cx - eff_dx / 2.0) - x_lo) / x_span - margin
        bx1 = ((cx + eff_dx / 2.0) - x_lo) / x_span + margin
        by0 = ((cy - eff_dy / 2.0) - y_lo) / y_span - margin
        by1 = ((cy + eff_dy / 2.0) - y_lo) / y_span + margin

        box_hits = 0
        quad_hits = 0
        for nx, ny in norm_points:
            if bx0 <= nx <= bx1 and by0 <= ny <= by1:
                box_hits += 1
            in_qx = nx >= 0.5 if qx_sign > 0 else nx <= 0.5
            in_qy = ny >= 0.5 if qy_sign > 0 else ny <= 0.5
            if in_qx and in_qy:
                quad_hits += 1

        score = (box_hits, quad_hits, pref_idx)
        if best_score is None or score < best_score:
            best_score = score
            best_choice = (name, cx, cy)

    return best_choice


_VALID_PALETTE_MODES = frozenset({"auto", "sequential", "categorical", "none"})


def _resolve_plot_colors(
    palettes: dict[str, Any],
    count: int,
    plot_type: str | int,
    palette: str,
) -> list[tuple[int, int, int]]:
    if count <= 0 or palette == "none":
        return []
    use_sequential = palette == "sequential" or (
        palette == "auto" and plot_type == "l" and count > 1
    )
    if use_sequential:
        seq_stops = palettes.get("sequential_spectra") or []
        return sample_palette(list(seq_stops), count)
    cat_stops = palettes.get("categorical_traces") or ["#000000"]
    return [hex_to_rgb(cat_stops[i % len(cat_stops)]) for i in range(count)]


def _apply_default_graph_style(
    op: Any,
    gl: Any,
    xy_series: list[tuple[list[float], list[float]]] | None = None,
    plot_type: str | int = "l",
    palette: str = "auto",
) -> None:
    """Apply publication-quality default styling from user preferences to a 2D graph layer."""
    prefs = get_user_preferences()
    fig = prefs.get("figure_defaults", {})
    palettes = prefs.get("color_palettes", {})

    show_top_right = bool(fig.get("show_top_right_axes", True))
    top_right_ticks = bool(fig.get("top_right_ticks", False))
    axis_mode = 3 if show_top_right else 1
    tick_mode = 1 if top_right_ticks else 0

    gl.set_int("x.showAxes", axis_mode)
    gl.set_int("y.showAxes", axis_mode)
    gl.set_int("x2.ticks", tick_mode)
    gl.set_int("y2.ticks", tick_mode)
    gl.set_int("x.showLabels", 1)
    gl.set_int("y.showLabels", 1)

    tick_pt = int(fig.get("axis_tick_font_size", 26))
    title_pt = int(fig.get("axis_title_font_size", 31))
    gl.set_int("x.label.pt", tick_pt)
    gl.set_int("y.label.pt", tick_pt)
    for lbl_name in ("xb", "yl"):
        lbl = gl.label(lbl_name)
        if lbl is not None:
            lbl.set_int("fsize", title_pt)

    line_width = float(fig.get("line_width", 3.0))
    symbol_kind = int(fig.get("symbol_kind", 20))
    symbol_interior = int(fig.get("symbol_interior", 0))
    symbol_size = int(fig.get("symbol_size", 12))

    plots = list(gl.plot_list())
    colors = _resolve_plot_colors(palettes, len(plots), plot_type, palette)
    for idx, dp in enumerate(plots):
        dp.set_float("line.width", line_width)
        dp.symbol_kind = symbol_kind
        dp.symbol_interior = symbol_interior
        dp.symbol_size = symbol_size
        if idx < len(colors):
            dp.color = colors[idx]

    lgnd = gl.label("Legend")
    if lgnd is None:
        return
    lgnd.set_int("fsize", int(fig.get("legend_font_size", 31)))
    lgnd.set_int("showframe", 1 if fig.get("legend_frame", False) else 0)
    lgnd.set_int("background", 0)
    lgnd.set_int("attach", 2)
    try:
        op.lt_exec("doc -uw;")
    except Exception:
        pass

    if not fig.get("legend_auto_place", True):
        return

    try:
        xlim = gl.xlim
        ylim = gl.ylim
        x_from, x_to = float(xlim[0]), float(xlim[1])
        y_from, y_to = float(ylim[0]), float(ylim[1])
    except Exception:
        return

    x_lo, x_hi = min(x_from, x_to), max(x_from, x_to)
    y_lo, y_hi = min(y_from, y_to), max(y_from, y_to)
    x_span = x_hi - x_lo
    y_span = y_hi - y_lo
    if not (math.isfinite(x_span) and math.isfinite(y_span) and x_span > 0 and y_span > 0):
        return

    try:
        raw_dx = float(lgnd.get_float("dx"))
    except Exception:
        raw_dx = 0.0
    try:
        raw_dy = float(lgnd.get_float("dy"))
    except Exception:
        raw_dy = 0.0

    dx = raw_dx if math.isfinite(raw_dx) and raw_dx > 0 else 0.25 * x_span
    dy = raw_dy if math.isfinite(raw_dy) and raw_dy > 0 else 0.14 * y_span
    _, cx, cy = _choose_legend_corner(x_lo, x_hi, y_lo, y_hi, dx, dy, xy_series or [])
    lgnd.set_float("x", cx)
    lgnd.set_float("y", cy)


def create_graph(
    book: str = "",
    sheet: str | int = 0,
    x_col: str | int = 0,
    y_cols: list[str | int] | None = None,
    plot_type: str | int = "l",
    template: str = "",
    long_name: str = "",
    x_title: str = "",
    y_title: str = "",
    apply_default_style: bool = True,
    palette: str = "auto",
    timeout: float | None = None,
) -> dict[str, Any]:
    """Create a graph page from worksheet columns, rescale, and optionally apply default styling."""
    target_y_cols = [1] if y_cols is None else list(y_cols)
    if not target_y_cols:
        return {"ok": False, "error": "y_cols must contain at least one column."}
    if isinstance(plot_type, str):
        if plot_type not in _VALID_PLOT_TYPES:
            return {
                "ok": False,
                "error": f"Invalid plot_type '{plot_type}'. Expected one of {sorted(_VALID_PLOT_TYPES)} or an integer type code.",
            }
    elif not isinstance(plot_type, int):
        return {"ok": False, "error": "plot_type must be a string or integer."}
    if palette not in _VALID_PALETTE_MODES:
        return {
            "ok": False,
            "error": f"Invalid palette '{palette}'. Expected one of {sorted(_VALID_PALETTE_MODES)}.",
        }

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        gp = op.new_graph(lname=long_name, template=template)
        if gp is None:
            raise RuntimeError("OriginPro failed to create a new graph page.")
        gl = gp[0]
        for y_col in target_y_cols:
            dp = gl.add_plot(wks, coly=y_col, colx=x_col, type=plot_type)
            if dp is None:
                raise RuntimeError(f"Failed to add plot for x={x_col!r}, y={y_col!r}.")
        gl.rescale()
        if x_title:
            gl.axis("x").title = x_title
        if y_title:
            gl.axis("y").title = y_title
        if apply_default_style:
            xy_series = _collect_xy_series(wks, x_col, target_y_cols)
            _apply_default_graph_style(
                op,
                gl,
                xy_series=xy_series,
                plot_type=plot_type,
                palette=palette,
            )
        return {
            "ok": True,
            "graph": gp.name,
            "long_name": gp.lname,
            "book": wb.name,
            "sheet": wks.name,
            "layer_count": len(list(gp)),
            "plot_count": len(gl.plot_list()),
            "default_style_applied": bool(apply_default_style),
            "palette": palette if apply_default_style else "none",
        }

    return run_serialized("create_graph", _op_fn, timeout=timeout or 45.0)


def _inspect_axis(gl: Any, ax_name: str) -> dict[str, Any]:
    ax = gl.axis(ax_name)
    raw_scale = ax.scale
    if isinstance(raw_scale, str) and not raw_scale.isdigit():
        name_to_code = {v: k for k, v in _AXIS_SCALE_NAMES.items()}
        scale_code = name_to_code.get(raw_scale.lower(), 1)
        scale_name = raw_scale.lower()
    else:
        scale_code = int(raw_scale)
        scale_name = _AXIS_SCALE_NAMES.get(scale_code, str(scale_code))
    return {
        "title": ax.title,
        "limits": [_sanitize_json_value(v) for v in ax.limits],
        "scale_code": scale_code,
        "scale": scale_name,
    }


def inspect_graph(graph_name: str = "") -> dict[str, Any]:
    """Inspect a graph page's layers, x/y axes (limits, scale type, titles), and plotted datasets."""

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        gp = op.find_graph(graph_name) if graph_name else op.find_graph()
        if gp is None:
            raise ValueError(
                f"Graph '{graph_name}' not found." if graph_name else "No active graph found."
            )
        layers: list[dict[str, Any]] = []
        for idx, gl in enumerate(gp):
            plots: list[dict[str, Any]] = []
            for p_idx, p in enumerate(gl.plot_list()):
                plot_entry: dict[str, Any] = {
                    "index": p_idx,
                    "name": p.name,
                    "range": p.lt_range(),
                }
                try:
                    plot_entry["color"] = list(p.color)
                except Exception:
                    pass
                plots.append(plot_entry)

            layers.append(
                {
                    "index": idx,
                    "name": gl.name,
                    "range": gl.lt_range(),
                    "x_axis": _inspect_axis(gl, "x"),
                    "y_axis": _inspect_axis(gl, "y"),
                    "plot_count": len(plots),
                    "plots": plots,
                }
            )
        return {
            "ok": True,
            "graph": gp.name,
            "long_name": gp.lname,
            "layer_count": len(layers),
            "layers": layers,
        }

    return run_serialized("inspect_graph", _op_fn)


def _pick_stat(stats: dict[str, Any], *keys: str) -> Any:
    for key in keys:
        if key in stats:
            return _sanitize_json_value(stats[key])
    return None


def linear_fit(
    book: str = "",
    sheet: str | int = 0,
    x_col: str | int = 0,
    y_col: str | int = 1,
    fix_intercept: float | None = None,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Run linear regression via originpro.LinearFit and return structured parameters & statistics."""

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        lr = op.LinearFit()
        lr.set_data(wks, x_col, y_col)
        if fix_intercept is not None:
            lr.fix_intercept(float(fix_intercept))
        raw = lr.result() or {}

        params = raw.get("Parameters") if isinstance(raw.get("Parameters"), dict) else {}
        slope_node = params.get("Slope") if isinstance(params.get("Slope"), dict) else {}
        intercept_node = params.get("Intercept") if isinstance(params.get("Intercept"), dict) else {}

        stats: dict[str, Any] = {}
        for section_name in ("RegStats", "Statistics", "ANOVA"):
            sec = raw.get(section_name)
            if isinstance(sec, dict):
                for key, val in sec.items():
                    if isinstance(val, dict):
                        stats.update(val)
                    else:
                        stats[key] = val

        return {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "x_col": x_col,
            "y_col": y_col,
            "fixed_intercept": fix_intercept,
            "slope": _sanitize_json_value(slope_node.get("Value")),
            "slope_err": _sanitize_json_value(slope_node.get("Error")),
            "intercept": _sanitize_json_value(intercept_node.get("Value")),
            "intercept_err": _sanitize_json_value(intercept_node.get("Error")),
            "r_squared": _pick_stat(stats, "RSqCOD", "R-Square (COD)", "RSq", "R2"),
            "adj_r_squared": _pick_stat(stats, "AdjRSq", "Adj. R-Square"),
            "residual_sum_of_squares": _pick_stat(stats, "RSS", "SSR", "Residual Sum of Squares"),
            "pearson_r": _pick_stat(stats, "PearsonR", "Pearson's r", "Correlation", "Rvalue"),
            "n_points": _pick_stat(stats, "N", "Points", "Number of Points"),
            "dof": _pick_stat(stats, "DOF", "Degrees of Freedom"),
            "details": _sanitize_json_value(raw),
        }

    return run_serialized("linear_fit", _op_fn, timeout=timeout or 45.0)


def _validate_axis_scale(scale: str | int | None, axis_label: str) -> str | None:
    if scale is None:
        return None
    if isinstance(scale, bool):
        return f"{axis_label}_scale must be a scale name or integer code (1-9)."
    if isinstance(scale, int):
        if scale not in _AXIS_SCALE_NAMES:
            return f"{axis_label}_scale code {scale} is invalid; expected 1-9."
        return None
    if isinstance(scale, str):
        if scale not in _AXIS_SCALE_CODES:
            return f"{axis_label}_scale '{scale}' is invalid; expected one of {sorted(_AXIS_SCALE_CODES)}."
        return None
    return f"{axis_label}_scale must be a string or integer."


def set_graph_axes(
    graph_name: str = "",
    layer: int = 0,
    x_from: float | None = None,
    x_to: float | None = None,
    x_step: float | None = None,
    y_from: float | None = None,
    y_to: float | None = None,
    y_step: float | None = None,
    x_scale: str | int | None = None,
    y_scale: str | int | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    rescale: bool = False,
) -> dict[str, Any]:
    """Modify axis limits, scale types, and titles on an existing graph layer without raw LabTalk."""
    if layer < 0:
        return {"ok": False, "error": "layer must be >= 0."}
    for scale_val, label in ((x_scale, "x"), (y_scale, "y")):
        err = _validate_axis_scale(scale_val, label)
        if err:
            return {"ok": False, "error": err}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        gp = op.find_graph(graph_name) if graph_name else op.find_graph()
        if gp is None:
            raise ValueError(
                f"Graph '{graph_name}' not found." if graph_name else "No active graph found."
            )
        layers = list(gp)
        if layer >= len(layers):
            raise IndexError(f"Layer index {layer} out of range (graph has {len(layers)} layers).")
        gl = layers[layer]
        if rescale:
            gl.rescale()

        ax_x = gl.axis("x")
        if x_scale is not None:
            ax_x.scale = x_scale
        if x_from is not None or x_to is not None or x_step is not None:
            ax_x.set_limits(begin=x_from, end=x_to, step=x_step)
        if x_title is not None:
            ax_x.title = x_title

        ax_y = gl.axis("y")
        if y_scale is not None:
            ax_y.scale = y_scale
        if y_from is not None or y_to is not None or y_step is not None:
            ax_y.set_limits(begin=y_from, end=y_to, step=y_step)
        if y_title is not None:
            ax_y.title = y_title

        return {
            "ok": True,
            "graph": gp.name,
            "long_name": gp.lname,
            "layer": layer,
            "x_axis": _inspect_axis(gl, "x"),
            "y_axis": _inspect_axis(gl, "y"),
        }

    return run_serialized("set_graph_axes", _op_fn)


def list_matrices(include_sheets: bool = True) -> dict[str, Any]:
    """List open MatrixBooks and their MatrixSheets/dimensions."""

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        books = []
        for mb in op.pages("m"):
            entry: dict[str, Any] = {
                "name": mb.name,
                "long_name": mb.lname,
            }
            if include_sheets:
                sheets = []
                for ms in mb:
                    sheets.append(
                        {
                            "name": ms.name,
                            "rows": int(ms.rows),
                            "cols": int(ms.cols),
                            "depth": int(ms.depth),
                        }
                    )
                entry["sheets"] = sheets
            books.append(entry)
        return {"ok": True, "count": len(books), "matrices": books}

    return run_serialized("list_matrices", _op_fn)


def manage_sheet(
    book: str = "",
    action: str = "add",
    sheet_name: str = "",
    target_name: str = "",
) -> dict[str, Any]:
    """Add or rename a worksheet inside an OriginPro workbook."""
    clean_action = (action or "").strip().lower()
    if clean_action not in {"add", "rename"}:
        return {"ok": False, "error": "action must be 'add' or 'rename'."}
    if clean_action == "rename" and not (target_name or "").strip():
        return {"ok": False, "error": "target_name must be non-empty when action='rename'."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wb = op.find_book("w", book) if book else op.find_book("w")
        if wb is None:
            raise ValueError(
                f"Workbook '{book}' not found." if book else "No active workbook found."
            )
        if clean_action == "add":
            wks = wb.add_sheet(name=sheet_name, active=True)
            return {
                "ok": True,
                "action": "add",
                "book": wb.name,
                "sheet": wks.name,
                "index": int(wks.index()),
                "sheet_count": len(list(wb)),
            }

        wks = wb[sheet_name] if sheet_name else op.find_sheet("w")
        if wks is None:
            raise ValueError(
                f"Worksheet '{sheet_name}' not found in '{wb.name}'."
                if sheet_name
                else f"No active worksheet found in '{wb.name}'."
            )
        old_name = wks.name
        wks.name = target_name.strip()
        return {
            "ok": True,
            "action": "rename",
            "book": wb.name,
            "old_name": old_name,
            "sheet": wks.name,
            "index": int(wks.index()),
        }

    return run_serialized("manage_sheet", _op_fn)


def _flatten_fit_stats(raw: dict[str, Any]) -> dict[str, Any]:
    flat: dict[str, Any] = {}
    for key, val in raw.items():
        if isinstance(val, dict):
            for sub_key, sub_val in val.items():
                if isinstance(sub_val, dict):
                    flat.update(sub_val)
                else:
                    flat[sub_key] = sub_val
        else:
            flat[key] = val
    return flat


def _extract_nlfit_parameters(raw: dict[str, Any]) -> dict[str, dict[str, Any]]:
    params_out: dict[str, dict[str, Any]] = {}
    nested_params = raw.get("Parameters")
    if isinstance(nested_params, dict):
        for name, node in nested_params.items():
            if isinstance(node, dict):
                params_out[str(name)] = {
                    "value": _sanitize_json_value(node.get("Value")),
                    "error": _sanitize_json_value(node.get("Error")),
                    "fixed": bool(node.get("Fixed")) if "Fixed" in node else None,
                }
        if params_out:
            return params_out

    for key, val in raw.items():
        if not isinstance(key, str) or isinstance(val, dict):
            continue
        if key.startswith(("e_", "f_", "lb_", "ub_", "lbon_", "ubon_", "lbx_", "ubx_")):
            continue
        if f"e_{key}" in raw or f"f_{key}" in raw:
            fixed_raw = raw.get(f"f_{key}")
            params_out[key] = {
                "value": _sanitize_json_value(val),
                "error": _sanitize_json_value(raw.get(f"e_{key}")),
                "fixed": bool(fixed_raw) if fixed_raw is not None else None,
            }
    return params_out


def nonlinear_fit(
    book: str = "",
    sheet: str | int = 0,
    x_col: str | int = 0,
    y_col: str | int = 1,
    func_name: str = "Gauss",
    params: dict[str, float] | None = None,
    fixed_params: dict[str, float | bool] | None = None,
    iterations: int | None = 100,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Run nonlinear curve fitting via originpro.NLFit and return sanitized parameters & statistics."""
    clean_func = (func_name or "").strip()
    if not clean_func:
        return {"ok": False, "error": "func_name must be non-empty."}
    if iterations is not None and int(iterations) < 1:
        return {"ok": False, "error": "iterations must be >= 1 when specified."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        model = op.NLFit(clean_func)
        model.set_data(wks, x_col, y_col)
        if params:
            for p_name, p_val in params.items():
                model.set_param(str(p_name), float(p_val))
        if fixed_params:
            for p_name, p_val in fixed_params.items():
                model.fix_param(
                    str(p_name),
                    p_val if isinstance(p_val, bool) else float(p_val),
                )
        iter_arg: str | int = "" if iterations is None else min(int(iterations), 10_000)
        model.fit(iter_arg)
        raw = model.result() or {}

        flat_stats = _flatten_fit_stats(raw)
        fit_status = _pick_stat(flat_stats, "fitstatus", "status", "Status", "conv")
        converged: bool | None = None
        if isinstance(fit_status, (int, float)):
            converged = int(fit_status) in {1, 100}
        elif isinstance(fit_status, str):
            converged = "converg" in fit_status.lower() or "success" in fit_status.lower()

        return {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "x_col": x_col,
            "y_col": y_col,
            "func_name": clean_func,
            "parameters": _extract_nlfit_parameters(raw),
            "r_squared": _pick_stat(flat_stats, "cod", "RSqCOD", "R-Square (COD)", "RSq", "R2"),
            "adj_r_squared": _pick_stat(flat_stats, "adjr", "AdjRSq", "Adj. R-Square"),
            "reduced_chi_square": _pick_stat(
                flat_stats, "chisqr", "ReducedChiSq", "Reduced Chi-Sqr", "redchi"
            ),
            "chi_square": _pick_stat(flat_stats, "chisq", "ChiSq", "Chi-Sqr"),
            "residual_sum_of_squares": _pick_stat(
                flat_stats, "ssr", "RSS", "Residual Sum of Squares"
            ),
            "n_points": _pick_stat(flat_stats, "npts", "N", "Points", "Number of Points"),
            "dof": _pick_stat(flat_stats, "dof", "DOF", "Degrees of Freedom"),
            "iterations_run": _pick_stat(flat_stats, "niter", "Iterations", "NIter"),
            "fit_status": fit_status,
            "converged": converged,
            "details": _sanitize_json_value(raw),
        }

    return run_serialized("nonlinear_fit", _op_fn, timeout=timeout or 60.0)
