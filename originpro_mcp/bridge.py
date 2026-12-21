"""OriginPro 2025 automation bridge using official originpro (OriginExt) + COM.

Architecture mirrors igormcp's safety invariants:
- Never auto-starts OriginPro on read-only status checks (checks running processes first).
- Serializes Origin COM operations through a dedicated worker lock and daemon worker thread.
- Enforces bounded timeouts with an "unknown-outcome lock hold": if a worker outlives its
  timeout, a reaper thread holds the lock until the worker exits so mutating calls never overlap.
- Calls pythoncom.CoInitialize() / CoUninitialize() per worker thread.
"""

from __future__ import annotations

import atexit
import base64
import csv
import fnmatch
import gc
import math
import os
import platform
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
from contextlib import contextmanager
from datetime import datetime, timezone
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
    diff_messages_log,
    extract_origin_error_lines,
    get_origin_dialogs,
    is_pid_alive,
    list_origin_processes,
    read_origin_messages_log_text,
    scan_origin_toasts,
    show_window_no_activate,
)
from . import sessions
from .preferences import (
    get_user_preferences,
    hex_to_rgb,
    resolve_style_preset,
    sample_palette,
)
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

MAX_LABTALK_LOG_CHARS = 4000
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
                    if exc.__traceback__ is not None:
                        try:
                            traceback.clear_frames(exc.__traceback__)
                        except Exception:
                            pass
                        exc.__traceback__ = None
                    error_box.append(exc)
                finally:
                    if COM_IDLE_DETACH_SECONDS <= 0:
                        _detach_origin_locked_sta()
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


_COM_DISCONNECT_MARKERS = (
    "rpc_e_disconnected",
    "0x800706ba",
    "-2147023174",
    "0x80010108",
    "-2147417848",
    "disconnected",
    "rpc server is unavailable",
    "object has disconnected",
    "invalid pointer",
)


def _is_com_disconnect_error(exc: BaseException) -> bool:
    """Return True if an exception indicates a stale or dropped OriginPro COM connection."""
    msg = str(exc).lower()
    return any(marker in msg for marker in _COM_DISCONNECT_MARKERS)


def _detach_origin_locked_sta() -> None:
    """Release OriginPro COM proxy on the STA worker thread so Origin can close cleanly."""
    global _attached_pid
    try:
        gc.collect()
        op = None if _op is _UNSET else _op
        if op is not None and bool(op.po):
            op.detach()
    except Exception:
        pass
    finally:
        _attached_pid = None
        gc.collect()


def _shutdown_detach() -> None:
    """Best-effort detach of the persistent STA COM handle during interpreter shutdown."""
    if _com_worker is None or not _is_origin_attached_sta():
        return
    if not _worker_lock.acquire(timeout=0.5):
        return
    try:
        done = threading.Event()
        started = threading.Event()
        _com_worker.submit(
            lambda: (_detach_origin_locked_sta() or {"ok": True}),
            {},
            [],
            started,
            done,
        )
        done.wait(timeout=1.5)
    except Exception:
        pass
    finally:
        _worker_lock.release()


atexit.register(_shutdown_detach)


def _attach_existing_origin() -> Any:
    """Attach to a running OriginPro instance, reusing the warm STA handle when healthy.

    If the cached handle appears stale or disconnected, cleanly detaches and re-attaches
    once BEFORE command dispatch. Fails if no Origin process is running.
    """
    global _attached_pid
    procs = list_origin_processes()
    if not procs:
        _detach_origin_locked_sta()
        raise RuntimeError(
            "OriginPro is not running. Call ensure_origin first to launch or attach."
        )
    op = _require_originpro()
    visible_procs = [p for p in procs if p.get("visible")]
    target = visible_procs[0] if visible_procs else procs[0]
    pid = target["pid"]

    if bool(op.po) and _attached_pid == pid:
        # Warm handle check: verify the cached connection is responsive before dispatch
        try:
            _ = op.org_ver()
            return op
        except Exception as exc:
            if not _is_com_disconnect_error(exc) and is_pid_alive(pid):
                # Re-raise unexpected non-disconnect errors without hiding them
                raise
            # Handle dropped or became stale; detach and reconnect once before dispatch
            _detach_origin_locked_sta()

    if not bool(op.po) or _attached_pid != pid:
        try:
            if bool(op.po):
                op.detach()
        except Exception:
            pass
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
        current_dialogs = get_origin_dialogs()
        likely_modal = bool(current_dialogs)
        dispatched = started_event.is_set()
        if likely_modal:
            titles = ", ".join(
                repr(str(d.get("title") or d.get("class_name") or "dialog"))
                for d in current_dialogs[:3]
            )
            recovery_hint = (
                f"Blocking modal dialog(s) detected ({titles}). "
                "Inspect with origin_status(probe_com=False, include_uia=True) and close safely "
                "with dismiss_origin_dialogs. Do NOT blindly replay this command."
            )
        else:
            recovery_hint = (
                "Inspect lock-free state with origin_status(probe_com=False, include_uia=True) "
                "and check whether OriginPro is busy or showing an undetected dialog. "
                "This operation was NOT replayed after dispatch."
            )
        return {
            "ok": False,
            "timed_out": True,
            "timeout_seconds": bound_timeout,
            "outcome_known": False,
            "operation_started": dispatched,
            "dispatched": dispatched,
            "replayed": False,
            "likely_modal_dialog": likely_modal,
            "error": (
                f"Operation '{operation_name}' timed out after {bound_timeout:.1f}s. "
                "The worker lock remains held until Origin finishes to prevent overlapping calls."
            ),
            "recovery_hint": recovery_hint,
            "dialogs": current_dialogs,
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

def origin_status(probe_com: bool = True, include_uia: bool = False) -> dict[str, Any]:
    """Read-only diagnostic status. Never launches OriginPro.

    When ``probe_com=False``, returns lock-free process, dialog, and worker-busy
    state without acquiring COM.
    """
    procs = list_origin_processes()
    dialogs = get_origin_dialogs(include_uia=include_uia)
    exe_path = find_origin_executable()
    op = _get_originpro()
    pc = _get_pythoncom()

    base_info: dict[str, Any] = {
        "ok": True,
        "running": bool(procs),
        "processes": procs,
        "dialogs": dialogs,
        "dialog_count": len(dialogs),
        "origin_exe": redact_paths(str(exe_path)) if exe_path else None,
        "originpro_available": op is not None,
        "originpro_error": redact_paths(_ORIGINPRO_IMPORT_ERROR) if _ORIGINPRO_IMPORT_ERROR else None,
        "pythoncom_available": pc is not None,
        "pythoncom_error": redact_paths(_PYTHONCOM_IMPORT_ERROR) if _PYTHONCOM_IMPORT_ERROR else None,
        "worker_busy": _worker_lock.locked(),
    }

    if not probe_com or not procs or op is None or dialogs or _worker_lock.locked():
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
            "project_path": redact_paths(proj_path),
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


def _graph_uses_master_page(op: Any, gp: Any) -> bool:
    """Detect whether a graph page uses Master Page elements (unsupported by OLE embedding).

    Strictly type-checks returned values so unconfigured mocks do not trigger false positives.
    """
    try:
        use_master = gp.get_int("usemaster")
        if isinstance(use_master, (int, float)) and not isinstance(use_master, bool) and use_master > 0:
            return True
    except Exception:
        pass
    try:
        master_name = gp.get_str("master")
        if isinstance(master_name, str) and master_name.strip():
            return True
    except Exception:
        pass
    try:
        gp_name = getattr(gp, "name", "")
        if isinstance(gp_name, str) and gp_name.strip():
            # Probe via Origin page properties only if real return types are present
            lt_val = op.lt_float(f'page.usemaster') if getattr(op, "name", None) == gp_name else None
            if isinstance(lt_val, (int, float)) and not isinstance(lt_val, bool) and lt_val > 0:
                return True
    except Exception:
        pass
    return False


def _is_3d_opengl_graph(op: Any, gp: Any | None) -> bool:
    """Return True only when the graph explicitly reports a 3D OpenGL layer (layer.is3DGL == 1)."""
    if gp is None:
        return False
    try:
        layers = list(gp)
    except Exception:
        layers = []
    for gl in layers:
        try:
            val = gl.get_int("is3DGL")
            if isinstance(val, (int, float)) and not isinstance(val, bool) and int(val) == 1:
                return True
        except Exception:
            continue
    try:
        val = gp.get_int("is3DGL")
        if isinstance(val, (int, float)) and not isinstance(val, bool) and int(val) == 1:
            return True
    except Exception:
        pass
    return False


def _dedupe_redacted_errors(errors: list[str]) -> list[str]:
    """Redact paths/secrets and deduplicate Origin error lines preserving order."""
    out: list[str] = []
    seen: set[str] = set()
    for raw in errors:
        if not raw or not str(raw).strip():
            continue
        cleaned = redact_paths(str(raw).strip())
        key = " ".join(cleaned.lower().split())
        if key not in seen:
            seen.add(key)
            out.append(cleaned)
    return out


def _target_origin_pids() -> list[int] | None:
    return [_attached_pid] if _attached_pid else None


def _run_com_labtalk(
    op: Any,
    script: str,
    *,
    target: Any | None = None,
) -> tuple[bool, Any]:
    """Execute LabTalk preferring COM Execute() boolean status when a real COM proxy is present."""
    if target is not None:
        raw = target.lt_exec(script)
        return (raw is not False), raw
    po = getattr(op, "po", None)
    if po is not None and not isinstance(po, bool):
        is_mock = type(po).__name__ in {"MagicMock", "Mock", "NonCallableMock"}
        if (not is_mock or "Execute" in getattr(po, "__dict__", {})) and callable(
            getattr(po, "Execute", None)
        ):
            raw = po.Execute(script)
            return (raw is not False), raw
    raw = op.lt_exec(script)
    return (raw is not False), raw


def _read_and_cleanup_notes_errlog(op: Any) -> str:
    """Read and destroy temporary scratch Notes window '__mcp_errlog' if Origin created one."""
    nt: Any = None
    try:
        candidate = op.find_notes("__mcp_errlog")
        if (
            candidate is not None
            and getattr(candidate, "name", None) == "__mcp_errlog"
            and isinstance(getattr(candidate, "text", None), str)
        ):
            nt = candidate
            return str(nt.text)
    except Exception:
        return ""
    finally:
        if nt is not None:
            destroyed = False
            try:
                destroy_fn = getattr(nt, "destroy", None)
                if callable(destroy_fn):
                    destroy_fn()
                    destroyed = True
            except Exception:
                destroyed = False
            if not destroyed:
                try:
                    op.lt_exec("win -cd __mcp_errlog;")
                except Exception:
                    pass
            nt = None
    return ""


class _OriginErrorMonitor:
    """Reusable Layer B (toast) + Layer C (Messages Log diff) error detector around COM tool bodies."""

    def __init__(self, *, pids: list[int] | None = None) -> None:
        self.pids = _target_origin_pids() if pids is None else pids
        self.before_msg_log = read_origin_messages_log_text(pids=self.pids)
        self.errors: list[str] = []
        self.toast_detected = False
        self._collected = False

    def absorb_lt_result(self, lt_res: dict[str, Any] | None) -> None:
        if not isinstance(lt_res, dict):
            return
        if lt_res.get("toast_detected"):
            self.toast_detected = True
        for err in lt_res.get("origin_errors") or []:
            self.errors.append(str(err))

    def collect(self) -> tuple[list[str], bool]:
        if not self._collected:
            self._collected = True
            toasts = scan_origin_toasts(pids=self.pids)
            if toasts:
                self.toast_detected = True
                for t in toasts:
                    for err in t.get("errors") or []:
                        self.errors.append(str(err))
            after_msg_log = read_origin_messages_log_text(pids=self.pids)
            delta = diff_messages_log(self.before_msg_log, after_msg_log)
            if delta:
                self.errors.extend(extract_origin_error_lines(delta))
        return _dedupe_redacted_errors(self.errors), self.toast_detected


def _apply_origin_error_fields(
    payload: dict[str, Any],
    origin_errors: list[str],
    toast_detected: bool,
    *,
    fail_ok_on_error: bool = False,
) -> dict[str, Any]:
    deduped = _dedupe_redacted_errors(origin_errors)
    payload["origin_errors"] = deduped
    payload["toast_detected"] = bool(toast_detected)
    if deduped:
        payload["verified"] = False
        if fail_ok_on_error:
            payload["ok"] = False
            if not payload.get("error"):
                payload["error"] = "; ".join(deduped[:3])
    return payload


def _exec_labtalk_checked(
    op: Any,
    script: str,
    *,
    verify_completion: bool = True,
    capture_log: bool = True,
    target: Any | None = None,
) -> dict[str, Any]:
    """Execute LabTalk with 3-layer error detection (COM/sentinel, Win32 toast, log/Notes)."""
    stripped = (script or "").strip()
    target_pids = _target_origin_pids()
    before_msg_log = read_origin_messages_log_text(pids=target_pids)
    raw_errors: list[str] = []
    toast_detected = False

    if not verify_completion:
        exec_ok, _raw = _run_com_labtalk(op, stripped, target=target)
        toasts = scan_origin_toasts(pids=target_pids)
        if toasts:
            toast_detected = True
            for t in toasts:
                raw_errors.extend(t.get("errors") or [])
        after_msg_log = read_origin_messages_log_text(pids=target_pids)
        delta = diff_messages_log(before_msg_log, after_msg_log)
        if delta:
            raw_errors.extend(extract_origin_error_lines(delta))
        origin_errors = _dedupe_redacted_errors(raw_errors)
        verified = bool(exec_ok and not origin_errors)
        err_msg: str | None = None
        if not exec_ok:
            err_msg = "OriginPro reported LabTalk execution failure."
        elif origin_errors:
            err_msg = "; ".join(origin_errors[:3])
        return {
            "ok": verified,
            "exec_ok": exec_ok,
            "labtalk_completed": exec_ok,
            "verified": verified if origin_errors else None,
            "origin_errors": origin_errors,
            "toast_detected": toast_detected,
            "error": err_msg,
        }

    body = stripped if stripped.endswith((";", "}")) else f"{stripped};"
    captured_log = ""
    tmpdir_obj: tempfile.TemporaryDirectory[str] | None = None
    log_path: Path | None = None
    sentinel_ok = False
    exec_ok = False
    try:
        if capture_log:
            tmpdir_obj = tempfile.TemporaryDirectory(prefix="originpro_mcp_lt_")
            log_path = Path(tmpdir_obj.name) / "lt_out.log"
            posix_log = log_path.as_posix().replace('"', '""')
            wrapped = (
                "int __mcp_sentinel = 0;\n"
                "int __mcp_prev_redir = type.redirection;\n"
                "string __mcp_prev_notes$ = type.notes$;\n"
                'type.notes$ = "__mcp_errlog";\n'
                "type.redirection = 1026;\n"
                f'type -gbef "{posix_log}";\n'
                f"{body}\n"
                "type -ge;\n"
                "type.redirection = __mcp_prev_redir;\n"
                "type.notes$ = __mcp_prev_notes$;\n"
                "__mcp_sentinel = 1;"
            )
        else:
            wrapped = f"int __mcp_sentinel = 0;\n{body}\n__mcp_sentinel = 1;"

        exec_ok, _raw = _run_com_labtalk(op, wrapped, target=target)

        # Layer B: immediate fast toast scan before auto-dismiss
        toasts = scan_origin_toasts(pids=target_pids)
        if toasts:
            toast_detected = True
            for t in toasts:
                raw_errors.extend(t.get("errors") or [])

        # Layer A: sentinel completion readback
        sentinel_raw = op.lt_float("__mcp_sentinel")
        if isinstance(sentinel_raw, (int, float)) and not isinstance(sentinel_raw, bool):
            sentinel_val = _sanitize_json_value(sentinel_raw)
            sentinel_ok = sentinel_val == 1 or sentinel_val == 1.0
        elif sentinel_raw is None:
            sentinel_ok = False
        else:
            sentinel_ok = exec_ok

        # Layer C: Messages Log diff, type -gbef file, and temporary scratch Notes window
        after_msg_log = read_origin_messages_log_text(pids=target_pids)
        delta = diff_messages_log(before_msg_log, after_msg_log)
        if delta:
            raw_errors.extend(extract_origin_error_lines(delta))

        if log_path is not None and log_path.is_file():
            try:
                raw_text = log_path.read_text(encoding="utf-8", errors="replace").strip()
                if raw_text:
                    raw_errors.extend(extract_origin_error_lines(raw_text))
                    if len(raw_text) > MAX_LABTALK_LOG_CHARS:
                        raw_text = raw_text[:MAX_LABTALK_LOG_CHARS] + "\n...[truncated]"
                    captured_log = redact_paths(raw_text)
            except OSError:
                pass

        if capture_log:
            notes_text = _read_and_cleanup_notes_errlog(op)
            if notes_text.strip():
                raw_errors.extend(extract_origin_error_lines(notes_text))
                if not captured_log:
                    trimmed_notes = notes_text.strip()
                    if len(trimmed_notes) > MAX_LABTALK_LOG_CHARS:
                        trimmed_notes = trimmed_notes[:MAX_LABTALK_LOG_CHARS] + "\n...[truncated]"
                    captured_log = redact_paths(trimmed_notes)
    finally:
        if log_path is not None and not sentinel_ok:
            try:
                op.lt_exec("type -ge;")
            except Exception:
                pass
            if capture_log:
                try:
                    op.lt_exec("type.redirection = __mcp_prev_redir; type.notes$ = __mcp_prev_notes$;")
                except Exception:
                    pass
        if tmpdir_obj is not None:
            try:
                tmpdir_obj.cleanup()
            except OSError:
                pass

    origin_errors = _dedupe_redacted_errors(raw_errors)
    labtalk_completed = bool(exec_ok and sentinel_ok)
    verified = bool(labtalk_completed and not origin_errors)
    error_msg: str | None = None
    if not exec_ok:
        error_msg = "OriginPro reported LabTalk execution failure."
        if origin_errors:
            error_msg = f"{error_msg} {'; '.join(origin_errors[:3])}"
    elif not sentinel_ok:
        error_msg = (
            "LabTalk script halted before completion sentinel "
            "(likely a rejected or syntax-invalid statement)."
        )
        if captured_log:
            error_msg = f"{error_msg} Output: {captured_log}"
        elif origin_errors:
            error_msg = f"{error_msg} Errors: {'; '.join(origin_errors[:3])}"
    elif origin_errors:
        error_msg = "; ".join(origin_errors[:3])

    out: dict[str, Any] = {
        "ok": verified,
        "exec_ok": exec_ok,
        "labtalk_completed": labtalk_completed,
        "verified": verified,
        "origin_errors": origin_errors,
        "toast_detected": toast_detected,
        "error": error_msg,
    }
    if captured_log:
        out["labtalk_output"] = captured_log
    return out


def _labtalk_failure_payload(lt_res: dict[str, Any], **extra: Any) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "ok": False,
        "labtalk_completed": False,
        "verified": False,
        "origin_errors": list(lt_res.get("origin_errors") or []),
        "toast_detected": bool(lt_res.get("toast_detected", False)),
        "error": lt_res.get("error") or "LabTalk script halted before completion sentinel.",
    }
    if lt_res.get("labtalk_output"):
        payload["labtalk_output"] = lt_res["labtalk_output"]
    payload.update(extra)
    return payload


def execute_labtalk(
    script: str,
    timeout: float | None = None,
    *,
    _preflight_checked: bool = False,
    verify_completion: bool = True,
    read_vars: list[str] | None = None,
) -> dict[str, Any]:
    """Execute LabTalk script in OriginPro with optional sentinel completion check & var readback."""
    if not isinstance(script, str) or not script.strip():
        return {"ok": False, "error": "script must be a non-empty LabTalk string."}
    if len(script.encode("utf-8")) > MAX_LABTALK_BYTES:
        return {"ok": False, "error": f"script exceeds {MAX_LABTALK_BYTES} UTF-8 bytes."}

    clean_vars: list[str] = []
    for vname in read_vars or []:
        cv = (vname or "").strip()
        if not cv or not _SAFE_VAR_NAME_RE.match(cv):
            return {"ok": False, "error": f"Invalid read_vars variable name: '{vname}'."}
        clean_vars.append(cv)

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
        lt_res = _exec_labtalk_checked(op, script, verify_completion=verify_completion)

        vars_out: dict[str, Any] = {}
        for cv in clean_vars:
            if cv.endswith("$") or cv.startswith("%"):
                vars_out[cv] = op.get_lt_str(cv)
            else:
                vars_out[cv] = _sanitize_json_value(op.lt_float(cv))

        payload: dict[str, Any] = {
            "ok": bool(lt_res["ok"]),
            "executed": True,
            "labtalk_completed": bool(lt_res["labtalk_completed"]),
            "verified": lt_res["verified"],
            "origin_errors": list(lt_res.get("origin_errors") or []),
            "toast_detected": bool(lt_res.get("toast_detected", False)),
            "error": lt_res["error"],
        }
        if lt_res.get("labtalk_output"):
            payload["labtalk_output"] = lt_res["labtalk_output"]
        if verify_completion and lt_res["exec_ok"] and not lt_res["labtalk_completed"]:
            payload["partial_execution"] = True
        if clean_vars:
            payload["variables"] = vars_out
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
    verify_completion: bool = True,
    read_vars: list[str] | None = None,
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
    res = execute_labtalk(
        cmd,
        timeout=timeout,
        _preflight_checked=True,
        verify_completion=verify_completion,
        read_vars=read_vars,
    )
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
        monitor = _OriginErrorMonitor()
        ok = bool(op.open(str(file_path), readonly=readonly, asksave=ask_save))
        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": ok,
            "path": redact_paths(str(file_path)),
            "readonly": readonly,
            "verified": bool(ok and not origin_errors),
            "error": None if ok else f"OriginPro failed to open {redact_paths(str(file_path))}",
        }
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("open_project", _op_fn, timeout=timeout or 60.0)


def _backup_existing_file(target: Path) -> Path:
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    backup = target.with_name(f"{target.stem}.backup-{stamp}{target.suffix}")
    shutil.copy2(target, backup)
    return backup


def save_project(
    path: str = "",
    overwrite: bool = False,
    backup_copy: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Save current Origin project (or Save As to a given .opju/.opj path) with readback verification."""
    target = ""
    target_path: Path | None = None
    backup_path_str = ""
    if path and path.strip():
        p, scope_err = validate_path_in_allowed_dirs(path)
        if scope_err or p is None:
            return {"ok": False, "error": scope_err or "Invalid save path."}
        if p.suffix.lower() not in (".opju", ".opj"):
            return {"ok": False, "error": "Save path must end with .opju or .opj."}
        if p.exists() and not overwrite and not backup_copy:
            return {
                "ok": False,
                "error": (
                    f"Refusing to overwrite existing project file '{p.name}'. "
                    "Pass overwrite=True or backup_copy=True, or choose a new filename."
                ),
            }
        p.parent.mkdir(parents=True, exist_ok=True)
        if p.exists() and backup_copy:
            backup_path_str = redact_paths(str(_backup_existing_file(p)))
        target = str(p)
        target_path = p

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        ok = bool(op.save(target))
        ecs_error: str | None = None
        if ok:
            try:
                ecs_raw = op.lt_float("@ECS")
                if isinstance(ecs_raw, (int, float)) and not isinstance(ecs_raw, bool):
                    ecs_val = _sanitize_json_value(ecs_raw)
                    if ecs_val is not None and ecs_val != 0:
                        ok = False
                        ecs_error = f"OriginPro reported save error code @ECS={ecs_val}."
            except Exception:
                pass
        current = op.get_lt_str("%X") + op.get_lt_str("%G")
        saved_raw = target or current
        verified: bool | None = None
        file_size: int | None = None
        if ok and saved_raw:
            out_file = target_path if target_path is not None else Path(saved_raw)
            try:
                if out_file.is_file():
                    file_size = int(out_file.stat().st_size)
                    verified = file_size > 0
                elif target_path is not None:
                    verified = False
            except OSError:
                verified = False
        if ok and target_path is not None and verified is False:
            ok = False
        err_msg: str | None = None
        if not ok:
            err_msg = ecs_error or (
                f"Saved project file missing or empty at '{target_path.name}'."
                if target_path is not None and verified is False
                else "OriginPro failed to save the project."
            )
        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": ok,
            "saved_path": redact_paths(saved_raw),
            "verified": verified,
            "error": err_msg,
        }
        if file_size is not None:
            payload["file_size_bytes"] = file_size
        if backup_path_str:
            payload["backup_path"] = backup_path_str
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("save_project", _op_fn, timeout=timeout or 60.0)


def _project_content_summary(op: Any) -> tuple[dict[str, int], bool]:
    """Count open pages and detect whether the project has non-empty content."""
    wbooks: list[Any] = []
    graphs: list[Any] = []
    matrices: list[Any] = []
    try:
        wbooks = list(op.pages("w"))
    except Exception:
        wbooks = []
    try:
        graphs = list(op.pages("g"))
    except Exception:
        graphs = []
    try:
        matrices = list(op.pages("m"))
    except Exception:
        matrices = []

    nonempty_sheets = 0
    for wb in wbooks:
        try:
            for wks in wb:
                r = getattr(wks, "rows", 0)
                if isinstance(r, (int, float)) and not isinstance(r, bool) and int(r) > 0:
                    nonempty_sheets += 1
        except Exception:
            continue

    counts = {
        "workbooks": len(wbooks),
        "graphs": len(graphs),
        "matrices": len(matrices),
        "nonempty_sheets": nonempty_sheets,
    }
    has_content = bool(graphs or matrices or nonempty_sheets > 0 or len(wbooks) > 1)
    return counts, has_content


def _is_project_modified(op: Any, *, fallback: bool) -> bool:
    """Return True if OriginPro reports unsaved modifications (strictly type-checked)."""
    po = getattr(op, "po", None)
    if po is not None and not isinstance(po, bool):
        is_mock = type(po).__name__ in {"MagicMock", "Mock", "NonCallableMock"}
        if not is_mock or "GetIsModified" in getattr(po, "__dict__", {}):
            getter = getattr(po, "GetIsModified", None)
            if callable(getter):
                try:
                    val = getter()
                    if isinstance(val, (int, bool)):
                        return bool(val)
                except Exception:
                    pass
    return fallback


def new_project(
    force: bool = False,
    save_first: bool = False,
    save_path: str = "",
    overwrite: bool = False,
    backup_copy: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Start a new empty OriginPro project, guarding against discarding unsaved content."""
    target = ""
    target_path: Path | None = None
    backup_path_str = ""
    if save_first and save_path and save_path.strip():
        p, scope_err = validate_path_in_allowed_dirs(save_path)
        if scope_err or p is None:
            return {"ok": False, "error": scope_err or "Invalid save path."}
        if p.suffix.lower() not in (".opju", ".opj"):
            return {"ok": False, "error": "Save path must end with .opju or .opj."}
        if p.exists() and not overwrite and not backup_copy:
            return {
                "ok": False,
                "error": (
                    f"Refusing to overwrite existing project file '{p.name}'. "
                    "Pass overwrite=True or backup_copy=True, or choose a new filename."
                ),
            }
        target = str(p)
        target_path = p

    def _op_fn() -> dict[str, Any]:
        nonlocal backup_path_str
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        counts, has_content = _project_content_summary(op)
        modified = _is_project_modified(op, fallback=has_content)

        if has_content and modified and not force and not save_first:
            return {
                "ok": False,
                "action": "new",
                "refused": True,
                "unsaved_changes": True,
                "page_counts": counts,
                "error": (
                    "Refusing to reset project with unsaved non-empty content. "
                    "Pass save_first=True (with path if untitled) or force=True to discard changes."
                ),
            }

        saved_before = False
        saved_out = ""
        if save_first:
            current_dir = str(op.get_lt_str("%X") or "")
            current_file = str(op.get_lt_str("%G") or "")
            current_full = current_dir + current_file
            if not target and not current_file.strip():
                return {
                    "ok": False,
                    "action": "new",
                    "refused": True,
                    "error": (
                        "Cannot save_first on an untitled project without a path. "
                        "Provide path='...opju' or pass force=True to discard changes."
                    ),
                }
            if target_path is not None:
                target_path.parent.mkdir(parents=True, exist_ok=True)
                if target_path.exists() and backup_copy:
                    backup_path_str = redact_paths(str(_backup_existing_file(target_path)))
            save_ok = bool(op.save(target))
            if save_ok:
                try:
                    ecs_raw = op.lt_float("@ECS")
                    if isinstance(ecs_raw, (int, float)) and not isinstance(ecs_raw, bool):
                        ecs_val = _sanitize_json_value(ecs_raw)
                        if ecs_val is not None and ecs_val != 0:
                            save_ok = False
                except Exception:
                    pass
            saved_raw = target or current_full
            if save_ok and target_path is not None:
                try:
                    save_ok = target_path.is_file() and target_path.stat().st_size > 0
                except OSError:
                    save_ok = False
            if not save_ok:
                origin_errors, toast_detected = monitor.collect()
                return _apply_origin_error_fields(
                    {
                        "ok": False,
                        "action": "new",
                        "saved_before_reset": False,
                        "error": "Failed to save current project before resetting; project was not reset.",
                    },
                    origin_errors,
                    toast_detected,
                )
            saved_before = True
            saved_out = redact_paths(saved_raw)

        op.new(asksave=False)
        post_counts, _ = _project_content_summary(op)
        origin_errors, toast_detected = monitor.collect()
        verified = bool(
            post_counts["graphs"] == 0
            and post_counts["matrices"] == 0
            and not origin_errors
        )
        payload: dict[str, Any] = {
            "ok": True,
            "action": "new",
            "saved_before_reset": saved_before,
            "page_counts": post_counts,
            "verified": verified,
        }
        if saved_out:
            payload["saved_path"] = saved_out
        if backup_path_str:
            payload["backup_path"] = backup_path_str
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("new_project", _op_fn, timeout=timeout or 60.0)


def manage_project(
    action: str = "save",
    path: str = "",
    readonly: bool = False,
    ask_save: bool = False,
    overwrite: bool = False,
    backup_copy: bool = False,
    force: bool = False,
    save_first: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Open, save, or start a new OriginPro project with overwrite/unsaved-content safety."""
    norm = (action or "").strip().lower()
    if norm == "open":
        return open_project(path=path, readonly=readonly, ask_save=ask_save, timeout=timeout)
    if norm == "save":
        return save_project(path=path, overwrite=overwrite, backup_copy=backup_copy, timeout=timeout)
    if norm == "new":
        return new_project(
            force=force,
            save_first=save_first,
            save_path=path,
            overwrite=overwrite,
            backup_copy=backup_copy,
            timeout=timeout,
        )
    return {"ok": False, "error": "action must be 'open', 'save', or 'new'."}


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
        monitor = _OriginErrorMonitor()
        if book_name:
            wb = op.find_book("w", book_name)
            if wb is None:
                wb = op.new_book("w", book_name)
            wks = wb[sheet_name] if sheet_name else wb[0]
        else:
            wks = op.new_sheet("w")
            wb = wks.get_book()

        wks.from_file(str(file_path), keep_DC=bool(keep_dc))
        lt_completed: bool | None = None
        if dtype_norm == "float":
            lt_res = _exec_labtalk_checked(
                op,
                "loop(ii, 1, wks.ncols) { if(wks.col$(ii).format == 1) wks.col$(ii).numerictype = 2; }",
                target=wks,
            )
            monitor.absorb_lt_result(lt_res)
            if not lt_res["labtalk_completed"]:
                return _labtalk_failure_payload(
                    lt_res,
                    book=wb.name,
                    sheet=wks.name,
                )
            lt_completed = True
        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": True,
            "book": wb.name,
            "book_long_name": wb.lname,
            "sheet": wks.name,
            "rows": int(wks.rows),
            "cols": int(wks.cols),
            "dtype": dtype_norm,
            "keep_dc": bool(keep_dc),
            "source_file": redact_paths(str(file_path)),
            "verified": not origin_errors,
        }
        if lt_completed is not None:
            payload["labtalk_completed"] = lt_completed
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("import_delimited_text", _op_fn, timeout=timeout or 60.0)


def _prepare_multi_import(
    paths: list[str] | None = None,
    folder: str = "",
    pattern: str = "*.txt",
    baseline_path: str = "",
    dtype: str = "double",
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """Validate inputs for multi-file import; returns ``(plan, error_payload)``."""
    dtype_norm, dtype_err = _normalize_import_dtype(dtype)
    if dtype_err or dtype_norm is None:
        return None, {"ok": False, "error": dtype_err or "Invalid dtype."}

    raw_paths = list(paths or [])
    folder_str = folder.strip()
    if raw_paths and folder_str:
        return None, {"ok": False, "error": "Specify either paths or folder, not both."}
    if not raw_paths and not folder_str:
        return None, {"ok": False, "error": "Provide either non-empty paths or a folder path."}

    base_file: Path | None = None
    if baseline_path.strip():
        base_file, base_err = _validate_import_file(baseline_path)
        if base_err or base_file is None:
            return None, {"ok": False, "error": base_err or f"Invalid baseline path: {baseline_path}"}

    file_paths: list[Path] = []
    if folder_str:
        folder_path, scope_err = validate_path_in_allowed_dirs(folder_str)
        if scope_err or folder_path is None:
            return None, {"ok": False, "error": scope_err or "Invalid folder path."}
        if not folder_path.is_dir():
            return None, {"ok": False, "error": f"Folder not found: {redact_paths(str(folder_path))}"}
        pat = pattern.strip() or "*.txt"
        candidates = sorted(
            (p for p in folder_path.iterdir() if p.is_file() and fnmatch.fnmatch(p.name, pat)),
            key=_natural_sort_key,
        )
        if base_file is not None:
            candidates = [p for p in candidates if p.resolve() != base_file]
        if not candidates:
            return None, {"ok": False, "error": f"No files matching '{pat}' found in {redact_paths(str(folder_path))}"}
        for cand in candidates:
            fp, err = _validate_import_file(str(cand))
            if err or fp is None:
                return None, {"ok": False, "error": err or f"Invalid import path: {cand}"}
            file_paths.append(fp)
    else:
        for raw in raw_paths:
            fp, err = _validate_import_file(raw)
            if err or fp is None:
                return None, {"ok": False, "error": err or f"Invalid import path: {raw}"}
            file_paths.append(fp)

    return {
        "dtype_norm": dtype_norm,
        "base_file": base_file,
        "file_paths": file_paths,
    }, None


def _import_multiple_files_in_op(
    op: Any,
    *,
    file_paths: list[Path],
    base_file: Path | None,
    dtype_norm: str,
    book_name: str = "",
    shared_x: bool = True,
    keep_dc: bool = False,
) -> dict[str, Any]:
    """Execute multi-file import on an already-attached ``op`` handle."""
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

    lt_used = False
    lt_errors: list[str] = []
    lt_toast = False
    if base_file is not None:
        base_wks = wb.add_sheet("_baseline_tmp")
        try:
            base_wks.from_file(str(base_file), keep_DC=False)
            for col_idx in y_col_indices:
                col_1based = col_idx + 1
                lt_used = True
                lt_res = _exec_labtalk_checked(
                    op,
                    f'range _r_tgt = [{wb.name}]"{wks.name}"!{col_1based}; '
                    f'range _r_base = [{wb.name}]"{base_wks.name}"!2; '
                    "_r_tgt -= _r_base;",
                )
                lt_errors.extend(lt_res.get("origin_errors") or [])
                lt_toast = lt_toast or bool(lt_res.get("toast_detected", False))
                if not lt_res["labtalk_completed"]:
                    return _labtalk_failure_payload(
                        lt_res,
                        book=wb.name,
                        sheet=wks.name,
                    )
        finally:
            base_wks.destroy()

    if dtype_norm == "float":
        for col_idx in y_col_indices:
            col_1based = col_idx + 1
            lt_used = True
            lt_res = _exec_labtalk_checked(
                op,
                f"wks.col{col_1based}.numerictype = 2;",
                target=wks,
            )
            lt_errors.extend(lt_res.get("origin_errors") or [])
            lt_toast = lt_toast or bool(lt_res.get("toast_detected", False))
            if not lt_res["labtalk_completed"]:
                return _labtalk_failure_payload(
                    lt_res,
                    book=wb.name,
                    sheet=wks.name,
                )

    payload: dict[str, Any] = {
        "ok": True,
        "book": wb.name,
        "book_long_name": wb.lname,
        "sheet": wks.name,
        "rows": int(wks.rows),
        "cols": int(wks.cols),
        "files_imported": [redact_paths(str(fp)) for fp in file_paths],
        "file_stems": [fp.stem for fp in file_paths],
        "shared_x": bool(shared_x),
        "dtype": dtype_norm,
        "keep_dc": bool(keep_dc),
        "baseline_subtracted": bool(base_file),
        "baseline_file": redact_paths(str(base_file)) if base_file else None,
        "verified": not lt_errors,
    }
    if lt_used:
        payload["labtalk_completed"] = True
    return _apply_origin_error_fields(payload, lt_errors, lt_toast)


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
    plan, plan_err = _prepare_multi_import(
        paths=paths,
        folder=folder,
        pattern=pattern,
        baseline_path=baseline_path,
        dtype=dtype,
    )
    if plan_err or plan is None:
        return plan_err or {"ok": False, "error": "Invalid import parameters."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        res = _import_multiple_files_in_op(
            op,
            file_paths=plan["file_paths"],
            base_file=plan["base_file"],
            dtype_norm=plan["dtype_norm"],
            book_name=book_name,
            shared_x=shared_x,
            keep_dc=keep_dc,
        )
        monitor.absorb_lt_result(res)
        origin_errors, toast_detected = monitor.collect()
        return _apply_origin_error_fields(res, origin_errors, toast_detected)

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


def inspect_worksheet(
    book: str = "",
    sheet: str | int = 0,
    columns: list[str | int] | None = None,
    include_data: bool = False,
    start: int = 0,
    max_rows: int | None = None,
    include_sheets: bool = True,
    mode: str = "sheet",
) -> dict[str, Any]:
    """Inspect workbooks/matrices/sheets or bulk-read column headers & capped data slices.

    Modes:
    - 'sheet' (default): column metadata for one sheet, plus bulk values when include_data=True.
    - 'books': list open workbooks (and sheets when include_sheets=True).
    - 'matrices': list open MatrixBooks.
    - 'notes': list open Notes windows (or read one note when book is set to note name).
    """
    norm_mode = (mode or "sheet").strip().lower()
    if norm_mode == "books":
        return list_workbooks(include_sheets=include_sheets)
    if norm_mode == "matrices":
        return list_matrices(include_sheets=include_sheets)
    if norm_mode == "notes":
        if book.strip():
            return read_note(name=book.strip())
        return list_notes()
    if norm_mode != "sheet":
        return {"ok": False, "error": "mode must be 'sheet', 'books', 'matrices', or 'notes'."}

    start_idx = max(0, int(start))
    row_cap = min(MAX_COLUMN_POINTS, get_max_rows())
    cell_cap = min(MAX_COLUMN_POINTS, get_max_cells())
    req_rows = row_cap if max_rows is None else max(1, int(max_rows))
    eff_row_limit = min(req_rows, row_cap)

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        ncols = int(wks.cols)
        cols_meta: list[dict[str, Any]] = []
        for idx in range(ncols):
            cobj = wks.obj[idx]
            cols_meta.append(
                {
                    "index": idx,
                    "short_name": cobj.GetName(),
                    "long_name": cobj.GetLongName(),
                    "units": cobj.GetUnits(),
                    "comments": cobj.GetComments(),
                    "type": cobj.GetType(),
                }
            )

        payload: dict[str, Any] = {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "rows": int(wks.rows),
            "cols": len(cols_meta),
            "columns": cols_meta,
        }

        if include_data:
            target_cols: list[str | int] = (
                list(columns) if columns else list(range(ncols))
            )
            num_cols = max(1, len(target_cols))
            per_col_by_cells = max(1, cell_cap // num_cols)
            slice_len = min(eff_row_limit, per_col_by_cells)
            capped = (req_rows > row_cap) or (slice_len < req_rows)
            cells_remaining = cell_cap
            data_map: dict[str, list[Any]] = {}
            total_returned = 0
            truncated_by_cells = False
            for col_ref in target_cols:
                if cells_remaining <= 0:
                    truncated_by_cells = True
                    break
                take = min(slice_len, cells_remaining)
                raw = wks.to_list(col_ref)
                sliced = [_sanitize_json_value(v) for v in raw[start_idx : start_idx + take]]
                data_map[str(col_ref)] = sliced
                total_returned += len(sliced)
                cells_remaining -= len(sliced)
            payload["start"] = start_idx
            payload["data"] = data_map
            payload["cells_returned"] = total_returned
            if capped or truncated_by_cells:
                payload["capped_by_limit"] = {
                    "max_rows": row_cap,
                    "max_cells": cell_cap,
                    "rows_per_column": slice_len,
                }
        return payload

    return run_serialized("inspect_worksheet", _op_fn)


def write_worksheet(
    action: str = "set_columns",
    book: str = "",
    sheet: str | int = 0,
    columns: list[dict[str, Any]] | None = None,
    sheet_name: str = "",
    target_name: str = "",
    note_name: str = "",
    note_text: str = "",
    append_note: bool = False,
    note_syntax: int | None = None,
    create_if_missing: bool = True,
) -> dict[str, Any]:
    """Bulk-write columns via whole-column vectors, add/rename sheets, or write Notes."""
    norm_action = (action or "set_columns").strip().lower()
    if norm_action in {"add_sheet", "rename_sheet"}:
        return manage_sheet(
            book=book,
            action="add" if norm_action == "add_sheet" else "rename",
            sheet_name=sheet_name,
            target_name=target_name,
        )
    if norm_action == "write_note":
        return write_note(
            text=note_text,
            name=note_name,
            append=append_note,
            syntax=note_syntax,
        )
    if norm_action != "set_columns":
        return {
            "ok": False,
            "error": "action must be 'set_columns', 'add_sheet', 'rename_sheet', or 'write_note'.",
        }
    if not columns or not isinstance(columns, list):
        return {"ok": False, "error": "columns must be a non-empty list of column specs."}

    validated: list[dict[str, Any]] = []
    for idx, spec in enumerate(columns):
        if not isinstance(spec, dict):
            return {"ok": False, "error": f"columns[{idx}] must be an object."}
        data = spec.get("data")
        if not isinstance(data, list):
            return {"ok": False, "error": f"columns[{idx}].data must be a list."}
        if len(data) > 1_000_000:
            return {"ok": False, "error": f"columns[{idx}].data exceeds 1,000,000 rows limit."}
        validated.append(
            {
                "col": spec.get("col", idx),
                "data": data,
                "long_name": str(spec.get("long_name", "") or ""),
                "units": str(spec.get("units", "") or ""),
                "comments": str(spec.get("comments", "") or ""),
                "axis": str(spec.get("axis", "") or ""),
            }
        )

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

        written: list[dict[str, Any]] = []
        for spec in validated:
            wks.from_list(
                spec["col"],
                spec["data"],
                lname=spec["long_name"],
                units=spec["units"],
                comments=spec["comments"],
                axis=spec["axis"],
            )
            written.append({"col": spec["col"], "rows": len(spec["data"])})

        actual_rows = int(wks.rows) if isinstance(wks.rows, (int, float)) else None
        actual_cols = int(wks.cols) if isinstance(wks.cols, (int, float)) else None
        return {
            "ok": True,
            "action": "set_columns",
            "book": wb.name,
            "sheet": wks.name,
            "rows": actual_rows,
            "cols": actual_cols,
            "columns_written": written,
            "verified": True,
        }

    return run_serialized("write_worksheet", _op_fn)


def capture_window(
    graph_name: str = "",
    width: int = 1200,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Legacy wrapper exporting an Origin graph page as PNG (base64 + metadata)."""
    return capture_graph(
        graph_name=graph_name,
        mode="preview",
        format="png",
        width=width,
        dpi=120,
        speed_mode="auto",
        return_image=True,
        timeout=timeout or 45.0,
    )


_VALID_EXPORT_FORMATS = frozenset({"png", "pdf", "svg", "tif", "eps"})
_VALID_OVERWRITE_POLICIES = frozenset({"replace", "rename", "skip"})


def _resolve_non_interactive_save_path(target: Path, policy: str) -> tuple[Path | None, str | None]:
    """Apply 'replace' | 'rename' | 'skip' overwrite policy without ever prompting."""
    if not target.exists():
        return target, None
    if policy == "replace":
        return target, None
    if policy == "skip":
        return None, f"Skipped export: '{target.name}' already exists (overwrite_policy='skip')."
    # policy == 'rename'
    for idx in range(1, 1000):
        candidate = target.with_name(f"{target.stem}_{idx}{target.suffix}")
        if not candidate.exists():
            return candidate, None
    return None, f"Could not find available filename for '{target.name}'."


def capture_graph(
    graph_name: str = "",
    mode: str = "preview",
    format: str = "png",
    dpi: int | None = None,
    width: int | None = None,
    speed_mode: str = "auto",
    fast_3d_aa: bool | None = None,
    save_path: str = "",
    overwrite_policy: str = "skip",
    return_image: bool = True,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Render an Origin graph or layout window with explicit non-sticky expGraph settings.

    Preview defaults optimize latency and vision tokens (~120 DPI, ~1000 px, Speed Mode on,
    fast 3D anti-aliasing). Publication mode defaults to 300 DPI, 2000 px, Speed Mode off.
    """
    norm_mode = (mode or "preview").strip().lower()
    if norm_mode not in {"preview", "publication"}:
        return {"ok": False, "error": "mode must be 'preview' or 'publication'."}

    norm_fmt = (format or "png").strip().lower().lstrip(".")
    if norm_fmt == "tiff":
        norm_fmt = "tif"
    if norm_fmt not in _VALID_EXPORT_FORMATS:
        return {"ok": False, "error": f"Unsupported format '{format}'. Expected {sorted(_VALID_EXPORT_FORMATS)}."}

    norm_policy = (overwrite_policy or "skip").strip().lower()
    if norm_policy not in _VALID_OVERWRITE_POLICIES:
        return {
            "ok": False,
            "error": "overwrite_policy must be 'replace', 'rename', or 'skip' (never 'ask').",
        }

    norm_speed = (speed_mode or "auto").strip().lower()
    if norm_speed not in {"auto", "on", "off"}:
        return {"ok": False, "error": "speed_mode must be 'auto', 'on', or 'off'."}

    eff_dpi = (
        (120 if norm_mode == "preview" else 300)
        if dpi is None
        else max(72, min(int(dpi), 600))
    )
    eff_width = (
        (1000 if norm_mode == "preview" else 2000)
        if width is None
        else max(200, min(int(width), 4096))
    )
    eff_speed_on = (norm_mode == "preview") if norm_speed == "auto" else (norm_speed == "on")
    eff_fast_3d_aa = (norm_mode == "preview") if fast_3d_aa is None else bool(fast_3d_aa)

    dest_path: Path | None = None
    if save_path and save_path.strip():
        resolved_dest, scope_err = validate_path_in_allowed_dirs(save_path.strip())
        if scope_err or resolved_dest is None:
            return {"ok": False, "error": scope_err or "Invalid save_path."}
        if resolved_dest.suffix.lower().lstrip(".") not in _VALID_EXPORT_FORMATS | {"tiff"}:
            resolved_dest = resolved_dest.with_suffix(f".{norm_fmt}")
        chosen_dest, policy_err = _resolve_non_interactive_save_path(resolved_dest, norm_policy)
        if policy_err or chosen_dest is None:
            return {"ok": False, "skipped": norm_policy == "skip", "error": policy_err or "Save rejected."}
        chosen_dest.parent.mkdir(parents=True, exist_ok=True)
        dest_path = chosen_dest

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        gp = op.find_graph(graph_name) if graph_name else op.find_graph()
        window_name = ""
        window_long_name = ""
        is_layout = False
        is_3d_gl = False
        if gp is not None:
            window_name = gp.name
            window_long_name = gp.lname
            is_3d_gl = _is_3d_opengl_graph(op, gp)
        elif graph_name:
            # Support Layout windows via LabTalk win -a when not found as a Graph page
            escaped_win = graph_name.replace('"', '""')
            lt_res = _exec_labtalk_checked(op, f'win -a "{escaped_win}";')
            monitor.absorb_lt_result(lt_res)
            if not lt_res["labtalk_completed"]:
                return _labtalk_failure_payload(lt_res, graph=graph_name)
            window_name = graph_name
            is_layout = True
        else:
            raise ValueError("No active graph found.")

        def _export_to(target_file: Path) -> tuple[Path | None, dict[str, Any] | None]:
            out_dir = target_file.parent
            out_dir.mkdir(parents=True, exist_ok=True)
            stem = target_file.stem
            # Explicit non-sticky expGraph settings prevent Origin 2021+ per-graph leakage.
            # tr.OpenGLGraph.AntiAlias is ONLY valid on 3D OpenGL graphs (omit on 2D graphs).
            speed_flag = 1 if eff_speed_on else 0
            aa_arg = (
                f" tr.OpenGLGraph.AntiAlias:={2 if eff_fast_3d_aa else 1}"
                if is_3d_gl
                else ""
            )
            escaped_dir = str(out_dir).replace('"', '""')
            escaped_stem = stem.replace('"', '""')
            escaped_win = window_name.replace('"', '""')
            dots_arg = f" tr2.{norm_fmt}.dots:={eff_dpi}" if norm_fmt in {"png", "tif"} else ""
            cmd = (
                f'win -a "{escaped_win}"; '
                f'expGraph type:={norm_fmt} overwrite:=replace path:="{escaped_dir}" '
                f'filename:="{escaped_stem}" tr1.unit:=2 tr1.width:={eff_width}{dots_arg} '
                f'tr.Margin:=tight tr.SpeedMode:={speed_flag}{aa_arg};'
            )
            used_expgraph = False
            lt_res = _exec_labtalk_checked(op, cmd)
            monitor.absorb_lt_result(lt_res)
            if not lt_res["labtalk_completed"]:
                return None, _labtalk_failure_payload(lt_res, graph=window_name)
            if target_file.is_file() and target_file.stat().st_size > 0:
                used_expgraph = True

            if not used_expgraph:
                if gp is None:
                    raise RuntimeError(f"OriginPro did not produce exported {norm_fmt} for '{window_name}'.")
                exported = gp.save_fig(str(target_file), type=norm_fmt, replace=True, width=eff_width)
                if exported and Path(exported).is_file():
                    return Path(exported), None
            return target_file, None

        if dest_path is not None:
            target, export_err = _export_to(dest_path)
            if export_err is not None:
                return export_err
            assert target is not None
            if not target.is_file() or target.stat().st_size == 0:
                raise RuntimeError(f"OriginPro did not produce non-empty file at {target.name}")
            raw = target.read_bytes()
            saved_out = redact_paths(str(target))
        else:
            with tempfile.TemporaryDirectory(prefix="originpro_mcp_cap_") as tmpdir:
                tmp_target = Path(tmpdir) / f"{window_name}.{norm_fmt}"
                target, export_err = _export_to(tmp_target)
                if export_err is not None:
                    return export_err
                assert target is not None
                if not target.is_file() or target.stat().st_size == 0:
                    raise RuntimeError(f"OriginPro did not produce exported {norm_fmt} for '{window_name}'.")
                raw = target.read_bytes()
                saved_out = ""

        if len(raw) > MAX_CAPTURE_IMAGE_BYTES:
            raise RuntimeError(f"Captured image exceeds {MAX_CAPTURE_IMAGE_BYTES} bytes.")

        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": True,
            "graph": window_name,
            "long_name": window_long_name,
            "is_layout": is_layout,
            "is_3d_opengl": is_3d_gl,
            "mode": norm_mode,
            "format": norm_fmt,
            "dpi": eff_dpi,
            "width_requested": eff_width,
            "speed_mode": eff_speed_on,
            "fast_3d_aa": eff_fast_3d_aa,
            "bytes": len(raw),
            "labtalk_completed": True,
            "verified": len(raw) > 0 and not origin_errors,
        }
        if saved_out:
            payload["saved_path"] = saved_out
        if return_image and norm_fmt == "png":
            payload["image_base64"] = base64.b64encode(raw).decode("ascii")
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("capture_graph", _op_fn, timeout=timeout or 45.0)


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
        lt_res = _exec_labtalk_checked(
            op,
            'string __mcp_notes$ = ""; doc -e N { __mcp_notes$ = __mcp_notes$ + "%H|"; };',
        )
        if not lt_res["labtalk_completed"]:
            return _labtalk_failure_payload(lt_res)
        raw = op.get_lt_str("__mcp_notes$")
        names = [n for n in raw.split("|") if n]
        origin_errors = list(lt_res.get("origin_errors") or [])
        return _apply_origin_error_fields(
            {
                "ok": True,
                "count": len(names),
                "notes": names,
                "labtalk_completed": True,
                "verified": not origin_errors,
            },
            origin_errors,
            bool(lt_res.get("toast_detected", False)),
        )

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


_VALID_TICK_DIRECTIONS = {
    "in": 1,
    "out": 2,
    "both": 3,
    "none": 0,
}


def _compute_legend_coords(
    gl: Any,
    lgnd: Any,
    legend_position: str | None,
    xy_series: list[tuple[list[float], list[float]]] | None,
) -> tuple[float, float] | None:
    """Compute legend center (x, y) in data/layer coordinates (with ``legend.attach = 2``)."""
    x_from: float | None = None
    x_to: float | None = None
    y_from: float | None = None
    y_to: float | None = None
    try:
        xlim = gl.xlim
        ylim = gl.ylim
        x_from, x_to = float(xlim[0]), float(xlim[1])
        y_from, y_to = float(ylim[0]), float(ylim[1])
    except Exception:
        pass
    if x_from is None or x_to is None or y_from is None or y_to is None:
        try:
            ax_x_lim = gl.axis("x").limits
            ax_y_lim = gl.axis("y").limits
            x_from, x_to = float(ax_x_lim[0]), float(ax_x_lim[1])
            y_from, y_to = float(ax_y_lim[0]), float(ax_y_lim[1])
        except Exception:
            return None

    x_lo, x_hi = min(x_from, x_to), max(x_from, x_to)
    y_lo, y_hi = min(y_from, y_to), max(y_from, y_to)
    x_span = x_hi - x_lo
    y_span = y_hi - y_lo
    if not (math.isfinite(x_span) and math.isfinite(y_span) and x_span > 0 and y_span > 0):
        return None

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
    norm_pos = (legend_position or "auto").strip().lower()
    if norm_pos in {"top-right", "top-left", "bottom-right", "bottom-left"}:
        eff_dx = min(max(dx, 0.18 * x_span), 0.85 * x_span)
        eff_dy = min(max(dy, 0.14 * y_span), 0.85 * y_span)
        pad_x = min(0.04 * x_span, max(0.0, (x_span - eff_dx) * 0.45))
        pad_y = min(0.05 * y_span, max(0.0, (y_span - eff_dy) * 0.45))
        corner_coords = {
            "top-right": (x_hi - pad_x - eff_dx / 2.0, y_hi - pad_y - eff_dy / 2.0),
            "top-left": (x_lo + pad_x + eff_dx / 2.0, y_hi - pad_y - eff_dy / 2.0),
            "bottom-right": (x_hi - pad_x - eff_dx / 2.0, y_lo + pad_y + eff_dy / 2.0),
            "bottom-left": (x_lo + pad_x + eff_dx / 2.0, y_lo + pad_y + eff_dy / 2.0),
        }
        return corner_coords[norm_pos]
    _, cx, cy = _choose_legend_corner(x_lo, x_hi, y_lo, y_hi, dx, dy, xy_series or [])
    return (cx, cy)


def _position_legend_label(
    gl: Any,
    lgnd: Any,
    legend_position: str | None,
    xy_series: list[tuple[list[float], list[float]]] | None,
    *,
    coords: tuple[float, float] | None = None,
) -> tuple[float, float] | None:
    """Position legend using data/layer coordinates (with ``legend.attach = 2``)."""
    resolved = coords if coords is not None else _compute_legend_coords(gl, lgnd, legend_position, xy_series)
    if resolved is None:
        return None
    cx, cy = resolved
    lgnd.set_float("x", cx)
    lgnd.set_float("y", cy)
    return resolved


def _inspect_legend(lgnd: Any | None) -> dict[str, Any] | None:
    """Read back strictly type-checked legend state (position, frame/background, show, attach)."""
    if lgnd is None:
        return None
    state: dict[str, Any] = {}
    for key in ("x", "y"):
        try:
            val = lgnd.get_float(key)
            if isinstance(val, (int, float)) and not isinstance(val, bool) and math.isfinite(float(val)):
                state[key] = _sanitize_json_value(float(val))
        except Exception:
            pass
    for key in ("background", "show", "attach"):
        try:
            val = lgnd.get_int(key)
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                state[key] = int(val)
        except Exception:
            pass
    return state or None


def _verify_legend_readback(
    legend_state: dict[str, Any] | None,
    actual_x: dict[str, Any],
    actual_y: dict[str, Any],
    *,
    req_frame: bool | None,
    req_position: str | None,
) -> list[str]:
    """Verify legend frame/visibility/quadrant when real numeric readback values are available."""
    if not legend_state:
        return []
    mismatches: list[str] = []
    if req_frame is not None and "background" in legend_state:
        bg = int(legend_state["background"])
        if req_frame and bg <= 0:
            mismatches.append(f"legend_frame requested True (background>=1) != actual background={bg}")
        elif not req_frame and bg != 0:
            mismatches.append(f"legend_frame requested False (background=0) != actual background={bg}")

    if req_position is not None:
        norm_pos = req_position.strip().lower()
        if "show" in legend_state:
            show_val = int(legend_state["show"])
            if norm_pos == "none" and show_val != 0:
                mismatches.append(f"legend_position='none' requested show=0 != actual show={show_val}")
            elif norm_pos != "none" and show_val == 0:
                mismatches.append(f"legend_position='{norm_pos}' requested visible != actual show=0")

        if norm_pos in {"top-right", "top-left", "bottom-right", "bottom-left"}:
            lx = legend_state.get("x")
            ly = legend_state.get("y")
            x_lim = actual_x.get("limits")
            y_lim = actual_y.get("limits")
            if (
                isinstance(lx, (int, float))
                and isinstance(ly, (int, float))
                and isinstance(x_lim, list)
                and len(x_lim) >= 2
                and isinstance(y_lim, list)
                and len(y_lim) >= 2
                and isinstance(x_lim[0], (int, float))
                and isinstance(x_lim[1], (int, float))
                and isinstance(y_lim[0], (int, float))
                and isinstance(y_lim[1], (int, float))
            ):
                x_lo, x_hi = min(float(x_lim[0]), float(x_lim[1])), max(float(x_lim[0]), float(x_lim[1]))
                y_lo, y_hi = min(float(y_lim[0]), float(y_lim[1])), max(float(y_lim[0]), float(y_lim[1]))
                if x_hi > x_lo and y_hi > y_lo:
                    x_mid = 0.5 * (x_lo + x_hi)
                    y_mid = 0.5 * (y_lo + y_hi)
                    eps_x = 0.05 * (x_hi - x_lo)
                    eps_y = 0.05 * (y_hi - y_lo)
                    in_frame = (x_lo - eps_x <= lx <= x_hi + eps_x) and (y_lo - eps_y <= ly <= y_hi + eps_y)
                    want_left = "left" in norm_pos
                    want_top = "top" in norm_pos
                    in_x_half = (lx <= x_mid) if want_left else (lx >= x_mid)
                    in_y_half = (ly >= y_mid) if want_top else (ly <= y_mid)
                    if not (in_frame and in_x_half and in_y_half):
                        mismatches.append(
                            f"legend_position requested '{norm_pos}' but actual (x={lx:.4g}, y={ly:.4g}) "
                            f"is outside expected quadrant in [{x_lo:.4g},{x_hi:.4g}]x[{y_lo:.4g},{y_hi:.4g}]"
                        )
    return mismatches


def _build_batch_style_script(
    fig: dict[str, Any],
    *,
    graph_name: str = "",
    layer: int = 0,
    include_legend: bool = True,
    tick_direction: str | None = None,
    tick_font_size: int | None = None,
    title_font_size: int | None = None,
    font_family: str | None = None,
    legend_frame: bool | None = None,
    legend_position: str | None = None,
    legend_coords: tuple[float, float] | None = None,
) -> str:
    """Assemble batched LabTalk styling commands ending with a single redraw (doc -uw;)."""
    cmds: list[str] = []
    if graph_name.strip():
        escaped_gname = graph_name.strip().replace('"', '""')
        cmds.append(f'win -a "{escaped_gname}";')
    if layer > 0:
        cmds.append(f"page.active = {layer + 1};")

    show_top_right = bool(fig.get("show_top_right_axes", True))
    top_right_ticks = bool(fig.get("top_right_ticks", False))
    axis_mode = 3 if show_top_right else 1
    tick_mode = 1 if top_right_ticks else 0

    tick_pt = int(tick_font_size if tick_font_size is not None else fig.get("axis_tick_font_size", 26))
    title_pt = int(title_font_size if title_font_size is not None else fig.get("axis_title_font_size", 31))
    legend_pt = int(fig.get("legend_font_size", title_pt))
    eff_legend_frame = bool(fig.get("legend_frame", False) if legend_frame is None else legend_frame)
    eff_font = str(font_family or fig.get("font_family") or "").strip().replace('"', "")
    eff_tick_dir = (tick_direction or fig.get("tick_direction") or "in").strip().lower()
    tick_dir_code = _VALID_TICK_DIRECTIONS.get(eff_tick_dir, 1)

    cmds.append(f"layer.x.showAxes = {axis_mode};")
    cmds.append(f"layer.y.showAxes = {axis_mode};")
    cmds.append(f"layer.x2.ticks = {tick_mode};")
    cmds.append(f"layer.y2.ticks = {tick_mode};")
    cmds.append(f"layer.x.ticks = {tick_dir_code};")
    cmds.append(f"layer.y.ticks = {tick_dir_code};")
    cmds.append("layer.x.showLabels = 1;")
    cmds.append("layer.y.showLabels = 1;")
    cmds.append(f"layer.x.label.pt = {tick_pt};")
    cmds.append(f"layer.y.label.pt = {tick_pt};")
    cmds.append(f"xb.fsize = {title_pt};")
    cmds.append(f"yl.fsize = {title_pt};")

    if eff_font:
        cmds.append(f"layer.x.label.font = font({eff_font});")
        cmds.append(f"layer.y.label.font = font({eff_font});")
        cmds.append(f"xb.font = font({eff_font});")
        cmds.append(f"yl.font = font({eff_font});")

    page_w = fig.get("page_width_in")
    page_h = fig.get("page_height_in")
    if isinstance(page_w, (int, float)) and page_w > 0:
        cmds.append(f"page.width = {float(page_w) * 1000.0:.1f};")
    if isinstance(page_h, (int, float)) and page_h > 0:
        cmds.append(f"page.height = {float(page_h) * 1000.0:.1f};")

    if include_legend:
        cmds.append(f"legend.fsize = {legend_pt};")
        cmds.append(f"legend.background = {1 if eff_legend_frame else 0};")
        cmds.append("legend.attach = 2;")
        if eff_font:
            cmds.append(f"legend.font = font({eff_font});")
        if legend_position is not None:
            if legend_position.strip().lower() == "none":
                cmds.append("legend.show = 0;")
            else:
                cmds.append("legend.show = 1;")
        if legend_coords is not None and (
            legend_position is None or legend_position.strip().lower() != "none"
        ):
            cx, cy = legend_coords
            cmds.append(f"legend.x = {cx:.6g};")
            cmds.append(f"legend.y = {cy:.6g};")

    cmds.append("doc -uw;")
    return " ".join(cmds)


def _apply_explicit_style_overrides(
    op: Any,
    gl: Any,
    *,
    graph_name: str = "",
    layer: int = 0,
    xy_series: list[tuple[list[float], list[float]]] | None = None,
    plot_type: str | int = "l",
    palette: str = "auto",
    tick_direction: str | None = None,
    tick_font_size: int | None = None,
    title_font_size: int | None = None,
    font_family: str | None = None,
    line_width_override: float | None = None,
    legend_frame: bool | None = None,
    legend_position: str | None = None,
) -> tuple[dict[str, Any] | None, list[str]]:
    """Apply only explicitly requested styling overrides when ``preset='none'``."""
    cmds: list[str] = []
    mismatches: list[str] = []
    lgnd = gl.label("Legend")
    need_legend = legend_frame is not None or legend_position is not None
    if need_legend and lgnd is None:
        mismatches.append("Legend object not found on graph layer.")

    if tick_direction is not None:
        code = _VALID_TICK_DIRECTIONS.get(tick_direction.strip().lower(), 1)
        cmds.append(f"layer.x.ticks = {code};")
        cmds.append(f"layer.y.ticks = {code};")
        gl.set_int("x.ticks", code)
        gl.set_int("y.ticks", code)
    if tick_font_size is not None:
        pt = int(tick_font_size)
        cmds.append(f"layer.x.label.pt = {pt};")
        cmds.append(f"layer.y.label.pt = {pt};")
        gl.set_int("x.label.pt", pt)
        gl.set_int("y.label.pt", pt)
    if title_font_size is not None:
        pt = int(title_font_size)
        cmds.append(f"xb.fsize = {pt};")
        cmds.append(f"yl.fsize = {pt};")
        for lbl_name in ("xb", "yl"):
            lbl = gl.label(lbl_name)
            if lbl is not None:
                lbl.set_int("fsize", pt)
    if font_family is not None and font_family.strip():
        eff_font = font_family.strip().replace('"', "")
        cmds.append(f"layer.x.label.font = font({eff_font});")
        cmds.append(f"layer.y.label.font = font({eff_font});")
        cmds.append(f"xb.font = font({eff_font});")
        cmds.append(f"yl.font = font({eff_font});")
        if lgnd is not None:
            cmds.append(f"legend.font = font({eff_font});")
    if legend_frame is not None and lgnd is not None:
        bg_val = 1 if legend_frame else 0
        cmds.append(f"legend.background = {bg_val};")
        lgnd.set_int("background", bg_val)
    legend_coords: tuple[float, float] | None = None
    if legend_position is not None and lgnd is not None:
        norm_pos = legend_position.strip().lower()
        if norm_pos == "none":
            cmds.append("legend.show = 0;")
            lgnd.set_int("show", 0)
        else:
            cmds.append("legend.show = 1;")
            cmds.append("legend.attach = 2;")
            lgnd.set_int("show", 1)
            lgnd.set_int("attach", 2)
            legend_coords = _compute_legend_coords(gl, lgnd, legend_position, xy_series)
            if legend_coords is not None:
                cx, cy = legend_coords
                cmds.append(f"legend.x = {cx:.6g};")
                cmds.append(f"legend.y = {cy:.6g};")
                _position_legend_label(gl, lgnd, legend_position, xy_series, coords=legend_coords)

    lt_res: dict[str, Any] | None = None
    if cmds:
        prefix: list[str] = []
        if graph_name.strip():
            escaped_gname = graph_name.strip().replace('"', '""')
            prefix.append(f'win -a "{escaped_gname}";')
        if layer > 0:
            prefix.append(f"page.active = {layer + 1};")
        batch_cmd = " ".join([*prefix, *cmds, "doc -uw;"])
        lt_res = _exec_labtalk_checked(op, batch_cmd)
        if not lt_res["labtalk_completed"]:
            return lt_res, mismatches

    plots = list(gl.plot_list())
    if line_width_override is not None:
        lw = float(line_width_override)
        for dp in plots:
            dp.set_float("line.width", lw)
    if palette in {"sequential", "categorical"}:
        palettes = get_user_preferences().get("color_palettes", {})
        colors = _resolve_plot_colors(palettes, len(plots), plot_type, palette)
        for idx, dp in enumerate(plots):
            if idx < len(colors):
                dp.color = colors[idx]

    return lt_res, mismatches


def _apply_default_graph_style(
    op: Any,
    gl: Any,
    xy_series: list[tuple[list[float], list[float]]] | None = None,
    plot_type: str | int = "l",
    palette: str = "auto",
    *,
    graph_name: str = "",
    layer: int = 0,
    style_override: dict[str, Any] | None = None,
    tick_direction: str | None = None,
    tick_font_size: int | None = None,
    title_font_size: int | None = None,
    font_family: str | None = None,
    line_width_override: float | None = None,
    legend_frame: bool | None = None,
    legend_position: str | None = None,
) -> dict[str, Any]:
    """Apply batched publication styling (single LabTalk redraw transaction) to a 2D layer."""
    prefs = style_override if style_override is not None else get_user_preferences()
    fig = prefs.get("figure_defaults", {})
    palettes = prefs.get("color_palettes", {})

    lgnd = gl.label("Legend")
    include_legend = lgnd is not None
    want_legend_pos = bool(
        include_legend
        and (legend_position is None or legend_position.strip().lower() != "none")
        and (fig.get("legend_auto_place", True) or legend_position)
    )
    legend_coords = (
        _compute_legend_coords(gl, lgnd, legend_position, xy_series)
        if want_legend_pos and lgnd is not None
        else None
    )
    # Keep direct axis/label/legend styling batched in one lt_exec transaction ending with doc -uw;
    batch_cmd = _build_batch_style_script(
        fig,
        graph_name=graph_name,
        layer=layer,
        include_legend=include_legend,
        tick_direction=tick_direction,
        tick_font_size=tick_font_size,
        title_font_size=title_font_size,
        font_family=font_family,
        legend_frame=legend_frame,
        legend_position=legend_position,
        legend_coords=legend_coords,
    )
    lt_res = _exec_labtalk_checked(op, batch_cmd)
    if not lt_res["labtalk_completed"]:
        return lt_res

    # Also apply key layer properties via OriginExt layer API for compatibility
    show_top_right = bool(fig.get("show_top_right_axes", True))
    top_right_ticks = bool(fig.get("top_right_ticks", False))
    axis_mode = 3 if show_top_right else 1
    tick_mode = 1 if top_right_ticks else 0
    tick_pt = int(tick_font_size if tick_font_size is not None else fig.get("axis_tick_font_size", 26))
    title_pt = int(title_font_size if title_font_size is not None else fig.get("axis_title_font_size", 31))

    gl.set_int("x.showAxes", axis_mode)
    gl.set_int("y.showAxes", axis_mode)
    gl.set_int("x2.ticks", tick_mode)
    gl.set_int("y2.ticks", tick_mode)
    gl.set_int("x.showLabels", 1)
    gl.set_int("y.showLabels", 1)
    gl.set_int("x.label.pt", tick_pt)
    gl.set_int("y.label.pt", tick_pt)
    if tick_direction is not None:
        gl.set_int("x.ticks", _VALID_TICK_DIRECTIONS.get(tick_direction.strip().lower(), 1))
        gl.set_int("y.ticks", _VALID_TICK_DIRECTIONS.get(tick_direction.strip().lower(), 1))
    for lbl_name in ("xb", "yl"):
        lbl = gl.label(lbl_name)
        if lbl is not None:
            lbl.set_int("fsize", title_pt)

    line_width = float(line_width_override if line_width_override is not None else fig.get("line_width", 3.0))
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

    if lgnd is None:
        return lt_res
    eff_legend_frame = bool(fig.get("legend_frame", False) if legend_frame is None else legend_frame)
    lgnd.set_int("fsize", int(fig.get("legend_font_size", 31)))
    lgnd.set_int("background", 1 if eff_legend_frame else 0)
    lgnd.set_int("attach", 2)

    if legend_position and legend_position.strip().lower() == "none":
        lgnd.set_int("show", 0)
        return lt_res

    if legend_position is not None:
        lgnd.set_int("show", 1)

    if not fig.get("legend_auto_place", True) and not legend_position:
        return lt_res

    _position_legend_label(gl, lgnd, legend_position, xy_series, coords=legend_coords)
    return lt_res


def _validate_template_arg(template: str) -> tuple[str, str | None]:
    """Validate template path against ORIGIN_ALLOWED_DIRS when referencing a .otp/.otpu file."""
    clean = (template or "").strip()
    if not clean:
        return "", None
    looks_like_path = (
        "\\" in clean
        or "/" in clean
        or clean.lower().endswith((".otp", ".otpu"))
    )
    if not looks_like_path:
        return clean, None
    resolved, err = validate_path_in_allowed_dirs(clean)
    if err or resolved is None:
        return "", err or "Invalid template path."
    if not resolved.is_file():
        return "", f"Template file not found: {redact_paths(str(resolved))}"
    return str(resolved), None


def _verify_axis_readback(
    actual_ax: dict[str, Any],
    *,
    label: str,
    req_from: float | None,
    req_to: float | None,
    req_scale: str | int | None,
    req_title: str | None,
) -> list[str]:
    mismatches: list[str] = []
    limits = actual_ax.get("limits")
    if isinstance(limits, list) and len(limits) >= 2:
        if req_from is not None and isinstance(limits[0], (int, float)):
            if not math.isclose(float(limits[0]), float(req_from), rel_tol=1e-3, abs_tol=1e-6):
                mismatches.append(f"{label}_from requested {req_from} != actual {limits[0]}")
        if req_to is not None and isinstance(limits[1], (int, float)):
            if not math.isclose(float(limits[1]), float(req_to), rel_tol=1e-3, abs_tol=1e-6):
                mismatches.append(f"{label}_to requested {req_to} != actual {limits[1]}")
    if req_scale is not None:
        expected_name = (
            _AXIS_SCALE_NAMES.get(req_scale, str(req_scale))
            if isinstance(req_scale, int)
            else str(req_scale).lower()
        )
        actual_name = str(actual_ax.get("scale", "")).lower()
        if actual_name and actual_name != expected_name:
            mismatches.append(f"{label}_scale requested '{expected_name}' != actual '{actual_name}'")
    if req_title is not None and str(actual_ax.get("title", "")) != req_title:
        mismatches.append(f"{label}_title requested {req_title!r} != actual {actual_ax.get('title')!r}")
    return mismatches


def plot_and_style_graph(
    graph_name: str = "",
    book: str = "",
    sheet: str | int = 0,
    x_col: str | int = 0,
    y_cols: list[str | int] | None = None,
    plot_type: str | int = "l",
    template: str = "",
    long_name: str = "",
    preset: str = "default",
    palette: str = "auto",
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
    tick_direction: str | None = None,
    tick_font_size: int | None = None,
    title_font_size: int | None = None,
    font_family: str | None = None,
    line_width: float | None = None,
    legend_position: str | None = None,
    legend_frame: bool | None = None,
    house_style: dict[str, Any] | None = None,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Create or restyle a graph page in one batched COM/LabTalk transaction with readback."""
    if layer < 0:
        return {"ok": False, "error": "layer must be >= 0."}
    for scale_val, label in ((x_scale, "x"), (y_scale, "y")):
        err = _validate_axis_scale(scale_val, label)
        if err:
            return {"ok": False, "error": err}
    if palette not in _VALID_PALETTE_MODES:
        return {
            "ok": False,
            "error": f"Invalid palette '{palette}'. Expected one of {sorted(_VALID_PALETTE_MODES)}.",
        }
    norm_preset = (preset or "default").strip().lower()
    valid_presets = {"default", "acs_single", "acs_double", "nature_single", "nature_double", "house_style", "none"}
    if norm_preset not in valid_presets:
        return {"ok": False, "error": f"Invalid preset '{preset}'. Expected one of {sorted(valid_presets)}."}

    tpl_resolved, tpl_err = _validate_template_arg(template)
    if tpl_err:
        return {"ok": False, "error": tpl_err}

    creating_new = not graph_name.strip()
    target_y_cols: list[str | int] = []
    if creating_new:
        target_y_cols = [1] if y_cols is None else list(y_cols)
        if not target_y_cols:
            return {"ok": False, "error": "y_cols must contain at least one column when creating a graph."}
        if isinstance(plot_type, str):
            if plot_type not in _VALID_PLOT_TYPES:
                return {
                    "ok": False,
                    "error": f"Invalid plot_type '{plot_type}'. Expected one of {sorted(_VALID_PLOT_TYPES)} or an integer.",
                }
        elif not isinstance(plot_type, int):
            return {"ok": False, "error": "plot_type must be a string or integer."}

    if tick_direction is not None and tick_direction.strip().lower() not in _VALID_TICK_DIRECTIONS:
        return {"ok": False, "error": f"tick_direction must be one of {sorted(_VALID_TICK_DIRECTIONS)}."}

    eff_house_style = house_style
    if norm_preset == "house_style" and eff_house_style is None:
        eff_house_style = sessions.load_house_style_profile()
    style_bundle = resolve_style_preset(norm_preset, house_style=eff_house_style) if norm_preset != "none" else None

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        xy_series: list[tuple[list[float], list[float]]] = []
        wb_name = ""
        wks_name = ""

        if creating_new:
            wks = _resolve_worksheet(op, book=book, sheet=sheet)
            wb = wks.get_book()
            wb_name = wb.name
            wks_name = wks.name
            gp = op.new_graph(lname=long_name, template=tpl_resolved)
            if gp is None:
                raise RuntimeError("OriginPro failed to create a new graph page.")
            gl = gp[0]
            for yc in target_y_cols:
                dp = gl.add_plot(wks, coly=yc, colx=x_col, type=plot_type)
                if dp is None:
                    raise RuntimeError(f"Failed to add plot for x={x_col!r}, y={yc!r}.")
            gl.rescale()
            xy_series = _collect_xy_series(wks, x_col, target_y_cols)
        else:
            gp = op.find_graph(graph_name.strip())
            if gp is None:
                raise ValueError(f"Graph '{graph_name.strip()}' not found.")
            layers = list(gp)
            if layer >= len(layers):
                raise IndexError(f"Layer index {layer} out of range (graph has {len(layers)} layers).")
            gl = layers[layer]
            if y_cols:
                wks = _resolve_worksheet(op, book=book, sheet=sheet)
                for yc in y_cols:
                    gl.add_plot(wks, coly=yc, colx=x_col, type=plot_type)
                xy_series = _collect_xy_series(wks, x_col, list(y_cols))
            if rescale:
                gl.rescale()

        extra_mismatches: list[str] = []
        lt_completed: bool | None = None
        target_lname = long_name.strip()
        if not creating_new and target_lname:
            gp.lname = target_lname
            actual_lname = str(getattr(gp, "lname", "") or "")
            if actual_lname != target_lname:
                esc_gn = str(gp.name).replace('"', '""')
                esc_ln = target_lname.replace('"', '""')
                lt_res = _exec_labtalk_checked(
                    op, f'win -a "{esc_gn}"; page.longname$ = "{esc_ln}";'
                )
                monitor.absorb_lt_result(lt_res)
                if not lt_res["labtalk_completed"]:
                    return _labtalk_failure_payload(lt_res, graph=gp.name)
                lt_completed = True
                actual_lname = str(getattr(gp, "lname", "") or "")
                if actual_lname != target_lname:
                    extra_mismatches.append(
                        f"long_name requested {target_lname!r} != actual {actual_lname!r}"
                    )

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

        has_explicit_overrides = any(
            v is not None
            for v in (
                tick_direction,
                tick_font_size,
                title_font_size,
                font_family,
                line_width,
                legend_position,
                legend_frame,
            )
        ) or palette in {"sequential", "categorical"}

        if style_bundle is not None:
            if (
                legend_frame is not None
                or (legend_position is not None and legend_position.strip().lower() != "none")
            ) and gl.label("Legend") is None:
                extra_mismatches.append("Legend object not found on graph layer.")
            lt_res = _apply_default_graph_style(
                op,
                gl,
                xy_series=xy_series,
                plot_type=plot_type,
                palette=palette,
                graph_name=str(gp.name),
                layer=layer,
                style_override=style_bundle,
                tick_direction=tick_direction,
                tick_font_size=tick_font_size,
                title_font_size=title_font_size,
                font_family=font_family,
                line_width_override=line_width,
                legend_frame=legend_frame,
                legend_position=legend_position,
            )
            monitor.absorb_lt_result(lt_res)
            if not lt_res["labtalk_completed"]:
                return _labtalk_failure_payload(lt_res, graph=gp.name)
            lt_completed = True
        elif has_explicit_overrides:
            lt_res, ov_mismatches = _apply_explicit_style_overrides(
                op,
                gl,
                graph_name=str(gp.name),
                layer=layer,
                xy_series=xy_series,
                plot_type=plot_type,
                palette=palette,
                tick_direction=tick_direction,
                tick_font_size=tick_font_size,
                title_font_size=title_font_size,
                font_family=font_family,
                line_width_override=line_width,
                legend_frame=legend_frame,
                legend_position=legend_position,
            )
            monitor.absorb_lt_result(lt_res)
            extra_mismatches.extend(ov_mismatches)
            if lt_res is not None:
                if not lt_res["labtalk_completed"]:
                    return _labtalk_failure_payload(lt_res, graph=gp.name)
                lt_completed = True

        # Verification-first readback: report what Origin actually did
        actual_x = _inspect_axis(gl, "x")
        actual_y = _inspect_axis(gl, "y")
        legend_state = _inspect_legend(gl.label("Legend"))
        plot_count = len(list(gl.plot_list()))
        layer_count = len(list(gp))
        mismatches = (
            extra_mismatches
            + _verify_axis_readback(
                actual_x, label="x", req_from=x_from, req_to=x_to, req_scale=x_scale, req_title=x_title
            )
            + _verify_axis_readback(
                actual_y, label="y", req_from=y_from, req_to=y_to, req_scale=y_scale, req_title=y_title
            )
            + _verify_legend_readback(
                legend_state,
                actual_x,
                actual_y,
                req_frame=legend_frame,
                req_position=legend_position,
            )
        )
        if creating_new and plot_count == 0:
            mismatches.append("plot_count is 0 after creating graph.")

        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": True,
            "graph": gp.name,
            "long_name": gp.lname,
            "created": creating_new,
            "layer": layer,
            "layer_count": layer_count,
            "plot_count": plot_count,
            "preset": norm_preset,
            "palette": palette if (norm_preset != "none" or palette in {"sequential", "categorical"}) else "none",
            "x_axis": actual_x,
            "y_axis": actual_y,
            "uses_master_page": _graph_uses_master_page(op, gp),
            "verified": not mismatches and not origin_errors,
        }
        if legend_state is not None:
            payload["legend"] = legend_state
        if lt_completed is not None:
            payload["labtalk_completed"] = lt_completed
        if wb_name:
            payload["book"] = wb_name
            payload["sheet"] = wks_name
        if mismatches:
            payload["mismatches"] = mismatches
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("plot_and_style_graph", _op_fn, timeout=timeout or 45.0)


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
            lt_res = _apply_default_graph_style(
                op,
                gl,
                xy_series=xy_series,
                plot_type=plot_type,
                palette=palette,
                graph_name=str(gp.name),
            )
            if not lt_res["labtalk_completed"]:
                return _labtalk_failure_payload(lt_res, graph=gp.name)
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
            "uses_master_page": _graph_uses_master_page(op, gp),
            "layer_count": len(layers),
            "layers": layers,
        }

    return run_serialized("inspect_graph", _op_fn)


def _pick_stat(stats: dict[str, Any], *keys: str) -> Any:
    for key in keys:
        if key in stats:
            val = _sanitize_json_value(stats[key])
            if val is not None:
                return val
    return None


def _extract_nlfit_stats(
    raw: dict[str, Any],
    extracted_params: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Extract normalized NLFit statistics across OriginPro 2025 result() key layouts."""
    flat_stats = _flatten_fit_stats(raw)
    r_squared = _pick_stat(flat_stats, "cod", "cod1", "RSqCOD", "R-Square (COD)", "RSq", "R2")
    adj_r_squared = _pick_stat(flat_stats, "adjr", "adjr1", "AdjRSq", "Adj. R-Square")
    reduced_chi_square = _pick_stat(
        flat_stats, "chisqr", "chisqr1", "reduced_chisq", "ReducedChiSq", "Reduced Chi-Sqr", "redchi"
    )
    chi_square = _pick_stat(flat_stats, "chisq", "chisq1", "ChiSq", "Chi-Sqr", "chi2")
    residual_sum_of_squares = _pick_stat(
        flat_stats, "ssr", "ssr1", "RSS", "Residual Sum of Squares"
    )
    dof = _pick_stat(flat_stats, "dof", "dof1", "DOF", "Degrees of Freedom")
    n_points = _pick_stat(
        flat_stats,
        "npts",
        "npts1",
        "pts",
        "pts1",
        "N",
        "n",
        "Points",
        "Number of Points",
        "NumPoints",
        "n_points",
        "ndata",
    )
    iterations_run = _pick_stat(flat_stats, "niter", "Iterations", "NIter")
    fit_status = _pick_stat(flat_stats, "fitstatus", "fitstatus1", "status", "Status", "conv")

    if chi_square is None:
        if (
            isinstance(reduced_chi_square, (int, float))
            and not isinstance(reduced_chi_square, bool)
            and isinstance(dof, (int, float))
            and not isinstance(dof, bool)
            and float(dof) > 0
        ):
            chi_square = float(reduced_chi_square) * float(dof)
        elif isinstance(residual_sum_of_squares, (int, float)) and not isinstance(residual_sum_of_squares, bool):
            chi_square = float(residual_sum_of_squares)

    if (
        reduced_chi_square is None
        and isinstance(chi_square, (int, float))
        and not isinstance(chi_square, bool)
        and isinstance(dof, (int, float))
        and not isinstance(dof, bool)
        and float(dof) > 0
    ):
        reduced_chi_square = float(chi_square) / float(dof)

    if n_points is None and isinstance(dof, (int, float)) and not isinstance(dof, bool):
        n_free_params = sum(1 for p in extracted_params.values() if p.get("fixed") is not True)
        n_points = int(round(float(dof))) + n_free_params

    if isinstance(n_points, float) and n_points.is_integer():
        n_points = int(n_points)
    if isinstance(dof, float) and dof.is_integer():
        dof = int(dof)

    converged: bool | None = None
    if isinstance(fit_status, (int, float)) and not isinstance(fit_status, bool):
        converged = int(fit_status) in {1, 100}
    elif isinstance(fit_status, str):
        converged = "converg" in fit_status.lower() or "success" in fit_status.lower()

    return {
        "r_squared": r_squared,
        "adj_r_squared": adj_r_squared,
        "reduced_chi_square": reduced_chi_square,
        "chi_square": chi_square,
        "residual_sum_of_squares": residual_sum_of_squares,
        "n_points": n_points,
        "dof": dof,
        "iterations_run": iterations_run,
        "fit_status": fit_status,
        "converged": converged,
    }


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
        monitor = _OriginErrorMonitor()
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

        origin_errors, toast_detected = monitor.collect()
        return _apply_origin_error_fields(
            {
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
                "verified": not origin_errors,
                "details": _sanitize_json_value(raw),
            },
            origin_errors,
            toast_detected,
        )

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


def fit_curve(
    book: str = "",
    sheet: str | int = 0,
    x_col: str | int = 0,
    y_col: str | int = 1,
    model: str = "linear",
    params: dict[str, float] | None = None,
    fixed_params: dict[str, float | bool] | None = None,
    fix_intercept: float | None = None,
    iterations: int | None = 100,
    create_report: bool = False,
    include_raw_details: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Fast report-free linear or nonlinear fit returning verified parameters, errors, and R²."""
    clean_model = (model or "linear").strip()
    if not clean_model:
        return {"ok": False, "error": "model must be non-empty ('linear' or an NLFit function name)."}
    if clean_model.lower() != "linear" and iterations is not None and int(iterations) < 1:
        return {"ok": False, "error": "iterations must be >= 1 when specified."}

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        wks = _resolve_worksheet(op, book=book, sheet=sheet)
        wb = wks.get_book()
        warnings: list[str] = []

        if clean_model.lower() == "linear":
            lr = op.LinearFit()
            lr.set_data(wks, x_col, y_col)
            if fix_intercept is not None:
                lr.fix_intercept(float(fix_intercept))
            raw = lr.result() or {}
            report_created = False
            if create_report:
                try:
                    lr.report()
                    report_created = True
                except Exception as exc:
                    warnings.append(f"Report generation failed: {exc}")

            params_node = raw.get("Parameters") if isinstance(raw.get("Parameters"), dict) else {}
            slope_node = params_node.get("Slope") if isinstance(params_node.get("Slope"), dict) else {}
            intercept_node = params_node.get("Intercept") if isinstance(params_node.get("Intercept"), dict) else {}
            stats = _flatten_fit_stats(raw)
            slope_val = _sanitize_json_value(slope_node.get("Value"))
            int_val = _sanitize_json_value(intercept_node.get("Value"))
            if slope_val is None or int_val is None:
                warnings.append("Missing slope or intercept in linear fit result.")
            origin_errors, toast_detected = monitor.collect()
            payload: dict[str, Any] = {
                "ok": True,
                "book": wb.name,
                "sheet": wks.name,
                "x_col": x_col,
                "y_col": y_col,
                "model": "linear",
                "fixed_intercept": fix_intercept,
                "slope": slope_val,
                "slope_err": _sanitize_json_value(slope_node.get("Error")),
                "intercept": int_val,
                "intercept_err": _sanitize_json_value(intercept_node.get("Error")),
                "r_squared": _pick_stat(stats, "RSqCOD", "R-Square (COD)", "RSq", "R2"),
                "adj_r_squared": _pick_stat(stats, "AdjRSq", "Adj. R-Square"),
                "residual_sum_of_squares": _pick_stat(stats, "RSS", "SSR", "Residual Sum of Squares"),
                "pearson_r": _pick_stat(stats, "PearsonR", "Pearson's r", "Correlation", "Rvalue"),
                "n_points": _pick_stat(stats, "N", "Points", "Number of Points"),
                "dof": _pick_stat(stats, "DOF", "Degrees of Freedom"),
                "report_created": report_created,
                "verified": not warnings and not origin_errors,
            }
            if warnings:
                payload["warnings"] = warnings
            if include_raw_details:
                payload["details"] = _sanitize_json_value(raw)
            return _apply_origin_error_fields(payload, origin_errors, toast_detected)

        nl = op.NLFit(clean_model)
        nl.set_data(wks, x_col, y_col)
        if params:
            for p_name, p_val in params.items():
                nl.set_param(str(p_name), float(p_val))
        if fixed_params:
            for p_name, p_val in fixed_params.items():
                nl.fix_param(str(p_name), p_val if isinstance(p_val, bool) else float(p_val))
        iter_arg: str | int = "" if iterations is None else min(int(iterations), 10_000)
        nl.fit(iter_arg)
        raw = nl.result() or {}
        report_created = False
        if create_report:
            try:
                nl.report()
                report_created = True
            except Exception as exc:
                warnings.append(f"Report generation failed: {exc}")

        extracted = _extract_nlfit_parameters(raw)
        nl_stats = _extract_nlfit_stats(raw, extracted)
        if nl_stats["converged"] is False:
            warnings.append(f"Fit did not converge (status={nl_stats['fit_status']!r}).")
        if not extracted:
            warnings.append("No fitted parameters returned by NLFit.result().")

        origin_errors, toast_detected = monitor.collect()
        payload = {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "x_col": x_col,
            "y_col": y_col,
            "model": clean_model,
            "parameters": extracted,
            **nl_stats,
            "report_created": report_created,
            "verified": not warnings and not origin_errors,
        }
        if warnings:
            payload["warnings"] = warnings
        if include_raw_details:
            payload["details"] = _sanitize_json_value(raw)
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("fit_curve", _op_fn, timeout=timeout or 60.0)


def batch_analyze(
    paths: list[str] | None = None,
    folder: str = "",
    pattern: str = "*.txt",
    baseline_path: str = "",
    shared_x: bool = True,
    dtype: str = "double",
    keep_dc: bool = False,
    book: str = "",
    sheet: str | int = 0,
    xy_pairs: list[dict[str, Any]] | None = None,
    fit_model: str = "",
    params: dict[str, float] | None = None,
    fixed_params: dict[str, float | bool] | None = None,
    create_report: bool = False,
    plot: bool = False,
    preset: str = "default",
    palette: str = "auto",
    template: str = "",
    x_title: str | None = None,
    y_title: str | None = None,
    house_style: dict[str, Any] | None = None,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Batch-import, optionally fit (report-free), and plot multiple datasets in one call."""
    importing = bool(paths) or bool(folder.strip())
    import_plan: dict[str, Any] | None = None
    if importing:
        import_plan, plan_err = _prepare_multi_import(
            paths=paths,
            folder=folder,
            pattern=pattern,
            baseline_path=baseline_path,
            dtype=dtype,
        )
        if plan_err or import_plan is None:
            return plan_err or {"ok": False, "error": "Invalid import parameters."}

    tpl_resolved, tpl_err = _validate_template_arg(template)
    if tpl_err:
        return {"ok": False, "error": tpl_err}

    clean_model = (fit_model or "").strip()

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        monitor = _OriginErrorMonitor()
        if importing and import_plan is not None:
            imp_res = _import_multiple_files_in_op(
                op,
                file_paths=import_plan["file_paths"],
                base_file=import_plan["base_file"],
                dtype_norm=import_plan["dtype_norm"],
                book_name=book,
                shared_x=shared_x,
                keep_dc=keep_dc,
            )
            monitor.absorb_lt_result(imp_res)
            if not imp_res.get("ok"):
                origin_errors, toast_detected = monitor.collect()
                return _apply_origin_error_fields(imp_res, origin_errors, toast_detected)
            target_book = str(imp_res.get("book", ""))
            target_sheet: str | int = str(imp_res.get("sheet", ""))
            imported_files = imp_res.get("file_stems", [])
        else:
            target_book = book
            target_sheet = sheet
            imported_files = []

        wks = _resolve_worksheet(op, book=target_book, sheet=target_sheet)
        wb = wks.get_book()
        ncols = int(wks.cols)

        pairs: list[tuple[str | int, str | int, str]] = []
        if xy_pairs:
            for item in xy_pairs:
                xc = item.get("x_col", 0)
                yc = item.get("y_col", 1)
                lbl = str(item.get("label") or f"col_{yc}")
                pairs.append((xc, yc, lbl))
        else:
            if importing and not shared_x:
                for idx in range(1, ncols, 2):
                    lbl = imported_files[idx // 2] if (idx // 2) < len(imported_files) else f"col_{idx}"
                    pairs.append((idx - 1, idx, lbl))
            else:
                for idx in range(1, ncols):
                    lbl = imported_files[idx - 1] if (idx - 1) < len(imported_files) else f"col_{idx}"
                    pairs.append((0, idx, lbl))

        results: list[dict[str, Any]] = []
        failures: list[dict[str, Any]] = []

        if clean_model:
            for xc, yc, lbl in pairs:
                try:
                    if clean_model.lower() == "linear":
                        lr = op.LinearFit()
                        lr.set_data(wks, xc, yc)
                        raw = lr.result() or {}
                        if create_report:
                            lr.report()
                        pnode = raw.get("Parameters") if isinstance(raw.get("Parameters"), dict) else {}
                        stats = _flatten_fit_stats(raw)
                        results.append(
                            {
                                "label": lbl,
                                "x_col": xc,
                                "y_col": yc,
                                "slope": _sanitize_json_value((pnode.get("Slope") or {}).get("Value")),
                                "intercept": _sanitize_json_value((pnode.get("Intercept") or {}).get("Value")),
                                "r_squared": _pick_stat(stats, "RSqCOD", "R-Square (COD)", "RSq", "R2"),
                                "converged": True,
                            }
                        )
                    else:
                        nl = op.NLFit(clean_model)
                        nl.set_data(wks, xc, yc)
                        if params:
                            for pn, pv in params.items():
                                nl.set_param(str(pn), float(pv))
                        if fixed_params:
                            for pn, pv in fixed_params.items():
                                nl.fix_param(str(pn), pv if isinstance(pv, bool) else float(pv))
                        nl.fit(100)
                        raw = nl.result() or {}
                        if create_report:
                            nl.report()
                        ext_params = _extract_nlfit_parameters(raw)
                        nl_stats = _extract_nlfit_stats(raw, ext_params)
                        results.append(
                            {
                                "label": lbl,
                                "x_col": xc,
                                "y_col": yc,
                                "r_squared": nl_stats["r_squared"],
                                "converged": nl_stats["converged"],
                                "parameters": ext_params,
                            }
                        )
                except Exception as exc:
                    failures.append({"label": lbl, "x_col": xc, "y_col": yc, "error": redact_paths(str(exc))})

        graph_name_out: str | None = None
        lt_completed: bool | None = True if (importing and imp_res.get("labtalk_completed")) else None
        if plot and pairs:
            gp = op.new_graph(template=tpl_resolved)
            if gp is not None:
                gl = gp[0]
                for xc, yc, _lbl in pairs:
                    gl.add_plot(wks, coly=yc, colx=xc, type="l")
                gl.rescale()
                if x_title is not None:
                    gl.axis("x").title = x_title
                if y_title is not None:
                    gl.axis("y").title = y_title
                if (preset or "default").strip().lower() != "none":
                    style_bundle = resolve_style_preset(preset, house_style=house_style)
                    xy_series = _collect_xy_series(wks, pairs[0][0], [p[1] for p in pairs])
                    lt_res = _apply_default_graph_style(
                        op,
                        gl,
                        xy_series=xy_series,
                        plot_type="l",
                        palette=palette,
                        graph_name=str(gp.name),
                        style_override=style_bundle,
                    )
                    monitor.absorb_lt_result(lt_res)
                    if not lt_res["labtalk_completed"]:
                        return _labtalk_failure_payload(
                            lt_res,
                            book=wb.name,
                            sheet=wks.name,
                            graph=gp.name,
                        )
                    lt_completed = True
                graph_name_out = gp.name

        origin_errors, toast_detected = monitor.collect()
        payload: dict[str, Any] = {
            "ok": True,
            "book": wb.name,
            "sheet": wks.name,
            "datasets_count": len(pairs),
            "imported": importing,
            "fit_model": clean_model or None,
            "report_created": bool(create_report) if clean_model else False,
            "results": results,
            "failures": failures,
            "verified": not failures and not origin_errors,
        }
        if lt_completed is not None:
            payload["labtalk_completed"] = lt_completed
        if graph_name_out:
            payload["graph"] = graph_name_out
        return _apply_origin_error_fields(payload, origin_errors, toast_detected)

    return run_serialized("batch_analyze", _op_fn, timeout=timeout or 120.0)


def _rgb_to_hex(color: Any) -> str | None:
    if isinstance(color, (tuple, list)) and len(color) == 3:
        try:
            r, g, b = (int(color[0]), int(color[1]), int(color[2]))
            if 0 <= r <= 255 and 0 <= g <= 255 and 0 <= b <= 255:
                return f"#{r:02X}{g:02X}{b:02X}"
        except (TypeError, ValueError):
            return None
    return None


def _modal_value(values: list[Any]) -> Any:
    if not values:
        return None
    counts: dict[Any, int] = {}
    for v in values:
        counts[v] = counts.get(v, 0) + 1
    return max(counts.items(), key=lambda kv: kv[1])[0]


def profile_project(
    save_profile: bool = False,
    max_graphs: int = 10,
    max_books: int = 20,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Inspect an OriginPro project to summarize workflow patterns and lab house style.

    Captures folder hierarchy summary, workbook/column naming & units, graph fonts/colors/
    dimensions/ticks, detected templates, and fit patterns. Optionally merges a compact,
    redacted house-style profile into local session storage (save_profile=True).
    """
    max_graphs = max(1, min(int(max_graphs), 50))
    max_books = max(1, min(int(max_books), 100))

    def _op_fn() -> dict[str, Any]:
        op = _attach_existing_origin()
        folders: list[str] = []
        max_depth_seen = 0

        def _walk(fobj: Any, depth: int) -> None:
            nonlocal max_depth_seen
            max_depth_seen = max(max_depth_seen, depth)
            p_attr = getattr(fobj, "Path", "")
            p_val = p_attr() if callable(p_attr) else p_attr
            if isinstance(p_val, str) and p_val:
                folders.append(redact_paths(p_val))
            try:
                for sub in getattr(fobj, "Folders", ()):
                    if len(folders) >= 100:
                        break
                    _walk(sub, depth + 1)
            except Exception:
                pass

        try:
            root = op.pe.root_folder()
            _walk(root.obj, 1)
        except Exception:
            pass

        book_names: list[str] = []
        col_long_names: list[str] = []
        units_seen: dict[str, int] = {}
        fit_sheets: list[str] = []
        for wb in list(op.pages("w"))[:max_books]:
            bname = str(getattr(wb, "name", "") or "")
            if bname:
                book_names.append(bname)
            try:
                for wks in wb:
                    sname = str(getattr(wks, "name", "") or "")
                    if "fit" in sname.lower():
                        fit_sheets.append(f"{bname}!{sname}")
                    ncols = int(wks.cols) if isinstance(wks.cols, (int, float)) else 0
                    for c_idx in range(min(ncols, 30)):
                        try:
                            cobj = wks.obj[c_idx]
                            ln = cobj.GetLongName()
                            un = cobj.GetUnits()
                            if isinstance(ln, str) and ln.strip() and len(col_long_names) < 25:
                                col_long_names.append(ln.strip())
                            if isinstance(un, str) and un.strip():
                                key = un.strip()
                                units_seen[key] = units_seen.get(key, 0) + 1
                        except Exception:
                            pass
            except Exception:
                pass

        tick_pts: list[int] = []
        title_pts: list[int] = []
        legend_pts: list[int] = []
        line_widths: list[float] = []
        symbol_sizes: list[int] = []
        palette_hex: list[str] = []
        templates_seen: list[str] = []
        tick_dirs: list[int] = []
        show_top_right_vals: list[bool] = []
        graph_names: list[str] = []
        master_page_graphs: list[str] = []

        for gp in list(op.pages("g"))[:max_graphs]:
            gname = str(getattr(gp, "name", "") or "")
            if gname:
                graph_names.append(gname)
            if _graph_uses_master_page(op, gp):
                master_page_graphs.append(gname)
            try:
                tpl = gp.get_str("template")
                if isinstance(tpl, str) and tpl.strip() and tpl.strip() not in templates_seen:
                    templates_seen.append(tpl.strip())
            except Exception:
                pass
            try:
                gl = gp[0]
                tp = gl.get_int("x.label.pt")
                if isinstance(tp, (int, float)) and not isinstance(tp, bool) and tp > 0:
                    tick_pts.append(int(tp))
                td = gl.get_int("x.ticks")
                if isinstance(td, (int, float)) and not isinstance(td, bool):
                    tick_dirs.append(int(td))
                sa = gl.get_int("x.showAxes")
                if isinstance(sa, (int, float)) and not isinstance(sa, bool):
                    show_top_right_vals.append(int(sa) == 3)
                xb = gl.label("xb")
                if xb is not None:
                    fs = xb.get_int("fsize")
                    if isinstance(fs, (int, float)) and not isinstance(fs, bool) and fs > 0:
                        title_pts.append(int(fs))
                lg = gl.label("Legend")
                if lg is not None:
                    lfs = lg.get_int("fsize")
                    if isinstance(lfs, (int, float)) and not isinstance(lfs, bool) and lfs > 0:
                        legend_pts.append(int(lfs))
                for dp in list(gl.plot_list())[:12]:
                    try:
                        lw = dp.get_float("line.width")
                        if isinstance(lw, (int, float)) and not isinstance(lw, bool) and lw > 0:
                            line_widths.append(round(float(lw), 2))
                    except Exception:
                        pass
                    try:
                        ss = dp.symbol_size
                        if isinstance(ss, (int, float)) and not isinstance(ss, bool) and ss > 0:
                            symbol_sizes.append(int(ss))
                    except Exception:
                        pass
                    try:
                        hx = _rgb_to_hex(dp.color)
                        if hx and hx not in palette_hex and len(palette_hex) < 12:
                            palette_hex.append(hx)
                    except Exception:
                        pass
            except Exception:
                pass

        rev_tick_map = {1: "in", 2: "out", 3: "both", 0: "none"}
        fig_profile: dict[str, Any] = {}
        if tick_pts:
            fig_profile["axis_tick_font_size"] = _modal_value(tick_pts)
        if title_pts:
            fig_profile["axis_title_font_size"] = _modal_value(title_pts)
        if legend_pts:
            fig_profile["legend_font_size"] = _modal_value(legend_pts)
        if line_widths:
            fig_profile["line_width"] = _modal_value(line_widths)
        if symbol_sizes:
            fig_profile["symbol_size"] = _modal_value(symbol_sizes)
        if tick_dirs:
            modal_td = _modal_value(tick_dirs)
            if modal_td in rev_tick_map:
                fig_profile["tick_direction"] = rev_tick_map[modal_td]
        if show_top_right_vals:
            fig_profile["show_top_right_axes"] = bool(_modal_value(show_top_right_vals))

        style_summary: dict[str, Any] = {"figure_defaults": fig_profile}
        if palette_hex:
            style_summary["color_palettes"] = {"categorical_traces": palette_hex}
        if templates_seen:
            style_summary["templates"] = templates_seen

        top_units = sorted(units_seen.items(), key=lambda kv: -kv[1])[:12]
        profile_saved = False
        saved_profile: dict[str, Any] | None = None
        if save_profile:
            saved_profile = sessions.save_house_style_profile(style_summary)
            profile_saved = True

        return {
            "ok": True,
            "folder_summary": {
                "count": len(folders),
                "max_depth": max_depth_seen,
                "paths": folders[:20],
            },
            "workbooks_summary": {
                "count": len(book_names),
                "names": book_names,
                "sample_column_names": col_long_names[:15],
                "common_units": [u for u, _c in top_units],
            },
            "graphs_summary": {
                "count": len(graph_names),
                "names": graph_names,
                "templates": templates_seen,
                "master_page_graphs": master_page_graphs,
            },
            "fit_patterns": {
                "fit_sheet_count": len(fit_sheets),
                "fit_sheets": fit_sheets[:15],
            },
            "house_style": saved_profile if saved_profile is not None else style_summary,
            "profile_saved": profile_saved,
        }

    return run_serialized("profile_project", _op_fn, timeout=timeout or 45.0)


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
        monitor = _OriginErrorMonitor()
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

        extracted = _extract_nlfit_parameters(raw)
        nl_stats = _extract_nlfit_stats(raw, extracted)
        origin_errors, toast_detected = monitor.collect()

        return _apply_origin_error_fields(
            {
                "ok": True,
                "book": wb.name,
                "sheet": wks.name,
                "x_col": x_col,
                "y_col": y_col,
                "func_name": clean_func,
                "parameters": extracted,
                **nl_stats,
                "verified": not origin_errors,
                "details": _sanitize_json_value(raw),
            },
            origin_errors,
            toast_detected,
        )

    return run_serialized("nonlinear_fit", _op_fn, timeout=timeout or 60.0)
