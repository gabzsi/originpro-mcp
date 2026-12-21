"""Lock-free Win32 process, window, and modal dialog inspection for OriginPro.

Never acquires COM or worker locks, so callers can diagnose modal dialogs even
while a LabTalk/COM operation is blocked waiting on user input.
"""

from __future__ import annotations

import ctypes
import json
import subprocess
import sys
from ctypes import byref, create_unicode_buffer, wintypes
from typing import Any

from .config import ORIGIN_EXECUTABLE_NAMES

# WINFUNCTYPE only exists on Windows; keep module attribute so tests can patch it safely.
WINFUNCTYPE = getattr(ctypes, "WINFUNCTYPE", None)

_WM_CLOSE = 0x0010
_SW_SHOWNOACTIVATE = 4
_GW_OWNER = 4
_GWL_EXSTYLE = -20
_WS_EX_DLGMODALFRAME = 0x00000001
_PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
_STILL_ACTIVE = 259
_TH32CS_SNAPPROCESS = 0x00000002
_MAX_PATH = 260
_INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value
_UI_AUTOMATION_TIMEOUT_SECONDS = 4


class _PROCESSENTRY32W(ctypes.Structure):
    _fields_ = [
        ("dwSize", wintypes.DWORD),
        ("cntUsage", wintypes.DWORD),
        ("th32ProcessID", wintypes.DWORD),
        ("th32DefaultHeapID", ctypes.c_size_t),
        ("th32ModuleID", wintypes.DWORD),
        ("cntThreads", wintypes.DWORD),
        ("th32ParentProcessID", wintypes.DWORD),
        ("pcPriClassBase", wintypes.LONG),
        ("dwFlags", wintypes.DWORD),
        ("szExeFile", wintypes.WCHAR * _MAX_PATH),
    ]

_DIALOG_WINDOW_CLASSES = frozenset({"#32770"})
_IGNORED_DIALOG_TITLES = frozenset({"Hint Message"})
_SAFE_DISMISS_BUTTON_NAMES = ("Cancel", "Close", "OK")
_DESTRUCTIVE_BUTTON_NAMES = frozenset({"yes", "save", "delete", "overwrite", "quit", "exit"})

_HELPER_WINDOW_CLASSES = frozenset(
    {
        "GDI+ Hook Window Class",
        "IME",
        "MSCTFIME UI",
        "OleMainThreadWndClass",
        "CicMarshalWndClass",
        "tooltips_class32",
        "ComboLBox",
        "OleDdeWndClass",
        "DDEMLEvent",
        "DDEMLMom",
    }
)


def _windll() -> Any | None:
    if sys.platform != "win32":
        return None
    from ctypes import windll
    return windll


def _process_image_name(pid: int) -> str:
    dll = _windll()
    if dll is None or pid <= 0:
        return ""
    handle = dll.kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return ""
    try:
        buf_len = wintypes.DWORD(1024)
        buf = create_unicode_buffer(buf_len.value)
        if dll.kernel32.QueryFullProcessImageNameW(handle, 0, buf, byref(buf_len)):
            full_path = buf.value
            return full_path.rsplit("\\", 1)[-1].lower()
        return ""
    finally:
        dll.kernel32.CloseHandle(handle)


def is_pid_alive(pid: int) -> bool:
    dll = _windll()
    if dll is None or pid <= 0:
        return False
    handle = dll.kernel32.OpenProcess(_PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return False
    try:
        exit_code = wintypes.DWORD(0)
        if not dll.kernel32.GetExitCodeProcess(handle, byref(exit_code)):
            return False
        return exit_code.value == _STILL_ACTIVE
    finally:
        dll.kernel32.CloseHandle(handle)


def list_process_pids(executable_names: frozenset[str]) -> list[int]:
    """Return PIDs for running processes matching ``executable_names`` (lowercase)."""
    dll = _windll()
    if dll is None:
        return []
    targets = frozenset(name.lower() for name in executable_names)
    if not targets:
        return []

    dll.kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    dll.kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    dll.kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    dll.kernel32.Process32FirstW.restype = wintypes.BOOL
    dll.kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    dll.kernel32.Process32NextW.restype = wintypes.BOOL

    pids: list[int] = []
    seen: set[int] = set()
    snap = dll.kernel32.CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
    if snap and snap != _INVALID_HANDLE_VALUE:
        try:
            pe = _PROCESSENTRY32W()
            pe.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
            has_next = bool(dll.kernel32.Process32FirstW(snap, byref(pe)))
            while has_next:
                pid_val = int(pe.th32ProcessID)
                exe_name = (pe.szExeFile or "").lower()
                if pid_val > 0 and exe_name in targets and pid_val not in seen:
                    seen.add(pid_val)
                    pids.append(pid_val)
                has_next = bool(dll.kernel32.Process32NextW(snap, byref(pe)))
        finally:
            dll.kernel32.CloseHandle(snap)
    return pids


def list_origin_processes() -> list[dict[str, Any]]:
    """Return running Origin64.exe / Origin.exe processes without touching COM.

    Uses Win32 CreateToolhelp32Snapshot to find all matching processes (including
    headless/zombie ones without top-level windows), then enriches each PID via
    EnumWindows with ``main_hwnd``, ``main_window_title``, and ``visible``.
    """
    dll = _windll()
    if dll is None or WINFUNCTYPE is None:
        return []

    seen: dict[int, dict[str, Any]] = {}

    # Configure Toolhelp32 signatures so 64-bit HANDLEs are never truncated
    dll.kernel32.CreateToolhelp32Snapshot.argtypes = [wintypes.DWORD, wintypes.DWORD]
    dll.kernel32.CreateToolhelp32Snapshot.restype = wintypes.HANDLE
    dll.kernel32.Process32FirstW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    dll.kernel32.Process32FirstW.restype = wintypes.BOOL
    dll.kernel32.Process32NextW.argtypes = [wintypes.HANDLE, ctypes.POINTER(_PROCESSENTRY32W)]
    dll.kernel32.Process32NextW.restype = wintypes.BOOL

    snap = dll.kernel32.CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
    if snap and snap != _INVALID_HANDLE_VALUE:
        try:
            pe = _PROCESSENTRY32W()
            pe.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
            has_next = bool(dll.kernel32.Process32FirstW(snap, byref(pe)))
            while has_next:
                pid_val = int(pe.th32ProcessID)
                exe_name = (pe.szExeFile or "").lower()
                if pid_val > 0 and exe_name in ORIGIN_EXECUTABLE_NAMES and pid_val not in seen:
                    seen[pid_val] = {
                        "pid": pid_val,
                        "executable": exe_name,
                        "main_window_title": "",
                        "main_hwnd": 0,
                        "visible": False,
                    }
                has_next = bool(dll.kernel32.Process32NextW(snap, byref(pe)))
        finally:
            dll.kernel32.CloseHandle(snap)

    if not seen:
        return []

    # Enrich discovered Origin PIDs with top-level window info
    callback_type = WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def _enum_cb(hwnd: int, _lparam: int) -> bool:
        pid = wintypes.DWORD(0)
        dll.user32.GetWindowThreadProcessId(hwnd, byref(pid))
        pid_val = int(pid.value)
        entry = seen.get(pid_val)
        if entry is None:
            return True
        if dll.user32.IsWindowVisible(hwnd) and not dll.user32.GetWindow(hwnd, _GW_OWNER):
            cls_buf = create_unicode_buffer(256)
            dll.user32.GetClassNameW(hwnd, cls_buf, 256)
            if cls_buf.value not in _HELPER_WINDOW_CLASSES:
                entry["visible"] = True
                title_len = dll.user32.GetWindowTextLengthW(hwnd)
                if title_len > 0 and not entry["main_window_title"]:
                    tbuf = create_unicode_buffer(title_len + 1)
                    dll.user32.GetWindowTextW(hwnd, tbuf, title_len + 1)
                    entry["main_window_title"] = tbuf.value
                    entry["main_hwnd"] = int(hwnd)
        return True

    dll.user32.EnumWindows(callback_type(_enum_cb), 0)
    return list(seen.values())


def _normalize_str_list(value: Any) -> list[str]:
    """Normalize PowerShell ConvertTo-Json string-or-array output into list[str]."""
    if value is None:
        return []
    if isinstance(value, str):
        return [value] if value else []
    if isinstance(value, (list, tuple)):
        return [str(item) for item in value if item is not None and str(item)]
    return [str(value)]


def get_origin_dialogs(include_uia: bool = False) -> list[dict[str, Any]]:
    """Enumerate visible modal/dialog windows owned by OriginPro processes.

    When ``include_uia`` is True, enriches each dialog dict with ``uia`` details
    (``ok``, ``title``, ``texts``, ``buttons``) via ``inspect_dialog_uia(hwnd)``.
    """
    dll = _windll()
    if dll is None or WINFUNCTYPE is None:
        return []

    dialogs: list[dict[str, Any]] = []
    pid_cache: dict[int, str] = {}
    callback_type = WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def _enum_cb(hwnd: int, _lparam: int) -> bool:
        if not dll.user32.IsWindowVisible(hwnd):
            return True
        pid = wintypes.DWORD(0)
        dll.user32.GetWindowThreadProcessId(hwnd, byref(pid))
        pid_val = int(pid.value)
        if pid_val not in pid_cache:
            pid_cache[pid_val] = _process_image_name(pid_val)
        image = pid_cache[pid_val]
        if image not in ORIGIN_EXECUTABLE_NAMES:
            return True

        cls_buf = create_unicode_buffer(256)
        dll.user32.GetClassNameW(hwnd, cls_buf, 256)
        cls_name = cls_buf.value
        if cls_name in _HELPER_WINDOW_CLASSES:
            return True

        owner = dll.user32.GetWindow(hwnd, _GW_OWNER)
        ex_style = dll.user32.GetWindowLongW(hwnd, _GWL_EXSTYLE)
        is_modal_frame = bool(ex_style & _WS_EX_DLGMODALFRAME)
        is_dialog_class = cls_name in _DIALOG_WINDOW_CLASSES

        if not (is_dialog_class or owner or is_modal_frame):
            return True

        title_len = dll.user32.GetWindowTextLengthW(hwnd)
        tbuf = create_unicode_buffer(title_len + 1)
        if title_len > 0:
            dll.user32.GetWindowTextW(hwnd, tbuf, title_len + 1)
        title = tbuf.value
        if title.strip() in _IGNORED_DIALOG_TITLES:
            return True
        if not title.strip() and cls_name.startswith("Afx:") and not is_modal_frame:
            return True

        dialogs.append(
            {
                "hwnd": int(hwnd),
                "pid": pid_val,
                "executable": image,
                "title": title,
                "class_name": cls_name,
                "has_owner": bool(owner),
                "modal_frame": is_modal_frame,
            }
        )
        return True

    dll.user32.EnumWindows(callback_type(_enum_cb), 0)

    if include_uia:
        for dlg in dialogs:
            uia = inspect_dialog_uia(int(dlg["hwnd"]))
            enriched: dict[str, Any] = {
                "ok": bool(uia.get("ok", False)),
                "title": "" if uia.get("title") is None else str(uia.get("title")),
                "texts": _normalize_str_list(uia.get("texts")),
                "buttons": _normalize_str_list(uia.get("buttons")),
            }
            if uia.get("error"):
                enriched["error"] = str(uia["error"])
            dlg["uia"] = enriched

    return dialogs


def inspect_dialog_uia(hwnd: int) -> dict[str, Any]:
    """Read text and button names from a dialog window using PowerShell UI Automation."""
    if sys.platform != "win32" or hwnd <= 0:
        return {"ok": False, "error": "UI Automation is only available on Windows."}

    ps_script = f"""
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$el = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]{int(hwnd)})
if ($null -eq $el) {{ Write-Output '{{"ok":false,"error":"window not found"}}'; exit 0 }}
$texts = @()
$buttons = @()
$all = $el.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
foreach ($c in $all) {{
    $ct = $c.Current.ControlType.ProgrammaticName
    $name = $c.Current.Name
    if ($ct -eq 'ControlType.Text' -and $name) {{ $texts += $name }}
    elseif ($ct -eq 'ControlType.Button' -and $name) {{ $buttons += $name }}
}}
@{{ ok = $true; title = $el.Current.Name; texts = @($texts); buttons = @($buttons) }} | ConvertTo-Json -Compress
"""
    try:
        proc = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=_UI_AUTOMATION_TIMEOUT_SECONDS,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        stdout = (proc.stdout or "").strip()
        if stdout:
            data = json.loads(stdout)
            if not isinstance(data, dict):
                return {"ok": False, "error": "unexpected UIA JSON payload"}
            if data.get("ok"):
                data["title"] = "" if data.get("title") is None else str(data.get("title"))
                data["texts"] = _normalize_str_list(data.get("texts"))
                data["buttons"] = _normalize_str_list(data.get("buttons"))
            return data
        return {"ok": False, "error": (proc.stderr or "empty UIA response").strip()}
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def _click_safe_button_uia(hwnd: int, allow_ok: bool = False) -> dict[str, Any]:
    """Click Cancel/Close (and optionally OK on non-destructive alerts) via UIA InvokePattern."""
    allowed = ["Cancel", "Close"] + (["OK"] if allow_ok else [])
    allowed_ps = ",".join(f"'{name}'" for name in allowed)
    ps_script = f"""
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
$el = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]{int(hwnd)})
if ($null -eq $el) {{ Write-Output '{{"clicked":false,"reason":"window not found"}}'; exit 0 }}
$allowed = @({allowed_ps})
$cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
$btns = $el.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)
foreach ($target in $allowed) {{
    foreach ($b in $btns) {{
        if ($b.Current.Name -eq $target) {{
            $pat = $null
            if ($b.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pat)) {{
                $pat.Invoke()
                @{{ clicked = $true; button = $target }} | ConvertTo-Json -Compress
                exit 0
            }}
        }}
    }}
}}
Write-Output '{{"clicked":false,"reason":"no safe button found"}}'
"""
    try:
        proc = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=_UI_AUTOMATION_TIMEOUT_SECONDS,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        stdout = (proc.stdout or "").strip()
        return json.loads(stdout) if stdout else {"clicked": False, "reason": "empty UIA output"}
    except Exception as exc:
        return {"clicked": False, "reason": str(exc)}


def dismiss_origin_dialogs(allow_ok: bool = False) -> dict[str, Any]:
    """Safely dismiss visible Origin modal dialogs via UIA Cancel/Close or WM_CLOSE.

    Never clicks Save, Yes, Delete, Overwrite, or Quit.
    """
    dll = _windll()
    if dll is None:
        return {"ok": False, "error": "Dialog dismissal is only supported on Windows.", "dismissed": []}

    dialogs = get_origin_dialogs()
    dismissed: list[dict[str, Any]] = []
    for dlg in dialogs:
        hwnd = int(dlg["hwnd"])
        uia_result = _click_safe_button_uia(hwnd, allow_ok=allow_ok)
        if uia_result.get("clicked"):
            dismissed.append(
                {
                    "hwnd": hwnd,
                    "title": dlg["title"],
                    "method": f"uia:{uia_result.get('button')}",
                }
            )
            continue
        posted = bool(dll.user32.PostMessageW(hwnd, _WM_CLOSE, 0, 0))
        dismissed.append(
            {
                "hwnd": hwnd,
                "title": dlg["title"],
                "method": "wm_close" if posted else "failed",
            }
        )

    remaining = get_origin_dialogs()
    return {
        "ok": True,
        "attempted": len(dialogs),
        "dismissed": dismissed,
        "remaining_dialogs": remaining,
    }


def show_window_no_activate(hwnd: int) -> bool:
    dll = _windll()
    if dll is None or hwnd <= 0:
        return False
    return bool(dll.user32.ShowWindow(hwnd, _SW_SHOWNOACTIVATE))
