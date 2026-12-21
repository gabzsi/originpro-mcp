"""Unit tests for originpro_mcp.dialogs with mocked Win32 and subprocess."""

from __future__ import annotations

import json
import subprocess
import unittest
from unittest.mock import MagicMock, patch

from originpro_mcp import dialogs


class _FakeWindow:
    def __init__(
        self,
        hwnd: int,
        pid: int,
        image: str,
        title: str = "",
        class_name: str = "OriginMainWindow",
        visible: bool = True,
        owner: int = 0,
        ex_style: int = 0,
    ) -> None:
        self.hwnd = hwnd
        self.pid = pid
        self.image = image
        self.title = title
        self.class_name = class_name
        self.visible = visible
        self.owner = owner
        self.ex_style = ex_style


def _make_fake_windll(
    windows: list[_FakeWindow],
    processes: list[tuple[int, str]] | None = None,
) -> MagicMock:
    by_hwnd = {w.hwnd: w for w in windows}
    dll = MagicMock()

    if processes is None:
        seen_pids: dict[int, str] = {}
        for w in windows:
            seen_pids.setdefault(w.pid, w.image)
        proc_list = list(seen_pids.items())
    else:
        proc_list = list(processes)

    proc_idx = {"i": 0}

    def create_snapshot(_flags, _pid):
        proc_idx["i"] = 0
        return 1234

    def _fill_entry(entry_ptr, pid: int, exe: str) -> None:
        pe = entry_ptr._obj
        pe.th32ProcessID = pid
        pe.szExeFile = exe

    def process_first(_snap, entry_ptr):
        if not proc_list:
            return 0
        pid, exe = proc_list[0]
        proc_idx["i"] = 1
        _fill_entry(entry_ptr, pid, exe)
        return 1

    def process_next(_snap, entry_ptr):
        idx = proc_idx["i"]
        if idx >= len(proc_list):
            return 0
        pid, exe = proc_list[idx]
        proc_idx["i"] = idx + 1
        _fill_entry(entry_ptr, pid, exe)
        return 1

    dll.kernel32.CreateToolhelp32Snapshot.side_effect = create_snapshot
    dll.kernel32.Process32FirstW.side_effect = process_first
    dll.kernel32.Process32NextW.side_effect = process_next
    dll.kernel32.CloseHandle.return_value = 1

    def enum_windows(cb, _lparam):
        for w in windows:
            if not cb(w.hwnd, 0):
                break
        return 1

    def get_pid(hwnd, pid_ptr):
        w = by_hwnd.get(hwnd)
        if w is not None:
            pid_ptr._obj.value = w.pid
        return 1

    def is_visible(hwnd):
        w = by_hwnd.get(hwnd)
        return 1 if (w and w.visible) else 0

    def get_window(hwnd, cmd):
        w = by_hwnd.get(hwnd)
        if w and cmd == dialogs._GW_OWNER:
            return w.owner
        return 0

    def get_text_len(hwnd):
        w = by_hwnd.get(hwnd)
        return len(w.title) if w else 0

    def get_text(hwnd, buf, _max_count):
        w = by_hwnd.get(hwnd)
        if w:
            buf.value = w.title
            return len(w.title)
        return 0

    def get_class_name(hwnd, buf, _max_count):
        w = by_hwnd.get(hwnd)
        if w:
            buf.value = w.class_name
            return len(w.class_name)
        return 0

    def get_window_long(hwnd, index):
        w = by_hwnd.get(hwnd)
        if w and index == dialogs._GWL_EXSTYLE:
            return w.ex_style
        return 0

    dll.user32.EnumWindows.side_effect = enum_windows
    dll.user32.GetWindowThreadProcessId.side_effect = get_pid
    dll.user32.IsWindowVisible.side_effect = is_visible
    dll.user32.GetWindow.side_effect = get_window
    dll.user32.GetWindowTextLengthW.side_effect = get_text_len
    dll.user32.GetWindowTextW.side_effect = get_text
    dll.user32.GetClassNameW.side_effect = get_class_name
    dll.user32.GetWindowLongW.side_effect = get_window_long
    dll.user32.PostMessageW.return_value = 1
    dll.user32.ShowWindow.return_value = 1
    return dll


class TestDialogs(unittest.TestCase):
    def test_list_origin_processes_filters_non_origin_and_helpers(self) -> None:
        windows = [
            _FakeWindow(101, 1000, "notepad.exe", title="Untitled - Notepad"),
            _FakeWindow(102, 2000, "origin64.exe", title="MSCTFIME UI", class_name="IME"),
            _FakeWindow(103, 2000, "origin64.exe", title="OriginPro 2025", class_name="OriginMain"),
            _FakeWindow(104, 3000, "origin.exe", title="Origin 32", class_name="OriginMain"),
        ]
        dll = _make_fake_windll(windows)
        pid_to_img = {w.pid: w.image for w in windows}

        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
            patch.object(dialogs, "_process_image_name", side_effect=lambda p: pid_to_img.get(p, "")),
        ):
            procs = dialogs.list_origin_processes()

        self.assertEqual(len(procs), 2)
        self.assertEqual(procs[0]["pid"], 2000)
        self.assertEqual(procs[0]["executable"], "origin64.exe")
        self.assertEqual(procs[0]["main_window_title"], "OriginPro 2025")
        self.assertEqual(procs[0]["main_hwnd"], 103)
        self.assertTrue(procs[0]["visible"])
        self.assertEqual(procs[1]["pid"], 3000)
        self.assertTrue(procs[1]["visible"])

    def test_list_origin_processes_includes_headless_processes(self) -> None:
        windows = [
            _FakeWindow(103, 2000, "origin64.exe", title="OriginPro 2025", class_name="OriginMain"),
        ]
        processes = [
            (1000, "notepad.exe"),
            (2000, "Origin64.exe"),
            (4000, "Origin64.exe"),  # Headless process with no top-level window
        ]
        dll = _make_fake_windll(windows, processes=processes)

        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
        ):
            procs = dialogs.list_origin_processes()

        self.assertEqual(len(procs), 2)
        by_pid = {p["pid"]: p for p in procs}
        self.assertTrue(by_pid[2000]["visible"])
        self.assertEqual(by_pid[2000]["main_hwnd"], 103)
        self.assertFalse(by_pid[4000]["visible"])
        self.assertEqual(by_pid[4000]["main_hwnd"], 0)
        self.assertEqual(by_pid[4000]["main_window_title"], "")

    def test_list_origin_processes_non_windows_returns_empty(self) -> None:
        with patch.object(dialogs, "_windll", return_value=None):
            self.assertEqual(dialogs.list_origin_processes(), [])
            self.assertEqual(dialogs.get_origin_dialogs(), [])

    def test_get_origin_dialogs_filters_correctly(self) -> None:
        windows = [
            # Main Origin window (not a dialog)
            _FakeWindow(201, 2000, "origin64.exe", title="OriginPro 2025", class_name="OriginMain"),
            # Invisible dialog should be ignored
            _FakeWindow(202, 2000, "origin64.exe", title="Hidden", class_name="#32770", visible=False),
            # Helper class owned by Origin should be ignored
            _FakeWindow(203, 2000, "origin64.exe", title="Tip", class_name="tooltips_class32", owner=201),
            # Transient non-blocking Hint Message popup should be ignored
            _FakeWindow(207, 2000, "origin64.exe", title="Hint Message", class_name="Afx:00400000:8", owner=201),
            # Transient untitled non-modal Afx:* overlay should be ignored
            _FakeWindow(208, 2000, "origin64.exe", title="", class_name="Afx:00400000:8:00010003:00000000:00000000", owner=201),
            # Untitled Afx:* WITH modal frame should still be reported
            _FakeWindow(
                209,
                2000,
                "origin64.exe",
                title="",
                class_name="Afx:00400000:8",
                owner=201,
                ex_style=dialogs._WS_EX_DLGMODALFRAME,
            ),
            # Non-Origin dialog should be ignored
            _FakeWindow(204, 1000, "notepad.exe", title="Save As", class_name="#32770", owner=101),
            # Real Origin #32770 dialog
            _FakeWindow(205, 2000, "origin64.exe", title="Import Wizard", class_name="#32770", owner=201),
            # Modal frame window without #32770 class
            _FakeWindow(
                206,
                2000,
                "origin64.exe",
                title="Attention",
                class_name="CustomModal",
                ex_style=dialogs._WS_EX_DLGMODALFRAME,
            ),
        ]
        dll = _make_fake_windll(windows)
        pid_to_img = {w.pid: w.image for w in windows}

        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
            patch.object(dialogs, "_process_image_name", side_effect=lambda p: pid_to_img.get(p, "")),
        ):
            found = dialogs.get_origin_dialogs()

        self.assertEqual([d["hwnd"] for d in found], [209, 205, 206])
        self.assertEqual(found[1]["title"], "Import Wizard")
        self.assertTrue(found[1]["has_owner"])
        self.assertTrue(found[2]["modal_frame"])

    def test_inspect_dialog_uia_success_and_error(self) -> None:
        fake_proc = MagicMock(stdout=json.dumps({"ok": True, "title": "Alert", "texts": ["Msg"], "buttons": ["OK"]}))
        with (
            patch.object(dialogs.sys, "platform", "win32"),
            patch.object(dialogs.subprocess, "run", return_value=fake_proc) as mock_run,
        ):
            res = dialogs.inspect_dialog_uia(12345)
        self.assertTrue(res["ok"])
        self.assertEqual(res["buttons"], ["OK"])
        mock_run.assert_called_once()

        with (
            patch.object(dialogs.sys, "platform", "win32"),
            patch.object(dialogs.subprocess, "run", side_effect=subprocess.TimeoutExpired("powershell.exe", 4)),
        ):
            err_res = dialogs.inspect_dialog_uia(12345)
        self.assertFalse(err_res["ok"])

        self.assertFalse(dialogs.inspect_dialog_uia(0)["ok"])

    def test_inspect_dialog_uia_normalizes_single_string_and_null_fields(self) -> None:
        # PowerShell ConvertTo-Json can emit a bare string for 1-element arrays or null for empty
        fake_proc = MagicMock(
            stdout=json.dumps({"ok": True, "title": None, "texts": "Only one message", "buttons": "OK"})
        )
        with (
            patch.object(dialogs.sys, "platform", "win32"),
            patch.object(dialogs.subprocess, "run", return_value=fake_proc),
        ):
            res = dialogs.inspect_dialog_uia(12345)

        self.assertTrue(res["ok"])
        self.assertEqual(res["title"], "")
        self.assertEqual(res["texts"], ["Only one message"])
        self.assertEqual(res["buttons"], ["OK"])

        # List with None/empty items is also cleaned
        fake_proc_list = MagicMock(
            stdout=json.dumps({"ok": True, "title": "Notice", "texts": ["Line 1", None, ""], "buttons": ["OK", "Cancel"]})
        )
        with (
            patch.object(dialogs.sys, "platform", "win32"),
            patch.object(dialogs.subprocess, "run", return_value=fake_proc_list),
        ):
            res_list = dialogs.inspect_dialog_uia(12345)

        self.assertEqual(res_list["texts"], ["Line 1"])
        self.assertEqual(res_list["buttons"], ["OK", "Cancel"])

    def test_get_origin_dialogs_include_uia(self) -> None:
        windows = [
            _FakeWindow(201, 2000, "origin64.exe", title="OriginPro 2025", class_name="OriginMain"),
            _FakeWindow(205, 2000, "origin64.exe", title="Import Wizard", class_name="#32770", owner=201),
        ]
        dll = _make_fake_windll(windows)
        pid_to_img = {w.pid: w.image for w in windows}

        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
            patch.object(dialogs, "_process_image_name", side_effect=lambda p: pid_to_img.get(p, "")),
            patch.object(
                dialogs,
                "inspect_dialog_uia",
                return_value={"ok": True, "title": "Import Wizard", "texts": "Select file", "buttons": ["OK", "Cancel"]},
            ) as mock_uia,
        ):
            without_uia = dialogs.get_origin_dialogs(include_uia=False)
            mock_uia.assert_not_called()
            self.assertNotIn("uia", without_uia[0])

            with_uia = dialogs.get_origin_dialogs(include_uia=True)
            mock_uia.assert_called_once_with(205)

        self.assertEqual(
            with_uia[0]["uia"],
            {
                "ok": True,
                "title": "Import Wizard",
                "texts": ["Select file"],
                "buttons": ["OK", "Cancel"],
            },
        )

    def test_click_safe_button_uia_never_allows_destructive_buttons(self) -> None:
        fake_proc = MagicMock(stdout=json.dumps({"clicked": True, "button": "Cancel"}))
        with patch.object(dialogs.subprocess, "run", return_value=fake_proc) as mock_run:
            res = dialogs._click_safe_button_uia(999, allow_ok=False)
        self.assertTrue(res["clicked"])
        cmd = mock_run.call_args[0][0][-1]
        self.assertIn("'Cancel','Close'", cmd)
        self.assertNotIn("'OK'", cmd)
        for bad in ("Save", "Yes", "Delete", "Overwrite", "Quit"):
            self.assertNotIn(f"'{bad}'", cmd)

    def test_dismiss_origin_dialogs_uia_and_wm_close_fallback(self) -> None:
        dll = _make_fake_windll([])
        initial_dialogs = [
            {"hwnd": 301, "title": "Dialog 1"},
            {"hwnd": 302, "title": "Dialog 2"},
        ]

        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "get_origin_dialogs", side_effect=[initial_dialogs, []]),
            patch.object(
                dialogs,
                "_click_safe_button_uia",
                side_effect=[
                    {"clicked": True, "button": "Cancel"},
                    {"clicked": False, "reason": "no safe button found"},
                ],
            ),
        ):
            res = dialogs.dismiss_origin_dialogs(allow_ok=False)

        self.assertTrue(res["ok"])
        self.assertEqual(res["attempted"], 2)
        self.assertEqual(res["dismissed"][0]["method"], "uia:Cancel")
        self.assertEqual(res["dismissed"][1]["method"], "wm_close")
        self.assertEqual(res["remaining_dialogs"], [])
        dll.user32.PostMessageW.assert_called_once_with(302, dialogs._WM_CLOSE, 0, 0)

    def test_show_window_no_activate(self) -> None:
        dll = _make_fake_windll([])
        with patch.object(dialogs, "_windll", return_value=dll):
            self.assertFalse(dialogs.show_window_no_activate(0))
            self.assertTrue(dialogs.show_window_no_activate(555))
        dll.user32.ShowWindow.assert_called_once_with(555, dialogs._SW_SHOWNOACTIVATE)

    def test_scan_origin_toasts_and_messages_log_diff_and_headless_noop(self) -> None:
        # Headless/non-Windows clean no-op
        with patch.object(dialogs, "_windll", return_value=None):
            self.assertEqual(dialogs.scan_origin_toasts(), [])
            self.assertEqual(dialogs.read_origin_messages_log_text(), "")

        pink_msg = (
            "expGraph:X-Function failed to execute! Failed to resolve tree node, "
            "VarName = tr, VarValue = <unassigned>, fail to get node from path: AntiAlias"
        )
        windows = [
            _FakeWindow(501, 2000, "origin64.exe", title="OriginPro 2025", class_name="OriginMain"),
            _FakeWindow(502, 2000, "origin64.exe", title="Messages Log", class_name="Afx:Log", owner=501),
            _FakeWindow(
                503,
                2000,
                "origin64.exe",
                title=pink_msg,
                class_name="OriginNotification",
                owner=501,
                ex_style=dialogs._WS_EX_TOOLWINDOW | dialogs._WS_EX_TOPMOST,
            ),
        ]
        dll = _make_fake_windll(windows)
        dll.user32.EnumChildWindows.return_value = 1
        pid_to_img = {w.pid: w.image for w in windows}
        with (
            patch.object(dialogs, "_windll", return_value=dll),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
            patch.object(dialogs, "_process_image_name", side_effect=lambda p: pid_to_img.get(p, "")),
        ):
            toasts = dialogs.scan_origin_toasts(pids=[2000])
        self.assertEqual(len(toasts), 1)
        self.assertEqual(toasts[0]["hwnd"], 503)
        self.assertIn("AntiAlias", toasts[0]["errors"][0])

        # Rolling buffer diffing
        self.assertEqual(dialogs.diff_messages_log("a\nb\n", "a\nb\nc\n"), "c\n")
        self.assertEqual(dialogs.diff_messages_log("a\nb\nc", "b\nc\nError: boom"), "Error: boom")
        self.assertEqual(dialogs.diff_messages_log("same", "same"), "")

        # Messages Log child Edit reader
        log_parent = _FakeWindow(601, 2000, "origin64.exe", title="Messages Log", class_name="Afx:Log")
        log_edit = _FakeWindow(602, 2000, "origin64.exe", title="Line 1\nError: bad", class_name="RichEdit20W")
        dll2 = _make_fake_windll([log_parent, log_edit])
        dll2.user32.EnumWindows.side_effect = lambda cb, _lp: (cb(601, 0), 1)[1]
        dll2.user32.EnumChildWindows.side_effect = lambda hwnd, cb, _lp: (cb(602, 0), 1)[1] if hwnd == 601 else 1
        with (
            patch.object(dialogs, "_windll", return_value=dll2),
            patch.object(dialogs, "WINFUNCTYPE", return_value=lambda fn: fn),
            patch.object(dialogs, "_process_image_name", return_value="origin64.exe"),
        ):
            log_text = dialogs.read_origin_messages_log_text(pids=[2000])
        self.assertIn("Error: bad", log_text)


if __name__ == "__main__":
    unittest.main()
