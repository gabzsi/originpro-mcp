"""Unit tests for originpro_mcp.bridge with mocked originpro and Win32 helpers."""

from __future__ import annotations

import base64
import os
import subprocess
import tempfile
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from originpro_mcp import bridge, config


def _make_mock_op() -> MagicMock:
    op = MagicMock()
    op.po = True
    op.org_ver.return_value = "2025 (10.2)"
    op.get_lt_str.side_effect = lambda s: {
        "%X": "C:\\Projects\\",
        "%G": "demo.opju",
        "__mcp_notes$": "Notes1|Notes2|",
    }.get(s, "str_val")
    op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 42.5
    op.lt_exec.return_value = True
    op.pe.search.return_value = "/Folder1"
    op.path.side_effect = lambda k: f"C:\\Origin\\{k}"
    return op


class TestBridgeStatusAndLocking(unittest.TestCase):
    def setUp(self) -> None:
        bridge._attached_pid = None

    def test_origin_status_never_launches_when_not_running(self) -> None:
        mock_op = _make_mock_op()
        with (
            patch.object(bridge, "list_origin_processes", return_value=[]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "find_origin_executable", return_value=Path(r"C:\Origin\Origin64.exe")),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "run_serialized") as mock_run,
        ):
            res = bridge.origin_status()

        self.assertTrue(res["ok"])
        self.assertFalse(res["running"])
        self.assertEqual(res["processes"], [])
        mock_op.attach.assert_not_called()
        mock_run.assert_not_called()

    def test_origin_status_skips_probe_when_dialogs_present(self) -> None:
        mock_op = _make_mock_op()
        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 1234}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[{"hwnd": 99, "title": "Save?"}]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "run_serialized") as mock_run,
        ):
            res = bridge.origin_status()

        self.assertTrue(res["ok"])
        self.assertTrue(res["running"])
        self.assertEqual(len(res["dialogs"]), 1)
        mock_run.assert_not_called()

    def test_origin_status_probes_when_running_and_clear(self) -> None:
        mock_op = _make_mock_op()
        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 1234}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        ):
            res = bridge.origin_status()

        self.assertTrue(res["ok"])
        self.assertTrue(res["connected"])
        self.assertEqual(res["origin_version"], "2025 (10.2)")
        self.assertEqual(res["project_path"], "C:\\Projects\\demo.opju")
        self.assertEqual(res["active_folder"], "/Folder1")

    def test_run_serialized_blocks_on_dialogs(self) -> None:
        with patch.object(bridge, "get_origin_dialogs", return_value=[{"hwnd": 10, "title": "Modal"}]):
            res = bridge.run_serialized("test_op", lambda: {"ok": True})
        self.assertFalse(res["ok"])
        self.assertIn("dialog", res["error"].lower())

    def test_run_serialized_timeout_holds_lock_until_worker_exits(self) -> None:
        release_worker = threading.Event()
        worker_done = threading.Event()

        def slow_fn():
            release_worker.wait(timeout=5.0)
            worker_done.set()
            return {"ok": True}

        with (
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "pythoncom", None),
            patch.object(bridge, "MIN_USER_TIMEOUT_SECONDS", 0.05),
            patch.object(bridge, "COMMAND_WORKER_LOCK_WAIT_SECONDS", 0.05),
        ):
            res = bridge.run_serialized("slow_op", slow_fn, timeout=0.05)
            self.assertFalse(res["ok"])
            self.assertIs(res["outcome_known"], False)
            # Lock must still be held while worker is running
            self.assertTrue(bridge._worker_lock.locked())

            # Second operation must be rejected while lock is held
            busy_res = bridge.run_serialized("second_op", lambda: {"ok": True})
            self.assertFalse(busy_res["ok"])
            self.assertIn("busy", busy_res["error"].lower())

            # Let slow worker finish and wait for reaper to release the lock
            release_worker.set()
            self.assertTrue(worker_done.wait(timeout=2.0))
            for _ in range(50):
                if not bridge._worker_lock.locked():
                    break
                threading.Event().wait(0.02)
            self.assertFalse(bridge._worker_lock.locked())

        # Verify immediate detach default (0) and opt-in keepalive env parsing
        with patch.dict(os.environ, {}, clear=False):
            os.environ.pop(config.ORIGIN_COM_IDLE_DETACH_ENV, None)
            self.assertEqual(config._env_float(config.ORIGIN_COM_IDLE_DETACH_ENV, 0.0), 0.0)
        self.assertEqual(config.COM_IDLE_DETACH_SECONDS, 0.0)
        with patch.dict(os.environ, {config.ORIGIN_COM_IDLE_DETACH_ENV: "0"}):
            self.assertEqual(config._env_float(config.ORIGIN_COM_IDLE_DETACH_ENV, 300.0), 0.0)
        with patch.dict(os.environ, {config.ORIGIN_COM_IDLE_DETACH_ENV: "-5"}):
            self.assertEqual(config._env_float(config.ORIGIN_COM_IDLE_DETACH_ENV, 0.0), 0.0)
        with patch.dict(os.environ, {config.ORIGIN_COM_IDLE_DETACH_ENV: "45"}):
            self.assertEqual(config._env_float(config.ORIGIN_COM_IDLE_DETACH_ENV, 0.0), 45.0)

    def test_immediate_detach_after_tool_call_and_exception(self) -> None:
        mock_op = _make_mock_op()
        mock_op.po = False

        def fake_attach() -> None:
            mock_op.po = True

        def fake_detach() -> None:
            mock_op.po = False

        mock_op.attach.side_effect = fake_attach
        mock_op.detach.side_effect = fake_detach

        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 2222}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
            patch.object(bridge, "COM_IDLE_DETACH_SECONDS", 0.0),
        ):
            res_ok = bridge.execute_labtalk("type 1;")
            self.assertTrue(res_ok["ok"])
            self.assertEqual(mock_op.attach.call_count, 1)
            self.assertEqual(mock_op.detach.call_count, 1)
            self.assertIsNone(bridge._attached_pid)
            self.assertFalse(bool(mock_op.po))

            # Even when the worker raises, op.detach() runs immediately in finally:
            def _boom() -> dict:
                bridge._attach_existing_origin()
                raise RuntimeError("boom inside COM call")

            res_err = bridge.run_serialized("failing_op", _boom)
            self.assertFalse(res_err["ok"])
            self.assertIn("boom inside COM call", res_err["error"])
            self.assertEqual(mock_op.attach.call_count, 2)
            self.assertEqual(mock_op.detach.call_count, 2)
            self.assertIsNone(bridge._attached_pid)
            self.assertFalse(bool(mock_op.po))

    def test_batch_analyze_single_attach_detach_cycle(self) -> None:
        mock_op = _make_mock_op()
        mock_op.po = False

        def fake_attach() -> None:
            mock_op.po = True

        def fake_detach() -> None:
            mock_op.po = False

        mock_op.attach.side_effect = fake_attach
        mock_op.detach.side_effect = fake_detach

        mock_wb = MagicMock()
        mock_wb.name = "BatchBook"
        mock_wb.lname = "BatchBook"
        main_wks = MagicMock()
        main_wks.name = "Sheet1"
        main_wks.rows = 3
        main_wks.cols = 2
        main_wks.get_book.return_value = mock_wb
        main_wks.to_list.return_value = [1.0, 2.0, 3.0]
        tmp_wks = MagicMock()
        tmp_wks.to_list.return_value = [2.0, 4.0, 6.0]
        mock_wb.__getitem__.return_value = main_wks
        mock_wb.add_sheet.return_value = tmp_wks
        mock_op.find_book.return_value = mock_wb

        mock_nl = MagicMock()
        mock_nl.result.return_value = {
            "y0": 0.0, "e_y0": 0.01, "cod": 0.99, "chisqr": 0.02, "dof": 2, "fitstatus": 100
        }
        mock_op.NLFit.return_value = mock_nl

        mock_gp = MagicMock()
        mock_gp.name = "GraphBatch"
        mock_gl = MagicMock()
        mock_gl.plot_list.return_value = [MagicMock()]
        mock_gl.label.return_value = None
        mock_gp.__getitem__.return_value = mock_gl
        mock_op.new_graph.return_value = mock_gp

        with tempfile.TemporaryDirectory() as tmp:
            f1 = Path(tmp) / "run1.csv"
            f2 = Path(tmp) / "run2.csv"
            f1.write_text("x,y\n1,2\n", encoding="utf-8")
            f2.write_text("x,y\n1,4\n", encoding="utf-8")

            with (
                patch.object(bridge, "list_origin_processes", return_value=[{"pid": 3333}]),
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_op", mock_op),
                patch.object(bridge, "pythoncom", None),
                patch.object(bridge, "COM_IDLE_DETACH_SECONDS", 0.0),
            ):
                res = bridge.batch_analyze(
                    paths=[str(f1), str(f2)],
                    book="BatchBook",
                    fit_model="Gauss",
                    plot=True,
                )

        self.assertTrue(res["ok"])
        self.assertEqual(mock_op.attach.call_count, 1)
        self.assertEqual(mock_op.detach.call_count, 1)
        self.assertIsNone(bridge._attached_pid)

    def test_com_worker_idle_auto_detach_and_reattach(self) -> None:
        mock_op = _make_mock_op()
        mock_op.po = False
        detached_event = threading.Event()

        def fake_attach() -> None:
            mock_op.po = True

        def fake_detach() -> None:
            mock_op.po = False
            detached_event.set()

        mock_op.attach.side_effect = fake_attach
        mock_op.detach.side_effect = fake_detach

        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 1234}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
            patch.object(bridge, "COM_IDLE_DETACH_SECONDS", 0.05),
        ):
            res1 = bridge.execute_labtalk("type 1;")
            self.assertTrue(res1["ok"])
            self.assertEqual(mock_op.attach.call_count, 1)
            self.assertEqual(bridge._attached_pid, 1234)

            # Wait for idle timeout to trigger op.detach() and reset _attached_pid
            self.assertTrue(detached_event.wait(timeout=1.5))
            for _ in range(50):
                if bridge._attached_pid is None:
                    break
                threading.Event().wait(0.01)
            self.assertIsNone(bridge._attached_pid)
            self.assertFalse(bool(mock_op.po))
            self.assertEqual(mock_op.detach.call_count, 1)

            # Subsequent call must transparently re-attach
            detached_event.clear()
            res2 = bridge.execute_labtalk("type 2;")
            self.assertTrue(res2["ok"])
            self.assertEqual(mock_op.attach.call_count, 2)
            self.assertEqual(bridge._attached_pid, 1234)

            # Let it auto-detach cleanly before exiting the patched context
            self.assertTrue(detached_event.wait(timeout=1.5))


class TestBridgeValidationAndOperations(unittest.TestCase):
    def setUp(self) -> None:
        bridge._attached_pid = None

    def _run_with_mock_op(self, mock_op: MagicMock):
        return (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 4321}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        )

    def test_execute_labtalk_validation_and_exec(self) -> None:
        self.assertFalse(bridge.execute_labtalk("")["ok"])
        self.assertFalse(bridge.execute_labtalk("   ")["ok"])
        self.assertFalse(bridge.execute_labtalk("a" * (config.MAX_LABTALK_BYTES + 1))["ok"])

        mock_op = _make_mock_op()
        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            ok_res = bridge.execute_labtalk("type 1;")
            self.assertTrue(ok_res["ok"])
            mock_op.lt_exec.return_value = False
            fail_res = bridge.execute_labtalk("bad_cmd;")
            self.assertFalse(fail_res["ok"])

    def test_run_xfunction_validation_and_formatting(self) -> None:
        self.assertFalse(bridge.run_xfunction("bad;name")["ok"])
        self.assertFalse(bridge.run_xfunction("123bad")["ok"])
        self.assertFalse(bridge.run_xfunction("smooth", args={"1bad": 5})["ok"])

        mock_op = _make_mock_op()
        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.run_xfunction(
                "smooth",
                args={"iy": "[Book1]Sheet1!B", "npts": 5, "auto": True, "label": 'a"b'},
                flags="-d",
            )
        self.assertTrue(res["ok"])
        self.assertEqual(
            res["command"],
            'smooth -d iy:=[Book1]Sheet1!B npts:=5 auto:=1 label:="a""b";',
        )

    def test_read_variable_validation_and_types(self) -> None:
        self.assertFalse(bridge.read_variable("")["ok"])
        self.assertFalse(bridge.read_variable("x; run")["ok"])

        mock_op = _make_mock_op()
        mock_op.lt_float.side_effect = [12.5, float("nan")]
        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            num_res = bridge.read_variable("myvar")
            nan_res = bridge.read_variable("nanvar")
            str_res = bridge.read_variable("fname$")

        self.assertEqual(num_res["value"], 12.5)
        self.assertEqual(num_res["type"], "number")
        self.assertIsNone(nan_res["value"])
        self.assertEqual(str_res["type"], "string")
        self.assertEqual(str_res["value"], "str_val")

    def test_path_validation_open_save_import(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            txt = tdir / "notes.txt"
            txt.write_text("a,b\n1,2\n", encoding="utf-8")
            opju = tdir / "proj.opju"
            opju.write_text("dummy", encoding="utf-8")

            # open_project validation
            self.assertFalse(bridge.open_project(str(tdir / "missing.opju"))["ok"])
            self.assertFalse(bridge.open_project(str(txt))["ok"])

            # save_project validation
            self.assertFalse(bridge.save_project(str(tdir / "bad.txt"))["ok"])

            # import_delimited_text validation
            self.assertFalse(bridge.import_delimited_text(str(tdir / "missing.csv"))["ok"])
            self.assertFalse(bridge.import_delimited_text(str(opju))["ok"])

            csv_file = tdir / "data.csv"
            csv_file.write_text("x,y\n1,2\n", encoding="utf-8")

            mock_op = _make_mock_op()
            mock_op.open.return_value = True
            mock_wks = MagicMock(name="Sheet1", rows=2, cols=2)
            mock_wks.name = "Sheet1"
            mock_wb = MagicMock(name="Book1", lname="DataBook")
            mock_wb.name = "Book1"
            mock_wb.lname = "DataBook"
            mock_wks.get_book.return_value = mock_wb
            mock_op.new_sheet.return_value = mock_wks

            p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
            with p1, p2, p3, p4:
                open_res = bridge.open_project(str(opju), readonly=True)
                imp_res = bridge.import_delimited_text(str(csv_file))

            self.assertTrue(open_res["ok"])
            self.assertTrue(open_res["readonly"])
            self.assertTrue(imp_res["ok"])
            self.assertEqual(imp_res["book"], "Book1")
            mock_wks.from_file.assert_called_once()

    def test_column_pagination_and_set_column_data(self) -> None:
        mock_op = _make_mock_op()
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_wks.to_list.return_value = [1.0, float("nan"), 3.0, 4.0, 5.0]
        mock_op.find_sheet.return_value = mock_wks

        # Validation checks
        self.assertFalse(bridge.set_column_data("not-a-list")["ok"])  # type: ignore[arg-type]
        self.assertFalse(bridge.set_column_data([0] * 1_000_001)["ok"])

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            page1 = bridge.get_column_data(col=0, start=0, max_points=3)
            page2 = bridge.get_column_data(col=0, start=3, max_points=3)
            write_res = bridge.set_column_data([10, 20], col="B", long_name="Signal", units="V", axis="Y")

        self.assertTrue(page1["ok"])
        self.assertEqual(page1["data"], [1.0, None, 3.0])
        self.assertEqual(page1["next_start"], 3)
        self.assertEqual(page1["total_points"], 5)

        self.assertTrue(page2["ok"])
        self.assertEqual(page2["data"], [4.0, 5.0])
        self.assertIsNone(page2["next_start"])

        self.assertTrue(write_res["ok"])
        self.assertEqual(write_res["rows_written"], 2)
        mock_wks.from_list.assert_called_once_with(
            "B", [10, 20], lname="Signal", units="V", comments="", axis="Y"
        )

    def test_capture_window_and_notes_and_list_windows(self) -> None:
        mock_op = _make_mock_op()
        fake_png = b"\x89PNG\r\n\x1a\nFAKEPNG"

        gp = MagicMock()
        gp.name = "Graph1"
        gp.lname = "Plot 1"

        def save_fig(out_path, **_kwargs):
            Path(out_path).write_bytes(fake_png)
            return out_path

        gp.save_fig.side_effect = save_fig
        mock_op.find_graph.return_value = gp

        pg1 = SimpleNamespace(name="Book1", lname="RawData")
        pg2 = SimpleNamespace(name="Graph1", lname="Plot 1")
        mock_op.pages.return_value = [pg1, pg2]

        nt = MagicMock()
        nt.name = "Notes1"
        nt.syntax = 0
        nt.text = "hello"
        mock_op.find_notes.return_value = nt

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            cap = bridge.capture_window("Graph1", width=800)
            wins = bridge.list_windows("all", match="Graph*")
            bad_wins = bridge.list_windows("invalid")
            nlist = bridge.list_notes()
            nread = bridge.read_note("Notes1")
            nwrite = bridge.write_note("world", name="Notes1", append=True, syntax=2)

        self.assertTrue(cap["ok"])
        self.assertEqual(base64.b64decode(cap["image_base64"]), fake_png)
        self.assertEqual(wins["count"], 1)
        self.assertFalse(bad_wins["ok"])
        self.assertEqual(nlist["notes"], ["Notes1", "Notes2"])
        self.assertEqual(nread["text"], "hello")
        self.assertTrue(nwrite["ok"])
        nt.append.assert_called_once_with("world")
        self.assertEqual(nt.syntax, 2)

    def test_ensure_origin_sets_show_when_hidden(self) -> None:
        mock_op = _make_mock_op()
        mock_op.get_show.side_effect = [False, True]
        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 4321, "main_hwnd": 100}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        ):
            res = bridge.ensure_origin(show=True)

        self.assertTrue(res["ok"])
        self.assertTrue(res["visible"])
        mock_op.set_show.assert_called_once_with(True)

    def test_ensure_origin_skips_set_show_when_show_false(self) -> None:
        mock_op = _make_mock_op()
        mock_op.get_show.return_value = False
        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 4321, "main_hwnd": 100}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        ):
            res = bridge.ensure_origin(show=False)

        self.assertTrue(res["ok"])
        self.assertFalse(res["visible"])
        mock_op.set_show.assert_not_called()

    def test_create_graph_validation_and_execution(self) -> None:
        self.assertFalse(bridge.create_graph(y_cols=[])["ok"])
        self.assertFalse(bridge.create_graph(plot_type="invalid")["ok"])

        mock_op = _make_mock_op()
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_wks
        mock_op.find_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks
        mock_wks.to_list.side_effect = lambda col: [0.0, 5.0, 10.0] if col == 0 else [0.5, 1.5, 3.0]

        x_ax = MagicMock()
        y_ax = MagicMock()
        xb_lbl = MagicMock()
        yl_lbl = MagicMock()
        lgnd_lbl = MagicMock()
        lgnd_lbl.get_float.side_effect = lambda prop: 2.0 if prop == "dx" else (0.5 if prop == "dy" else 0.0)
        labels = {"xb": xb_lbl, "yl": yl_lbl, "Legend": lgnd_lbl}

        dp1 = MagicMock()
        dp2 = MagicMock()
        mock_gl = MagicMock()
        mock_gl.axis.side_effect = lambda name: x_ax if name == "x" else y_ax
        mock_gl.label.side_effect = lambda name: labels.get(name)
        mock_gl.xlim = (0.0, 10.0, 2.0)
        mock_gl.ylim = (0.0, 4.0, 1.0)
        mock_gl.add_plot.return_value = MagicMock()
        mock_gl.plot_list.return_value = [dp1, dp2]

        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Calibration"
        mock_gp.__getitem__.side_effect = lambda idx: mock_gl if idx == 0 else None
        mock_gp.__iter__.return_value = iter([mock_gl])
        mock_op.new_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.create_graph(
                book="Book1",
                sheet=0,
                x_col=0,
                y_cols=[1, 2],
                plot_type="s",
                template="scatter",
                long_name="Calibration",
                x_title="Time (s)",
                y_title="Voltage (V)",
            )

        self.assertTrue(res["ok"])
        self.assertEqual(res["graph"], "Graph1")
        self.assertEqual(res["long_name"], "Calibration")
        self.assertEqual(res["layer_count"], 1)
        self.assertEqual(res["plot_count"], 2)
        self.assertTrue(res["default_style_applied"])
        mock_op.new_graph.assert_called_once_with(lname="Calibration", template="scatter")
        self.assertEqual(mock_gl.add_plot.call_count, 2)
        mock_gl.rescale.assert_called_once()
        self.assertEqual(x_ax.title, "Time (s)")
        self.assertEqual(y_ax.title, "Voltage (V)")
        mock_gl.set_int.assert_any_call("x.showAxes", 3)
        mock_gl.set_int.assert_any_call("y.showAxes", 3)
        mock_gl.set_int.assert_any_call("x2.ticks", 0)
        mock_gl.set_int.assert_any_call("y2.ticks", 0)
        mock_gl.set_int.assert_any_call("x.showLabels", 1)
        mock_gl.set_int.assert_any_call("y.showLabels", 1)
        mock_gl.set_int.assert_any_call("x.label.pt", 26)
        mock_gl.set_int.assert_any_call("y.label.pt", 26)
        xb_lbl.set_int.assert_called_once_with("fsize", 31)
        yl_lbl.set_int.assert_called_once_with("fsize", 31)
        for dp in (dp1, dp2):
            dp.set_float.assert_called_once_with("line.width", 3.0)
            self.assertEqual(dp.symbol_kind, 20)
            self.assertEqual(dp.symbol_interior, 0)
            self.assertEqual(dp.symbol_size, 12)
        lgnd_lbl.set_int.assert_any_call("fsize", 31)
        lgnd_lbl.set_int.assert_any_call("background", 0)
        lgnd_lbl.set_int.assert_any_call("attach", 2)
        lgnd_x = [c.args[1] for c in lgnd_lbl.set_float.call_args_list if c.args[0] == "x"][0]
        lgnd_y = [c.args[1] for c in lgnd_lbl.set_float.call_args_list if c.args[0] == "y"][0]
        self.assertGreater(lgnd_x, 0.0)
        self.assertLess(lgnd_x, 10.0)
        self.assertGreater(lgnd_y, 0.0)
        self.assertLess(lgnd_y, 4.0)

    def test_create_graph_without_default_style(self) -> None:
        mock_op = _make_mock_op()
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_wks
        mock_op.find_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks

        mock_gl = MagicMock()
        mock_gl.add_plot.return_value = MagicMock()
        mock_gl.plot_list.return_value = [MagicMock()]
        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Plain"
        mock_gp.__getitem__.side_effect = lambda idx: mock_gl if idx == 0 else None
        mock_gp.__iter__.return_value = iter([mock_gl])
        mock_op.new_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.create_graph(
                book="Book1",
                sheet=0,
                x_col=0,
                y_cols=[1],
                apply_default_style=False,
            )

        self.assertTrue(res["ok"])
        self.assertFalse(res["default_style_applied"])
        mock_gl.set_int.assert_not_called()

    def test_create_graph_palette_modes(self) -> None:
        self.assertFalse(bridge.create_graph(palette="invalid")["ok"])

        def _run_palette(plot_type: str, palette: str):
            mock_op = _make_mock_op()
            mock_wb = MagicMock()
            mock_wb.name = "Book1"
            mock_wks = MagicMock()
            mock_wks.name = "Sheet1"
            mock_wks.get_book.return_value = mock_wb
            mock_wb.__getitem__.return_value = mock_wks
            mock_op.find_book.return_value = mock_wb
            mock_op.find_sheet.return_value = mock_wks
            mock_wks.to_list.return_value = [1.0, 2.0]

            dp1 = MagicMock()
            dp2 = MagicMock()
            mock_gl = MagicMock()
            mock_gl.label.return_value = None
            mock_gl.add_plot.return_value = MagicMock()
            mock_gl.plot_list.return_value = [dp1, dp2]

            mock_gp = MagicMock()
            mock_gp.name = "Graph1"
            mock_gp.lname = "Palette"
            mock_gp.__getitem__.side_effect = lambda idx: mock_gl if idx == 0 else None
            mock_gp.__iter__.return_value = iter([mock_gl])
            mock_op.new_graph.return_value = mock_gp

            p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
            with p1, p2, p3, p4:
                res = bridge.create_graph(
                    book="Book1",
                    sheet=0,
                    x_col=0,
                    y_cols=[1, 2],
                    plot_type=plot_type,
                    palette=palette,
                )
            return res, dp1, dp2

        # Multi-curve line plot with palette='auto' -> sequential_spectra
        res_seq, dp1, dp2 = _run_palette("l", "auto")
        self.assertTrue(res_seq["ok"])
        self.assertEqual(res_seq["palette"], "auto")
        self.assertEqual(dp1.color, (94, 60, 153))
        self.assertEqual(dp2.color, (230, 97, 1))

        # Scatter plot with palette='auto' -> categorical_traces
        res_cat, dp1, dp2 = _run_palette("s", "auto")
        self.assertTrue(res_cat["ok"])
        self.assertEqual(dp1.color, (0, 0, 0))
        self.assertEqual(dp2.color, (0, 114, 178))

        # palette='none' -> does not assign dp.color
        res_none, dp1, dp2 = _run_palette("l", "none")
        self.assertTrue(res_none["ok"])
        self.assertEqual(res_none["palette"], "none")
        self.assertIsInstance(dp1.color, MagicMock)

    def test_import_multiple_files_validation_and_execution(self) -> None:
        self.assertFalse(bridge.import_multiple_files([])["ok"])
        with tempfile.TemporaryDirectory() as tmp:
            p1_file = Path(tmp) / "scan_01.txt"
            p2_file = Path(tmp) / "scan_02.txt"
            base_file = Path(tmp) / "blank.txt"
            bad_ext = Path(tmp) / "bad.json"
            p1_file.write_text("x\ty\n1\t2\n", encoding="utf-8")
            p2_file.write_text("x\ty\n1\t4\n", encoding="utf-8")
            base_file.write_text("x\ty\n1\t1\n", encoding="utf-8")
            bad_ext.write_text("{}", encoding="utf-8")

            self.assertFalse(bridge.import_multiple_files([str(p1_file), str(bad_ext)])["ok"])
            self.assertFalse(
                bridge.import_multiple_files([str(p1_file)], baseline_path=str(Path(tmp) / "missing.txt"))["ok"]
            )

            mock_op = _make_mock_op()
            mock_wb = MagicMock()
            mock_wb.name = "Spectra"
            mock_wb.lname = "Spectra"
            main_wks = MagicMock()
            main_wks.name = "Sheet1"
            main_wks.rows = 10
            main_wks.cols = 2
            main_wks.get_book.return_value = mock_wb
            tmp_wks = MagicMock()
            tmp_wks.name = "_tmp_import_1"
            tmp_wks.to_list.return_value = [10.0, 20.0]
            base_wks = MagicMock()
            base_wks.name = "_baseline_tmp"

            mock_wb.__getitem__.return_value = main_wks
            mock_wb.add_sheet.side_effect = [tmp_wks, base_wks]
            mock_op.find_book.return_value = None
            mock_op.new_book.return_value = mock_wb

            p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
            with p1, p2, p3, p4:
                res = bridge.import_multiple_files(
                    [str(p1_file), str(p2_file)],
                    book_name="Spectra",
                    shared_x=True,
                    baseline_path=str(base_file),
                )

            self.assertTrue(res["ok"])
            self.assertEqual(res["file_stems"], ["scan_01", "scan_02"])
            self.assertTrue(res["shared_x"])
            self.assertEqual(res["dtype"], "double")
            self.assertFalse(res["keep_dc"])
            self.assertTrue(res["baseline_subtracted"])
            main_wks.from_file.assert_called_once_with(str(p1_file.resolve()), keep_DC=False)
            main_wks.set_label.assert_called_once_with(1, "scan_01", "L")
            main_wks.from_list.assert_called_once_with(2, [10.0, 20.0], lname="scan_02", axis="Y")
            tmp_wks.destroy.assert_called_once()
            base_wks.destroy.assert_called_once()
            self.assertEqual(mock_op.lt_exec.call_count, 2)

    def test_import_multiple_files_folder_natural_sort_float_and_keep_dc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tdir = Path(tmp)
            # Create out-of-lexicographical-order numbered files
            for name in ("spiro3_100uL.txt", "spiro3_2uL.txt", "spiro3_10uL.txt", "notes.csv"):
                (tdir / name).write_text("x\ty\n1\t2\n", encoding="utf-8")

            # Validation errors
            self.assertFalse(
                bridge.import_multiple_files(paths=[str(tdir / "spiro3_2uL.txt")], folder=tmp)["ok"]
            )
            self.assertFalse(bridge.import_multiple_files(folder=str(tdir / "missing_dir"))["ok"])
            self.assertFalse(bridge.import_multiple_files(folder=tmp, pattern="*.dat")["ok"])
            self.assertFalse(bridge.import_multiple_files(folder=tmp, dtype="int16")["ok"])

            mock_op = _make_mock_op()
            mock_wb = MagicMock()
            mock_wb.name = "SpiroBook"
            mock_wb.lname = "SpiroBook"
            main_wks = MagicMock()
            main_wks.name = "Sheet1"
            main_wks.rows = 10
            main_wks.cols = 2
            main_wks.get_book.return_value = mock_wb

            tmp_sheets = []
            for idx in (1, 2):
                tw = MagicMock()
                tw.name = f"_tmp_import_{idx}"
                tw.to_list.return_value = [1.0, 2.0]
                tmp_sheets.append(tw)

            mock_wb.__getitem__.return_value = main_wks
            mock_wb.add_sheet.side_effect = tmp_sheets
            mock_op.find_book.return_value = None
            mock_op.new_book.return_value = mock_wb

            p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
            with p1, p2, p3, p4:
                res = bridge.import_multiple_files(
                    folder=tmp,
                    pattern="spiro3_*.txt",
                    book_name="SpiroBook",
                    dtype="float",
                    keep_dc=True,
                )

            self.assertTrue(res["ok"])
            self.assertEqual(res["file_stems"], ["spiro3_2uL", "spiro3_10uL", "spiro3_100uL"])
            self.assertEqual(res["dtype"], "float")
            self.assertTrue(res["keep_dc"])
            main_wks.from_file.assert_called_once_with(
                str((tdir / "spiro3_2uL.txt").resolve()), keep_DC=True
            )
            # 3 Y columns -> 1-based columns 2, 3, 4 set to float (numerictype = 2)
            lt_calls = [c.args[0] for c in main_wks.lt_exec.call_args_list]
            self.assertEqual(len(lt_calls), 3)
            for idx, col_1based in enumerate((2, 3, 4)):
                self.assertIn(f"wks.col{col_1based}.numerictype = 2;", lt_calls[idx])
                self.assertIn("__mcp_sentinel = 1;", lt_calls[idx])
            for tw in tmp_sheets:
                tw.destroy.assert_called_once()

    def test_import_delimited_text_float_and_keep_dc(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            csv_file = Path(tmp) / "data.csv"
            csv_file.write_text("x,y\n1,2\n", encoding="utf-8")
            self.assertFalse(bridge.import_delimited_text(str(csv_file), dtype="bad")["ok"])

            mock_op = _make_mock_op()
            mock_wb = MagicMock()
            mock_wb.name = "Book1"
            mock_wb.lname = "Book1"
            wks = MagicMock()
            wks.name = "Sheet1"
            wks.rows = 5
            wks.cols = 2
            wks.get_book.return_value = mock_wb
            mock_op.new_sheet.return_value = wks

            p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
            with p1, p2, p3, p4:
                res = bridge.import_delimited_text(str(csv_file), dtype="float", keep_dc=True)

            self.assertTrue(res["ok"])
            self.assertEqual(res["dtype"], "float")
            self.assertTrue(res["keep_dc"])
            wks.from_file.assert_called_once_with(str(csv_file.resolve()), keep_DC=True)
            wks.lt_exec.assert_called_once()
            self.assertIn("numerictype = 2", wks.lt_exec.call_args.args[0])

    def test_choose_legend_corner_avoids_data(self) -> None:
        # Data concentrated in top-right quadrant -> legend should avoid top-right.
        xs = [7.0, 8.0, 9.0, 9.5]
        ys = [7.0, 8.0, 9.0, 9.5]
        corner, cx, cy = bridge._choose_legend_corner(0.0, 10.0, 0.0, 10.0, 2.0, 1.5, [(xs, ys)])
        self.assertNotEqual(corner, "top-right")
        self.assertGreater(cx, 0.0)
        self.assertLess(cx, 10.0)
        self.assertGreater(cy, 0.0)
        self.assertLess(cy, 10.0)

    def test_inspect_graph_success_and_missing(self) -> None:
        mock_op = _make_mock_op()
        mock_op.find_graph.return_value = None
        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            missing = bridge.inspect_graph("MissingGraph")
        self.assertFalse(missing["ok"])
        self.assertIn("MissingGraph", missing["error"])

        x_ax = SimpleNamespace(title="X", limits=(0.0, 10.0), scale=1)
        y_ax = SimpleNamespace(title="Y", limits=(1.0, 100.0), scale=2)
        dp = MagicMock()
        dp.name = "[Book1]Sheet1!B"
        dp.lt_range.return_value = "[Book1]Sheet1!(A,B)"
        dp.color = (255, 0, 0)

        gl = MagicMock()
        gl.name = "Layer1"
        gl.lt_range.return_value = "[Graph1]1!"
        gl.axis.side_effect = lambda name: x_ax if name == "x" else y_ax
        gl.plot_list.return_value = [dp]

        gp = MagicMock()
        gp.name = "Graph1"
        gp.lname = "My Plot"
        gp.__iter__.return_value = iter([gl])
        mock_op.find_graph.return_value = gp

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.inspect_graph("Graph1")

        self.assertTrue(res["ok"])
        self.assertEqual(res["graph"], "Graph1")
        self.assertEqual(res["layer_count"], 1)
        layer = res["layers"][0]
        self.assertEqual(layer["x_axis"]["scale"], "linear")
        self.assertEqual(layer["y_axis"]["scale"], "log10")
        self.assertEqual(layer["y_axis"]["limits"], [1.0, 100.0])
        self.assertEqual(layer["plot_count"], 1)
        self.assertEqual(layer["plots"][0]["color"], [255, 0, 0])

    def test_linear_fit_unconstrained_and_fixed_intercept(self) -> None:
        mock_op = _make_mock_op()
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_wks
        mock_op.find_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks

        lr = MagicMock()
        lr.result.return_value = {
            "Parameters": {
                "Slope": {"Value": 2.5, "Error": 0.1},
                "Intercept": {"Value": 0.0, "Error": -1.23456789e-300},
            },
            "RegStats": {
                "C1": {
                    "RSqCOD": 0.995,
                    "AdjRSq": 0.994,
                    "SSR": 0.12,
                    "Correlation": 0.997,
                    "N": 10,
                    "DOF": 8,
                },
                "Footnote": "",
            },
        }
        mock_op.LinearFit.return_value = lr

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.linear_fit(book="", sheet=0, x_col=0, y_col=1, fix_intercept=0.0)

        self.assertTrue(res["ok"])
        self.assertEqual(res["slope"], 2.5)
        self.assertEqual(res["slope_err"], 0.1)
        self.assertEqual(res["intercept"], 0.0)
        self.assertIsNone(res["intercept_err"])
        self.assertEqual(res["r_squared"], 0.995)
        self.assertEqual(res["adj_r_squared"], 0.994)
        self.assertEqual(res["residual_sum_of_squares"], 0.12)
        self.assertEqual(res["pearson_r"], 0.997)
        self.assertEqual(res["n_points"], 10)
        self.assertEqual(res["dof"], 8)
        lr.set_data.assert_called_once_with(mock_wks, 0, 1)
        lr.fix_intercept.assert_called_once_with(0.0)

    def test_nonlinear_fit_sanitizes_and_returns_params(self) -> None:
        self.assertFalse(bridge.nonlinear_fit(func_name="")["ok"])
        self.assertFalse(bridge.nonlinear_fit(iterations=0)["ok"])

        mock_op = _make_mock_op()
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_wks
        mock_op.find_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks

        nl = MagicMock()
        nl.result.return_value = {
            "Parameters": {
                "y0": {"Value": 1.0, "Error": 0.05, "Fixed": False},
                "xc": {"Value": 5.0, "Error": -1.23456789e-300, "Fixed": True},
            },
            "RegStats": {
                "C1": {
                    "RSqCOD": 0.999,
                    "AdjRSq": 0.998,
                    "ReducedChiSq": 0.15,
                    "ChiSq": 1.2,
                    "SSR": 1.2,
                    "N": 20,
                    "DOF": 16,
                    "Iterations": 7,
                    "Status": 100,
                }
            },
        }
        mock_op.NLFit.return_value = nl

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            res = bridge.nonlinear_fit(
                book="Book1",
                sheet=0,
                x_col=0,
                y_col=1,
                func_name="Gauss",
                params={"y0": 1.0},
                fixed_params={"xc": 5.0},
                iterations=50,
            )

        self.assertTrue(res["ok"])
        self.assertEqual(res["func_name"], "Gauss")
        self.assertEqual(res["parameters"]["y0"]["value"], 1.0)
        self.assertIsNone(res["parameters"]["xc"]["error"])
        self.assertTrue(res["parameters"]["xc"]["fixed"])
        self.assertEqual(res["r_squared"], 0.999)
        self.assertEqual(res["reduced_chi_square"], 0.15)
        self.assertTrue(res["converged"])
        mock_op.NLFit.assert_called_once_with("Gauss")
        nl.set_data.assert_called_once_with(mock_wks, 0, 1)
        nl.set_param.assert_called_once_with("y0", 1.0)
        nl.fix_param.assert_called_once_with("xc", 5.0)
        nl.fit.assert_called_once_with(50)

    def test_set_graph_axes_and_list_matrices_and_manage_sheet(self) -> None:
        self.assertFalse(bridge.set_graph_axes(layer=-1)["ok"])
        self.assertFalse(bridge.set_graph_axes(x_scale="bad_scale")["ok"])
        self.assertFalse(bridge.manage_sheet(action="delete")["ok"])
        self.assertFalse(bridge.manage_sheet(action="rename", target_name="")["ok"])

        mock_op = _make_mock_op()
        x_ax = MagicMock(title="OldX", limits=(0.0, 1.0), scale=1)
        y_ax = MagicMock(title="OldY", limits=(0.0, 1.0), scale=1)
        gl = MagicMock()
        gl.axis.side_effect = lambda name: x_ax if name == "x" else y_ax
        gl.plot_list.return_value = []
        gp = MagicMock()
        gp.name = "Graph1"
        gp.lname = "Plot 1"
        gp.__iter__.return_value = iter([gl])
        mock_op.find_graph.return_value = gp

        ms = SimpleNamespace(name="MSheet1", rows=10, cols=20, depth=1)
        mb = MagicMock()
        mb.name = "MBook1"
        mb.lname = "Matrix 1"
        mb.__iter__.return_value = iter([ms])
        mock_op.pages.return_value = [mb]

        wb = MagicMock()
        wb.name = "Book1"
        added_wks = MagicMock()
        added_wks.name = "AddedSheet"
        added_wks.index.return_value = 1
        wb.add_sheet.return_value = added_wks
        existing_wks = MagicMock()
        existing_wks.name = "Sheet1"
        existing_wks.index.return_value = 0
        wb.__getitem__.return_value = existing_wks
        wb.__iter__.return_value = iter([existing_wks, added_wks])
        mock_op.find_book.return_value = wb

        p1, p2, p3, p4 = self._run_with_mock_op(mock_op)
        with p1, p2, p3, p4:
            ax_res = bridge.set_graph_axes(
                graph_name="Graph1",
                x_from=0.0,
                x_to=10.0,
                x_step=2.0,
                y_scale="log10",
                x_title="Time",
                rescale=True,
            )
            mat_res = bridge.list_matrices(include_sheets=True)
            add_res = bridge.manage_sheet(book="Book1", action="add", sheet_name="AddedSheet")
            ren_res = bridge.manage_sheet(book="Book1", action="rename", sheet_name="Sheet1", target_name="Renamed")

        self.assertTrue(ax_res["ok"])
        gl.rescale.assert_called_once()
        x_ax.set_limits.assert_called_once_with(begin=0.0, end=10.0, step=2.0)
        self.assertEqual(x_ax.title, "Time")
        self.assertEqual(y_ax.scale, "log10")

        self.assertTrue(mat_res["ok"])
        self.assertEqual(mat_res["count"], 1)
        self.assertEqual(mat_res["matrices"][0]["sheets"][0]["rows"], 10)

        self.assertTrue(add_res["ok"])
        self.assertEqual(add_res["sheet"], "AddedSheet")
        self.assertTrue(ren_res["ok"])
        self.assertEqual(ren_res["old_name"], "Sheet1")
        self.assertEqual(ren_res["sheet"], "Renamed")

    def test_ensure_origin_launch_uses_startupinfo_devnull_and_shared_deadline(self) -> None:
        mock_op = _make_mock_op()
        mock_op.get_show.return_value = True
        fake_exe = MagicMock(spec=Path)
        fake_exe.is_file.return_value = True
        fake_exe.__str__.return_value = r"C:\Origin\Origin64.exe"

        visible_proc = {
            "pid": 555,
            "executable": "origin64.exe",
            "main_hwnd": 999,
            "main_window_title": "OriginPro 2025",
            "visible": True,
        }
        proc_seq = [[], [visible_proc], [visible_proc], [visible_proc]]
        captured_timeouts: list[float] = []

        def fake_run_serialized(name, fn, *, timeout=None, check_dialogs_before=True):
            captured_timeouts.append(timeout)
            return fn()

        with (
            patch.object(bridge, "find_origin_executable", return_value=fake_exe),
            patch.object(bridge, "list_origin_processes", side_effect=proc_seq),
            patch.object(bridge.os, "name", "nt"),
            patch.object(bridge.subprocess, "Popen") as mock_popen,
            patch.object(bridge, "show_window_no_activate") as mock_show,
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "run_serialized", side_effect=fake_run_serialized),
            patch.object(bridge.time, "monotonic", side_effect=[100.0, 102.0, 105.0]),
        ):
            res = bridge.ensure_origin(show=True, timeout=20.0)

        self.assertTrue(res["ok"])
        self.assertTrue(res["launched"])
        self.assertEqual(res["pid"], 555)
        mock_show.assert_called_once_with(999)
        mock_popen.assert_called_once()
        self.assertEqual(mock_popen.call_args.args[0], ["explorer.exe", r"C:\Origin\Origin64.exe"])
        kwargs = mock_popen.call_args.kwargs
        self.assertEqual(kwargs["stdin"], subprocess.DEVNULL)
        self.assertEqual(kwargs["stdout"], subprocess.DEVNULL)
        self.assertEqual(kwargs["stderr"], subprocess.DEVNULL)
        self.assertTrue(kwargs["close_fds"])
        # Shared deadline: 100.0 + 20.0 = 120.0; at t=105.0 remaining timeout is 15.0 (< 20.0)
        self.assertEqual(captured_timeouts, [15.0])

        # Verify show=False sets wShowWindow=0 on Windows (STARTUPINFO is Windows-only)
        with (
            patch.object(bridge, "find_origin_executable", return_value=fake_exe),
            patch.object(bridge, "list_origin_processes", side_effect=[[], [visible_proc], [visible_proc], [visible_proc]]),
            patch.object(bridge.os, "name", "nt"),
            patch.object(bridge.subprocess, "Popen") as mock_popen_hidden,
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "run_serialized", side_effect=fake_run_serialized),
        ):
            res_hidden = bridge.ensure_origin(show=False, timeout=15.0)
        self.assertTrue(res_hidden["ok"])
        self.assertEqual(mock_popen_hidden.call_args.args[0], [r"C:\Origin\Origin64.exe"])
        if hasattr(subprocess, "STARTUPINFO"):
            self.assertEqual(mock_popen_hidden.call_args.kwargs["startupinfo"].wShowWindow, 0)

    def test_launch_origin_detached_fallbacks(self) -> None:
        exe_path = Path(r"C:\Origin\Origin64.exe")
        base_flags = (
            getattr(subprocess, "DETACHED_PROCESS", 0)
            | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
        )
        breakaway_flag = getattr(subprocess, "CREATE_BREAKAWAY_FROM_JOB", 0x01000000)

        # show=True: explorer.exe fails -> breakaway fails with PermissionError -> standard Popen
        with (
            patch.object(bridge.os, "name", "nt"),
            patch.object(
                bridge.subprocess,
                "Popen",
                side_effect=[FileNotFoundError("no explorer"), PermissionError("access denied"), MagicMock()],
            ) as mock_popen,
        ):
            bridge._launch_origin_detached(exe_path, show=True)

        self.assertEqual(mock_popen.call_count, 3)
        self.assertEqual(mock_popen.call_args_list[0].args[0], ["explorer.exe", str(exe_path)])
        self.assertEqual(mock_popen.call_args_list[1].args[0], [str(exe_path)])
        self.assertEqual(mock_popen.call_args_list[1].kwargs["creationflags"], base_flags | breakaway_flag)
        if hasattr(subprocess, "STARTUPINFO"):
            self.assertEqual(mock_popen.call_args_list[1].kwargs["startupinfo"].wShowWindow, 4)
        self.assertEqual(mock_popen.call_args_list[2].args[0], [str(exe_path)])
        self.assertEqual(mock_popen.call_args_list[2].kwargs["creationflags"], base_flags)
        if hasattr(subprocess, "STARTUPINFO"):
            self.assertEqual(mock_popen.call_args_list[2].kwargs["startupinfo"].wShowWindow, 4)

        # show=False: skips explorer.exe -> tries breakaway -> falls back on OSError
        with (
            patch.object(bridge.os, "name", "nt"),
            patch.object(
                bridge.subprocess,
                "Popen",
                side_effect=[PermissionError("no breakaway"), MagicMock()],
            ) as mock_popen_hidden,
        ):
            bridge._launch_origin_detached(exe_path, show=False)

        self.assertEqual(mock_popen_hidden.call_count, 2)
        self.assertEqual(mock_popen_hidden.call_args_list[0].args[0], [str(exe_path)])
        self.assertEqual(mock_popen_hidden.call_args_list[0].kwargs["creationflags"], base_flags | breakaway_flag)
        if hasattr(subprocess, "STARTUPINFO"):
            self.assertEqual(mock_popen_hidden.call_args_list[0].kwargs["startupinfo"].wShowWindow, 0)
        self.assertEqual(mock_popen_hidden.call_args_list[1].kwargs["creationflags"], base_flags)
        if hasattr(subprocess, "STARTUPINFO"):
            self.assertEqual(mock_popen_hidden.call_args_list[1].kwargs["startupinfo"].wShowWindow, 0)

    def test_ensure_origin_reports_headless_pids_when_attach_fails(self) -> None:
        headless = [
            {
                "pid": 7777,
                "executable": "origin64.exe",
                "main_hwnd": 0,
                "main_window_title": "",
                "visible": False,
            }
        ]
        with (
            patch.object(bridge, "find_origin_executable", return_value=Path(r"C:\Origin\Origin64.exe")),
            patch.object(bridge, "list_origin_processes", return_value=headless),
            patch.object(
                bridge,
                "run_serialized",
                return_value={"ok": False, "error": "Could not attach to OriginPro COM server: timeout"},
            ),
        ):
            res = bridge.ensure_origin(show=True, timeout=15.0)

        self.assertFalse(res["ok"])
        self.assertEqual(res["headless_pids"], [7777])
        self.assertIn("7777", res["error"])

    def test_manage_project_new_unsaved_guard_force_and_save_first(self) -> None:
        mock_op = _make_mock_op()
        mock_wks = MagicMock()
        mock_wks.rows = 10
        mock_wb = MagicMock()
        mock_wb.__iter__.return_value = iter([mock_wks])
        mock_gp = MagicMock()

        state = {"pages_g": [mock_gp], "pages_w": [mock_wb], "modified": True}

        class _FakePO:
            def __bool__(self) -> bool:
                return True

            def GetIsModified(self) -> bool:
                return state["modified"]

        mock_op.po = _FakePO()
        mock_op.pages.side_effect = lambda t: (
            state["pages_g"] if t == "g" else (state["pages_w"] if t == "w" else [])
        )
        mock_op.get_lt_str.side_effect = lambda s: "" if s in ("%X", "%G") else "val"

        def _fake_new(asksave: bool = False) -> None:
            self.assertFalse(asksave)
            state["pages_g"] = []
            state["pages_w"] = []
            state["modified"] = False

        mock_op.new.side_effect = _fake_new

        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 555}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        ):
            # 1. Refuses unsaved non-empty project by default
            refused = bridge.manage_project(action="new")
            self.assertFalse(refused["ok"])
            self.assertTrue(refused["refused"])
            self.assertTrue(refused["unsaved_changes"])
            mock_op.new.assert_not_called()

            # 2. save_first=True without path on untitled project refuses safely
            untitled_refused = bridge.manage_project(action="new", save_first=True)
            self.assertFalse(untitled_refused["ok"])
            self.assertTrue(untitled_refused["refused"])
            mock_op.new.assert_not_called()

            # 3. save_first=True with path saves non-empty file and then resets
            with tempfile.TemporaryDirectory() as tmp:
                dest = Path(tmp) / "before_reset.opju"
                mock_op.save.side_effect = lambda p: (Path(p).write_bytes(b"OPJU"), True)[1]
                mock_op.lt_float.side_effect = lambda _n: 0.0
                saved_res = bridge.manage_project(
                    action="new", save_first=True, path=str(dest)
                )
                self.assertTrue(saved_res["ok"])
                self.assertTrue(saved_res["saved_before_reset"])
                self.assertTrue(saved_res["verified"])
                self.assertEqual(saved_res["page_counts"]["graphs"], 0)
                self.assertTrue(dest.is_file())

            # 4. force=True discards unsaved non-empty project
            state["pages_g"] = [mock_gp]
            state["pages_w"] = [mock_wb]
            state["modified"] = True
            forced = bridge.manage_project(action="new", force=True)
            self.assertTrue(forced["ok"])
            self.assertFalse(forced["saved_before_reset"])
            self.assertTrue(forced["verified"])

            # 5. Clean empty project resets without needing force=True
            empty_res = bridge.manage_project(action="new")
            self.assertTrue(empty_res["ok"])
            self.assertTrue(empty_res["verified"])


if __name__ == "__main__":
    unittest.main()
