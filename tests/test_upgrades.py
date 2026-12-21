"""Comprehensive offline unit tests for upgraded low-latency, readback, preview, PowerPoint/OLE, house-style, and quirks features."""

from __future__ import annotations

import os
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from originpro_mcp import bridge, config, knowledge, powerpoint, preferences, sessions


class TestWarmSTAAndTimeoutPayload(unittest.TestCase):
    def setUp(self) -> None:
        bridge._attached_pid = None

    def test_warm_handle_reuse_and_reconnect_on_disconnect(self) -> None:
        mock_op = MagicMock()
        mock_op.po = False

        def _attach():
            mock_op.po = True

        def _detach():
            mock_op.po = False

        mock_op.attach.side_effect = _attach
        mock_op.detach.side_effect = _detach
        mock_op.org_ver.side_effect = [
            "2025",  # second call health probe succeeds (warm reuse)
            RuntimeError("RPC_E_DISCONNECTED: object has disconnected"),  # third call detects stale
        ]

        with (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 500, "visible": True}]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "is_pid_alive", return_value=False),
        ):
            bridge._attach_existing_origin()
            self.assertEqual(mock_op.attach.call_count, 1)
            bridge._attach_existing_origin()
            self.assertEqual(mock_op.attach.call_count, 1)  # reused warm handle
            bridge._attach_existing_origin()
            self.assertEqual(mock_op.attach.call_count, 2)  # detached & reattached cleanly

    def test_timeout_payload_reports_modal_dialog_and_no_replay(self) -> None:
        release = threading.Event()
        fake_dlgs = [{"hwnd": 42, "title": "Overwrite File?"}]

        def _slow():
            release.wait(timeout=2.0)
            return {"ok": True}

        with (
            patch.object(bridge, "get_origin_dialogs", side_effect=[[], fake_dlgs]),
            patch.object(bridge, "pythoncom", None),
            patch.object(bridge, "MIN_USER_TIMEOUT_SECONDS", 0.05),
        ):
            res = bridge.run_serialized("save_project", _slow, timeout=0.05)
        try:
            self.assertFalse(res["ok"])
            self.assertTrue(res["timed_out"])
            self.assertFalse(res["replayed"])
            self.assertTrue(res["likely_modal_dialog"])
            self.assertIn("Overwrite File?", res["recovery_hint"])
        finally:
            release.set()
            for _ in range(50):
                if not bridge._worker_lock.locked():
                    break
                threading.Event().wait(0.02)


class TestBatchedWorkflowsAndVerification(unittest.TestCase):
    def _mock_op_ctx(self, mock_op: MagicMock):
        return (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 123, "visible": True}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        )

    def test_labtalk_sentinel_catches_silent_mid_script_halt(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_exec.return_value = True
        mock_op.lt_float.side_effect = lambda name: 0.0 if name == "__mcp_sentinel" else 99.0
        mock_op.get_lt_str.return_value = "Book1"

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            halted = bridge.execute_labtalk("bad_stmt; good_stmt;", read_vars=["%H"])
        self.assertFalse(halted["ok"])
        self.assertTrue(halted["partial_execution"])
        self.assertFalse(halted["labtalk_completed"])
        self.assertFalse(halted["verified"])
        self.assertEqual(halted["variables"]["%H"], "Book1")

    def test_shared_labtalk_sentinel_detects_none_return_and_propagates_across_tools(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_float.side_effect = lambda name: 0.0 if name == "__mcp_sentinel" else 0.0

        def _fake_lt_exec(script: str):
            # Simulate Origin writing to type -gbef log file and returning None on abort
            for line in script.splitlines():
                if line.startswith('type -gbef "') and line.endswith('";'):
                    log_path = line[len('type -gbef "') : -2]
                    Path(log_path).write_text("Syntax error near bad_stmt", encoding="utf-8")
            return None

        mock_op.lt_exec.side_effect = _fake_lt_exec

        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Plot"
        mock_gp.get_int.return_value = 0
        mock_gp.get_str.return_value = ""
        mock_gl = MagicMock()
        mock_gl.plot_list.return_value = [MagicMock()]
        mock_gl.label.return_value = MagicMock()
        mock_gp.__iter__.return_value = iter([mock_gl])
        mock_op.find_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            lt_res = bridge.execute_labtalk("bad_stmt;")
            plot_res = bridge.plot_and_style_graph(graph_name="Graph1", preset="acs_single")
            cap_res = bridge.capture_graph(graph_name="Graph1")
            notes_res = bridge.list_notes()

        for res in (lt_res, plot_res, cap_res, notes_res):
            self.assertFalse(res["ok"])
            self.assertFalse(res["labtalk_completed"])
            self.assertFalse(res["verified"])
            self.assertIn("Syntax error near bad_stmt", res.get("labtalk_output", ""))

        # Verify type -ge; cleanup was issued after sentinel abort
        self.assertTrue(any(c.args[0] == "type -ge;" for c in mock_op.lt_exec.call_args_list))

        # Also check import_multiple_files baseline subtraction propagates sentinel failure
        mock_wb = MagicMock()
        mock_wb.name = "B1"
        mock_wks = MagicMock()
        mock_wks.name = "S1"
        mock_wks.cols = 2
        mock_wks.get_book.return_value = mock_wb
        mock_wb.__getitem__.return_value = mock_wks
        mock_base = MagicMock()
        mock_base.name = "_baseline_tmp"
        mock_wb.add_sheet.return_value = mock_base
        mock_op.find_book.return_value = mock_wb

        with tempfile.TemporaryDirectory() as tmp:
            data_f = Path(tmp) / "d.csv"
            base_f = Path(tmp) / "b.csv"
            data_f.write_text("x,y\n1,2\n", encoding="utf-8")
            base_f.write_text("x,y\n1,0\n", encoding="utf-8")
            with p1, p2, p3, p4:
                imp_res = bridge.import_multiple_files(
                    paths=[str(data_f)], book_name="B1", baseline_path=str(base_f)
                )
        self.assertFalse(imp_res["ok"])
        self.assertFalse(imp_res["labtalk_completed"])
        self.assertFalse(imp_res["verified"])

    def test_plot_and_style_preset_none_overrides_legend_frame_and_rename(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_exec.return_value = None
        mock_op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 0.0

        class _StubbornLnameGraph:
            def __init__(self) -> None:
                self.name = "Graph1"
                self._lname = "Old Name"
                self.gl = None

            @property
            def lname(self) -> str:
                return self._lname

            @lname.setter
            def lname(self, val: str) -> None:
                self._lname = val

            def get_int(self, _k: str) -> int:
                return 0

            def get_str(self, _k: str) -> str:
                return ""

            def __iter__(self):
                return iter([self.gl])

        gp = _StubbornLnameGraph()
        mock_lgnd = MagicMock()
        mock_lgnd.get_float.side_effect = lambda k: 2.0 if k == "dx" else 1.0
        mock_dp = MagicMock()
        mock_gl = MagicMock()
        mock_gl.xlim = (0.0, 10.0)
        mock_gl.ylim = (0.0, 5.0)
        mock_gl.axis.side_effect = lambda _n: MagicMock(title="Ax", limits=[0.0, 10.0], scale=1)
        mock_gl.plot_list.return_value = [mock_dp]
        mock_gl.label.side_effect = lambda name: mock_lgnd if name == "Legend" else MagicMock()
        gp.gl = mock_gl
        mock_op.find_graph.return_value = gp

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            res_on = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="none",
                long_name="Renamed Plot",
                legend_frame=True,
                legend_position="bottom-left",
                tick_direction="out",
                line_width=2.5,
            )
            self.assertTrue(res_on["ok"])
            self.assertTrue(res_on["verified"])
            self.assertTrue(res_on["labtalk_completed"])
            self.assertEqual(res_on["long_name"], "Renamed Plot")
            self.assertEqual(gp.lname, "Renamed Plot")
            mock_dp.set_float.assert_called_with("line.width", 2.5)
            mock_lgnd.set_int.assert_any_call("background", 1)
            mock_gl.set_int.assert_any_call("x.ticks", 2)
            mock_gl.set_int.assert_any_call("y.ticks", 2)

            lt_on = "\n".join(str(c.args[0]) for c in mock_op.lt_exec.call_args_list)
            self.assertIn("legend.background = 1;", lt_on)
            self.assertNotIn("legend.showframe", lt_on)
            self.assertIn("layer.x.ticks = 2;", lt_on)

            mock_op.lt_exec.reset_mock()
            res_off = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="none",
                legend_frame=False,
            )
            self.assertTrue(res_off["ok"])
            lt_off = "\n".join(str(c.args[0]) for c in mock_op.lt_exec.call_args_list)
            self.assertIn("legend.background = 0;", lt_off)
            self.assertNotIn("legend.showframe", lt_off)

            # Missing legend object must report verified=False when legend styling was requested
            mock_gl.label.side_effect = lambda _name: None
            res_missing = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="none",
                legend_position="top-right",
            )
            self.assertTrue(res_missing["ok"])
            self.assertFalse(res_missing["verified"])
            self.assertTrue(any("Legend" in m for m in res_missing.get("mismatches", [])))

    def test_fit_curve_origin2025_chi_square_and_n_points_parsing(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks

        mock_nl = MagicMock()
        mock_op.NLFit.return_value = mock_nl
        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)

        with p1, p2, p3, p4:
            # Case 1: flat OriginPro 2025 keys (chisqr, ssr, dof, pts)
            mock_nl.result.return_value = {
                "y0": 1.0, "e_y0": 0.1,
                "xc": 5.0, "e_xc": 0.2,
                "w": 1.5, "e_w": 0.1,
                "A": 10.0, "e_A": 0.5,
                "chisqr": 0.25, "ssr": 4.0, "dof": 16.0, "pts": 20.0, "cod": 0.999, "fitstatus": 100,
            }
            r1 = bridge.fit_curve(model="Gauss")
            self.assertEqual(r1["reduced_chi_square"], 0.25)
            self.assertEqual(r1["chi_square"], 4.0)
            self.assertEqual(r1["n_points"], 20)
            self.assertEqual(r1["dof"], 16)

            # Case 2: explicit chisq and reduced_chisq and npts
            mock_nl.result.return_value = {
                "y0": 1.0, "e_y0": 0.1,
                "chisq": 9.0, "reduced_chisq": 0.5, "npts": 19, "dof": 18, "fitstatus": 100,
            }
            r2 = bridge.fit_curve(model="Gauss")
            self.assertEqual(r2["chi_square"], 9.0)
            self.assertEqual(r2["reduced_chi_square"], 0.5)
            self.assertEqual(r2["n_points"], 19)

            # Case 3: missing npts/pts/N falls back to dof + n_free_params (respecting fixed params)
            mock_nl.result.return_value = {
                "y0": 0.0, "e_y0": 0.0, "f_y0": 1,
                "xc": 5.0, "e_xc": 0.2, "f_xc": 0,
                "w": 1.5, "e_w": 0.1, "f_w": 0,
                "A": 10.0, "e_A": 0.5, "f_A": 0,
                "chisqr": 0.2, "dof": 47.0, "fitstatus": 100,
            }
            r3 = bridge.fit_curve(model="Gauss")
            self.assertEqual(r3["n_points"], 50)  # 47 dof + 3 free params (y0 fixed)
            self.assertAlmostEqual(r3["chi_square"], 9.4, places=6)

    def test_plot_and_style_graph_batches_single_lt_exec_and_verifies_axes(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Spectrum"
        mock_gp.get_int.return_value = 0
        mock_gp.get_str.return_value = ""
        mock_gl = MagicMock()
        class _StubbornAxis:
            def __init__(self, title: str, limits: list[float], scale: int) -> None:
                self._title = title
                self.limits = limits
                self.scale = scale

            @property
            def title(self) -> str:
                return self._title

            @title.setter
            def title(self, _val: str) -> None:
                pass  # simulate Origin silently ignoring title assignment

            def set_limits(self, begin=None, end=None, step=None) -> None:
                pass

        mock_ax_x = MagicMock(title="Wavelength (nm)", limits=[400.0, 800.0], scale=1)
        mock_ax_y = _StubbornAxis(title="Wrong Title", limits=[0.0, 1.0], scale=1)
        mock_gl.axis.side_effect = lambda name: mock_ax_x if name == "x" else mock_ax_y
        mock_gl.plot_list.return_value = [MagicMock()]
        mock_gl.label.return_value = None
        mock_gp.__iter__.return_value = iter([mock_gl])
        mock_op.find_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            res = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="acs_single",
                x_from=400.0,
                x_to=800.0,
                x_title="Wavelength (nm)",
                y_title="Absorbance",
            )
        self.assertTrue(res["ok"])
        self.assertFalse(res["verified"])
        self.assertTrue(any("y_title" in m for m in res["mismatches"]))
        # Single batched lt_exec call ending with doc -uw;
        lt_calls = [str(c.args[0]) for c in mock_op.lt_exec.call_args_list]
        style_calls = [c for c in lt_calls if "doc -uw;" in c]
        self.assertEqual(len(style_calls), 1)
        self.assertIn("page.width = 3250.0;", style_calls[0])
        self.assertIn("layer.x.ticks = 1;", style_calls[0])

    def test_fit_curve_report_free_default_and_optional_report(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.get_book.return_value = mock_wb
        mock_op.find_sheet.return_value = mock_wks

        mock_nl = MagicMock()
        mock_nl.result.return_value = {
            "y0": 1.0,
            "e_y0": 0.1,
            "xc": 520.0,
            "e_xc": 0.2,
            "cod": 0.998,
            "fitstatus": 100,
        }
        mock_op.NLFit.return_value = mock_nl

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            fast_res = bridge.fit_curve(model="Gauss")
            self.assertTrue(fast_res["ok"])
            self.assertFalse(fast_res["report_created"])
            self.assertTrue(fast_res["converged"])
            self.assertNotIn("details", fast_res)
            mock_nl.report.assert_not_called()

            rep_res = bridge.fit_curve(model="Gauss", create_report=True, include_raw_details=True)
            self.assertTrue(rep_res["report_created"])
            self.assertIn("details", rep_res)
            mock_nl.report.assert_called_once()

    def test_batch_analyze_report_free_summary_and_plot(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_wb = MagicMock()
        mock_wb.name = "Book1"
        mock_wks = MagicMock()
        mock_wks.name = "Sheet1"
        mock_wks.cols = 3
        mock_wks.get_book.return_value = mock_wb
        mock_wks.to_list.return_value = [1.0, 2.0, 3.0]
        mock_wb.__getitem__.return_value = mock_wks
        mock_op.find_book.return_value = mock_wb

        mock_nl = MagicMock()
        mock_nl.result.return_value = {"y0": 0.5, "e_y0": 0.05, "cod": 0.995, "fitstatus": 100}
        mock_op.NLFit.return_value = mock_nl

        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gl = MagicMock()
        mock_gl.plot_list.return_value = [MagicMock(), MagicMock()]
        mock_gl.label.return_value = None
        mock_gp.__getitem__.return_value = mock_gl
        mock_op.new_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            res = bridge.batch_analyze(
                book="Book1",
                fit_model="Gauss",
                plot=True,
                preset="acs_single",
            )
        self.assertTrue(res["ok"])
        self.assertEqual(res["datasets_count"], 2)
        self.assertEqual(len(res["results"]), 2)
        self.assertFalse(res["report_created"])
        self.assertEqual(res["graph"], "Graph1")
        mock_nl.report.assert_not_called()

    def test_capture_graph_preview_vs_publication_and_overwrite_policy(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Demo"
        mock_op.find_graph.return_value = mock_gp

        fake_png = b"\x89PNG\r\n\x1a\nOK"

        def _fake_save_fig(path, type="png", replace=True, width=1000):
            Path(path).write_bytes(fake_png)
            return path

        mock_gp.save_fig.side_effect = _fake_save_fig

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            # Preview defaults: 120 DPI, 1000 px, Speed Mode on, fast 3D AA
            prev = bridge.capture_graph(graph_name="Graph1")
            self.assertTrue(prev["ok"])
            self.assertEqual(prev["dpi"], 120)
            self.assertEqual(prev["width_requested"], 1000)
            self.assertTrue(prev["speed_mode"])
            self.assertTrue(prev["fast_3d_aa"])
            self.assertTrue(prev["verified"])
            cmd = str(mock_op.lt_exec.call_args.args[0])
            self.assertIn("tr.SpeedMode:=1", cmd)
            self.assertNotIn("tr.AntiAlias", cmd)
            self.assertNotIn("tr.OpenGLGraph.AntiAlias", cmd)
            self.assertIn("tr2.png.dots:=120", cmd)

            # Publication defaults: 300 DPI, 2000 px, Speed Mode off (2D graph still omits OpenGLGraph.AntiAlias)
            mock_op.lt_exec.reset_mock()
            pub = bridge.capture_graph(graph_name="Graph1", mode="publication", return_image=False)
            self.assertEqual(pub["dpi"], 300)
            self.assertEqual(pub["width_requested"], 2000)
            self.assertFalse(pub["speed_mode"])
            self.assertFalse(pub["fast_3d_aa"])
            self.assertFalse(pub["is_3d_opengl"])
            self.assertNotIn("image_base64", pub)
            pub_cmd = str(mock_op.lt_exec.call_args.args[0])
            self.assertNotIn("tr.AntiAlias", pub_cmd)
            self.assertNotIn("tr.OpenGLGraph.AntiAlias", pub_cmd)

            # 3D OpenGL graph uses tr.OpenGLGraph.AntiAlias:=2 (preview) / :=1 (publication)
            mock_3d_layer = MagicMock()
            mock_3d_layer.get_int.side_effect = lambda k: 1 if k == "is3DGL" else 0
            mock_gp.__iter__.side_effect = lambda: iter([mock_3d_layer])
            mock_op.lt_exec.reset_mock()
            prev_3d = bridge.capture_graph(graph_name="Graph1", mode="preview", return_image=False)
            self.assertTrue(prev_3d["is_3d_opengl"])
            cmd_3d_prev = str(mock_op.lt_exec.call_args.args[0])
            self.assertNotIn("tr.AntiAlias", cmd_3d_prev)
            self.assertIn("tr.OpenGLGraph.AntiAlias:=2", cmd_3d_prev)

            mock_op.lt_exec.reset_mock()
            pub_3d = bridge.capture_graph(graph_name="Graph1", mode="publication", return_image=False)
            self.assertTrue(pub_3d["is_3d_opengl"])
            cmd_3d_pub = str(mock_op.lt_exec.call_args.args[0])
            self.assertNotIn("tr.AntiAlias", cmd_3d_pub)
            self.assertIn("tr.OpenGLGraph.AntiAlias:=1", cmd_3d_pub)
            mock_gp.__iter__.side_effect = lambda: iter([])

            # Interactive 'ask' policy rejected
            self.assertFalse(bridge.capture_graph(overwrite_policy="ask")["ok"])

            # Non-interactive skip / rename on disk save
            with tempfile.TemporaryDirectory() as tmp:
                existing = Path(tmp) / "fig.png"
                existing.write_bytes(b"old")
                skipped = bridge.capture_graph(graph_name="Graph1", save_path=str(existing), overwrite_policy="skip")
                self.assertFalse(skipped["ok"])
                self.assertTrue(skipped["skipped"])
                renamed = bridge.capture_graph(graph_name="Graph1", save_path=str(existing), overwrite_policy="rename")
                self.assertTrue(renamed["ok"])
                self.assertTrue((Path(tmp) / "fig_1.png").is_file())


class TestPowerPointMasterPageUpdateAndCleanup(unittest.TestCase):
    def test_master_page_fallback_and_com_cleanup_and_update_existing(self) -> None:
        gp_mp = MagicMock()
        gp_mp.name = "GraphMP"
        gp_mp.lname = "Master Page Plot"
        gp_mp.get_int.side_effect = lambda k: 1 if k == "usemaster" else 0
        gp_mp.get_str.return_value = ""
        def _write_fb(p, **kw):
            Path(p).write_bytes(b"\x89PNG\r\n\x1a\nFB")
            return p

        gp_mp.save_fig.side_effect = _write_fb

        fake_op = MagicMock()
        fake_op.find_graph.return_value = gp_mp
        fake_op.lt_exec.return_value = False  # force save_fig fallback cleanly

        fake_shape = MagicMock(Left=10.0, Top=20.0, Width=300.0, Height=200.0)
        fake_slide = MagicMock()
        fake_slide.Shapes.AddPicture.return_value = fake_shape
        fake_slide.Shapes.Title.Top = 10.0
        fake_slide.Shapes.Title.Height = 30.0
        fake_pres = MagicMock()
        fake_pres.PageSetup.SlideWidth = 960.0
        fake_pres.PageSetup.SlideHeight = 540.0
        fake_pres.Slides.Count = 0
        fake_pres.Slides.Add.return_value = fake_slide
        fake_pres.SaveAs.side_effect = lambda p: Path(p).write_bytes(b"PK\x03\x04pptx")
        fake_ppt = MagicMock()
        fake_ppt.Presentations.Add.return_value = fake_pres

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "mp_deck.pptx"
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_connect_powerpoint", return_value=(fake_ppt, True)),
            ):
                # error mode stops before modifying deck
                err_res = powerpoint.send_graphs_to_powerpoint(
                    graphs=["GraphMP"], ppt_path=str(out), master_page_fallback="error"
                )
                self.assertFalse(err_res["ok"])
                self.assertTrue(err_res["uses_master_page"])

                # image fallback renders high-DPI PNG, inserts picture, verifies .pptx, closes/quits COM
                img_res = powerpoint.send_graphs_to_powerpoint(
                    graphs=["GraphMP"],
                    ppt_path=str(out),
                    visible=False,
                    master_page_fallback="image",
                    position={"left": 0.1, "top": 0.2, "width": 0.8, "height": 0.6},
                )
                self.assertTrue(img_res["ok"])
                self.assertTrue(img_res["verified"])
                self.assertEqual(img_res["image_fallback_graphs"], ["GraphMP"])
                self.assertTrue(any("Master Page" in w for w in img_res["warnings"]))
                fake_slide.Shapes.AddPicture.assert_called_once()
                fake_pres.Close.assert_called_once()
                fake_ppt.Quit.assert_called_once()

                # Update existing shape in place via Tag match
                old_shape = MagicMock(Left=55.0, Top=66.0, Width=400.0, Height=250.0)
                old_shape.Tags.Item.return_value = "GraphMP"
                existing_slide = MagicMock()
                existing_slide.Shapes.Count = 1
                existing_slide.Shapes.side_effect = lambda i: old_shape
                existing_slide.Shapes.AddPicture.return_value = fake_shape
                update_pres = MagicMock()
                update_pres.PageSetup.SlideWidth = 960.0
                update_pres.PageSetup.SlideHeight = 540.0
                update_pres.Slides.Count = 1
                update_pres.Slides.side_effect = lambda i: existing_slide
                update_pres.SaveAs.side_effect = lambda p: Path(p).write_bytes(b"PK\x03\x04updated")
                fake_ppt.Presentations.Open.return_value = update_pres

                upd_res = powerpoint.send_graphs_to_powerpoint(
                    graphs=["GraphMP"],
                    ppt_path=str(out),
                    update_existing=True,
                    master_page_fallback="image",
                )
                self.assertTrue(upd_res["ok"])
                self.assertEqual(upd_res["updated_graphs"], ["GraphMP"])
                self.assertEqual(upd_res["slide_count_added"], 0)
                old_shape.Delete.assert_called_once()


class TestIntelligenceLayer(unittest.TestCase):
    def test_profile_project_and_house_style_session_memory(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.pe.root_folder.return_value = MagicMock(obj=MagicMock(Path=r"C:\Users\alice\Proj", Folders=[]))
        mock_wb = MagicMock()
        mock_wb.name = "Spectra1"
        mock_wks = MagicMock()
        mock_wks.name = "FitNL1"
        mock_wks.cols = 2
        c0 = MagicMock()
        c0.GetLongName.return_value = "Wavelength"
        c0.GetUnits.return_value = "nm"
        c1 = MagicMock()
        c1.GetLongName.return_value = "Absorbance"
        c1.GetUnits.return_value = "a.u."
        mock_wks.obj = [c0, c1]
        mock_wb.__iter__.return_value = iter([mock_wks])

        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.get_int.return_value = 0
        mock_gp.get_str.return_value = "custom_acs.otpu"
        mock_gl = MagicMock()
        mock_gl.get_int.side_effect = lambda k: {"x.label.pt": 18, "x.ticks": 1, "x.showAxes": 3}.get(k, 0)
        mock_gl.label.side_effect = lambda k: MagicMock(get_int=lambda _: 22)
        dp = MagicMock(color=(0, 114, 178), symbol_size=8)
        dp.get_float.return_value = 2.5
        mock_gl.plot_list.return_value = [dp]
        mock_gp.__getitem__.return_value = mock_gl
        mock_op.pages.side_effect = lambda t: [mock_wb] if t == "w" else ([mock_gp] if t == "g" else [])

        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(bridge, "list_origin_processes", return_value=[{"pid": 9}]),
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_op", mock_op),
                patch.object(bridge, "pythoncom", None),
            ):
                prof = bridge.profile_project(save_profile=True)
                self.assertTrue(prof["ok"])
                self.assertTrue(prof["profile_saved"])
                self.assertNotIn("alice", str(prof["folder_summary"]))
                self.assertEqual(prof["house_style"]["figure_defaults"]["axis_tick_font_size"], 18)
                self.assertEqual(prof["house_style"]["color_palettes"]["categorical_traces"], ["#0072B2"])
                self.assertEqual(prof["fit_patterns"]["fit_sheets"], ["Spectra1!FitNL1"])

                hs_read = sessions.read_session_memory("house_style")
                self.assertTrue(hs_read["ok"])
                prefs_read = sessions.read_session_memory("preferences")
                self.assertTrue(prefs_read["ok"])
                search_res = sessions.search_session_memory()
                self.assertTrue(search_res["has_house_style_profile"])

                # Preset resolution merges house_style cleanly
                resolved = preferences.resolve_style_preset("house_style", house_style=hs_read["profile"])
                self.assertEqual(resolved["figure_defaults"]["axis_tick_font_size"], 18)

                # Capture session redacts paths & secrets
                cap = sessions.capture_markdown_session(
                    "Note for C:\\Users\\alice\\run",
                    "Used API_KEY=sk-secret12345 on sample.",
                )
                md = (Path(tmp) / cap["filename"]).read_text(encoding="utf-8")
                self.assertNotIn("alice", md)
                self.assertNotIn("sk-secret12345", md)

    def test_quirks_guide_verified_and_in_memory_cache_avoids_rereads(self) -> None:
        repo_knowledge = Path(__file__).resolve().parent.parent / "knowledge"
        knowledge.clear_cache()
        quirks_list = knowledge.list_documents(collection="quirks", knowledge_dir=repo_knowledge)
        self.assertTrue(quirks_list["ok"])
        self.assertTrue(any(d["document_id"] == "origin_labtalk_quirks" for d in quirks_list["documents"]))

        doc = knowledge.read_document("origin_labtalk_quirks", max_chars=20_000, knowledge_dir=repo_knowledge)
        self.assertTrue(doc["ok"])
        for marker in (
            "legend.x",
            "ogl:=[<new>]",
            "Bar Charts",
            "-wp",
            "-pfc",
            "expGraph",
            "Master Page",
            "Speed Mode",
            "NLFit.result()",
            "ask",
            "STA",
            "tr.OpenGLGraph.AntiAlias",
        ):
            self.assertIn(marker, doc["content"])

        # Subsequent search/read hits in-memory cache without re-reading disk bytes
        hit = knowledge.search_knowledge("legend.x legend.left", collection="quirks", knowledge_dir=repo_knowledge)
        self.assertTrue(hit["ok"])
        self.assertGreaterEqual(hit["count"], 1)
        with patch.object(Path, "read_bytes", side_effect=AssertionError("Should use in-memory cache!")):
            cached_read = knowledge.read_document("origin_labtalk_quirks", knowledge_dir=repo_knowledge)
            self.assertTrue(cached_read["ok"])
            cached_search = knowledge.search_knowledge("Master Page OLE", collection="quirks", knowledge_dir=repo_knowledge)
            self.assertTrue(cached_search["ok"])


class TestThreeLayerErrorDetectorAndLegendReadback(unittest.TestCase):
    def _mock_op_ctx(self, mock_op: MagicMock):
        return (
            patch.object(bridge, "list_origin_processes", return_value=[{"pid": 321, "visible": True}]),
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_op", mock_op),
            patch.object(bridge, "pythoncom", None),
        )

    def test_layer_a_com_execute_false_and_sentinel(self) -> None:
        class _FakePO:
            def __bool__(self) -> bool:
                return True

            def Execute(self, _script: str) -> bool:
                return False

        mock_op = MagicMock()
        mock_op.po = _FakePO()
        mock_op.lt_float.return_value = 0.0
        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            res = bridge.execute_labtalk("expGraph;")
        self.assertFalse(res["ok"])
        self.assertFalse(res["labtalk_completed"])
        self.assertFalse(res["verified"])
        self.assertEqual(res["origin_errors"], [])
        self.assertFalse(res["toast_detected"])

    def test_layer_b_mocked_pink_toast_forces_unverified_and_redacts_unc(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_exec.return_value = True
        mock_op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 0.0
        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "2D Plot"
        mock_gp.__iter__.return_value = iter([])

        def _fake_save(p, **_kw):
            Path(p).write_bytes(b"\x89PNG\r\n\x1a\nOK")
            return p

        mock_gp.save_fig.side_effect = _fake_save
        mock_op.find_graph.return_value = mock_gp

        toast = [
            {
                "hwnd": 909,
                "pid": 321,
                "class_name": "OriginToast",
                "text": "expGraph:X-Function failed to execute! Failed to resolve tree node, VarName = tr, fail to get node from path: AntiAlias",
                "errors": [
                    "expGraph:X-Function failed to execute! Failed to resolve tree node, VarName = tr, fail to get node from path: AntiAlias"
                ],
            }
        ]
        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with (
            p1,
            p2,
            p3,
            p4,
            patch.object(bridge, "scan_origin_toasts", return_value=toast),
            patch.object(bridge, "read_origin_messages_log_text", return_value=""),
        ):
            cap = bridge.capture_graph(graph_name="Graph1", return_image=False)
        self.assertTrue(cap["toast_detected"])
        self.assertFalse(cap["verified"])
        self.assertTrue(any("AntiAlias" in e for e in cap["origin_errors"]))

    def test_layer_c_messages_log_diff_and_notes_errlog_cleanup(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_exec.return_value = True
        mock_op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 0.0

        fake_notes = MagicMock()
        fake_notes.name = "__mcp_errlog"
        fake_notes.text = r"Error: cannot read \\fileserver\labshare\alice\bad.csv"
        mock_op.find_notes.return_value = fake_notes

        log_seq = iter(["old info", "old info\n#Command Error: unknown option"])
        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with (
            p1,
            p2,
            p3,
            p4,
            patch.object(bridge, "scan_origin_toasts", return_value=[]),
            patch.object(bridge, "read_origin_messages_log_text", side_effect=lambda **_k: next(log_seq)),
        ):
            res = bridge.execute_labtalk("type 1;")

        self.assertFalse(res["ok"])
        self.assertFalse(res["verified"])
        self.assertFalse(res["toast_detected"])
        self.assertTrue(any("#Command Error" in e for e in res["origin_errors"]))
        self.assertTrue(any("\\\\<redacted>" in e and "fileserver" not in e for e in res["origin_errors"]))
        fake_notes.destroy.assert_called_once()

    def test_legend_position_and_frame_readback_verification(self) -> None:
        mock_op = MagicMock()
        mock_op.po = True
        mock_op.lt_exec.return_value = True
        mock_op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 0.0

        lgnd_state = {"x": 2.0, "y": 4.0, "background": 1, "show": 1, "attach": 2}
        mock_lgnd = MagicMock()
        mock_lgnd.get_float.side_effect = lambda k: 2.0 if k == "dx" else (1.0 if k == "dy" else lgnd_state.get(k, 0.0))
        mock_lgnd.get_int.side_effect = lambda k: lgnd_state.get(k, 0)

        mock_gl = MagicMock()
        mock_gl.xlim = (0.0, 10.0)
        mock_gl.ylim = (0.0, 5.0)
        mock_gl.axis.side_effect = lambda name: MagicMock(
            title=name, limits=[0.0, 10.0] if name == "x" else [0.0, 5.0], scale=1
        )
        mock_gl.plot_list.return_value = [MagicMock()]
        mock_gl.label.side_effect = lambda name: mock_lgnd if name == "Legend" else MagicMock()

        mock_gp = MagicMock()
        mock_gp.name = "Graph1"
        mock_gp.lname = "Legend Test"
        mock_gp.get_int.return_value = 0
        mock_gp.get_str.return_value = ""
        mock_gp.__iter__.side_effect = lambda: iter([mock_gl])
        mock_op.find_graph.return_value = mock_gp

        p1, p2, p3, p4 = self._mock_op_ctx(mock_op)
        with p1, p2, p3, p4:
            # Matching top-left + framed passes verification and emits legend.x/y BEFORE doc -uw;
            ok_res = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="none",
                legend_position="top-left",
                legend_frame=True,
            )
            self.assertTrue(ok_res["ok"])
            self.assertTrue(ok_res["verified"])
            self.assertEqual(ok_res["legend"]["background"], 1)
            lt_cmd = str(mock_op.lt_exec.call_args.args[0])
            self.assertIn("legend.background = 1;", lt_cmd)
            self.assertIn("legend.x =", lt_cmd)
            self.assertIn("legend.y =", lt_cmd)
            self.assertLess(lt_cmd.index("legend.x ="), lt_cmd.index("doc -uw;"))

            # Origin leaves legend unframed in top-right -> verified=False with clear mismatches
            lgnd_state.update({"x": 8.5, "y": 4.2, "background": 0})
            bad_res = bridge.plot_and_style_graph(
                graph_name="Graph1",
                preset="none",
                legend_position="top-left",
                legend_frame=True,
            )
            self.assertTrue(bad_res["ok"])
            self.assertFalse(bad_res["verified"])
            mismatches_text = " ".join(bad_res.get("mismatches", []))
            self.assertIn("legend_frame", mismatches_text)
            self.assertIn("legend_position", mismatches_text)


if __name__ == "__main__":
    unittest.main()
