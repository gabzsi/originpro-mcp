"""Unit tests for PowerPoint OLE export (bridge.copy_graph_ole & originpro_mcp.powerpoint)."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

from originpro_mcp import bridge, powerpoint


class _FakeGraph:
    def __init__(self, name: str, lname: str = "") -> None:
        self.name = name
        self.lname = lname
        self.copy_calls: list[tuple[str, int]] = []

    def copy_page(self, fmt: str, ratio: int = 100) -> None:
        self.copy_calls.append((fmt, ratio))


class _FakeShape:
    def __init__(self, width: float = 800.0, height: float = 400.0, top: float = 0.0) -> None:
        self.Width = width
        self.Height = height
        self.Top = top
        self.Left = 0.0
        self.LockAspectRatio = 0
        self.TextFrame = MagicMock()


class _FakeSlide:
    def __init__(self, layout: int, shape_width: float = 800.0, shape_height: float = 400.0, paste_failures: int = 0) -> None:
        self.layout = layout
        self._paste_failures = paste_failures
        self.paste_attempts = 0
        self.pasted_shape = _FakeShape(width=shape_width, height=shape_height)
        self.title_shape = _FakeShape(width=860.0, height=48.0, top=20.0)
        self.Shapes = MagicMock()
        self.Shapes.Title = self.title_shape
        self.Shapes.Paste.side_effect = self._paste

    def _paste(self) -> _FakeShape:
        self.paste_attempts += 1
        if self.paste_attempts <= self._paste_failures:
            raise RuntimeError("Clipboard temporarily busy")
        return self.pasted_shape


class _FakePresentation:
    def __init__(self, slide_width: float = 960.0, slide_height: float = 540.0, initial_slides: int = 0) -> None:
        self.PageSetup = MagicMock(SlideWidth=slide_width, SlideHeight=slide_height)
        self.slides: list[_FakeSlide] = []
        self.saved_paths: list[str] = []
        self._initial_slides = initial_slides

        self.Slides = MagicMock()
        type(self.Slides).Count = property(lambda _s: self._initial_slides + len(self.slides))
        self.Slides.Add.side_effect = self._add_slide

    def _add_slide(self, index: int, layout: int) -> _FakeSlide:
        slide = _FakeSlide(layout=layout)
        self.slides.append(slide)
        return slide

    def SaveAs(self, path: str) -> None:
        self.saved_paths.append(path)
        Path(path).write_bytes(b"PK\x03\x04fake-pptx")


class TestPowerPointExport(unittest.TestCase):
    def test_copy_graph_ole_clamps_ratio_and_handles_missing(self) -> None:
        gp = _FakeGraph("Graph1", "Fit Plot")
        fake_op = MagicMock()
        fake_op.find_graph.side_effect = lambda name="": gp if name in ("", "Graph1") else None

        with (
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
        ):
            res = bridge.copy_graph_ole(graph_name="Graph1", ratio=999)
            self.assertTrue(res["ok"])
            self.assertEqual(res["graph"], "Graph1")
            self.assertEqual(res["long_name"], "Fit Plot")
            self.assertEqual(res["format"], "OLE")
            self.assertEqual(res["ratio"], 400)
            self.assertEqual(gp.copy_calls, [("OLE", 400)])

            res_low = bridge.copy_graph_ole(ratio=1)
            self.assertTrue(res_low["ok"])
            self.assertEqual(res_low["ratio"], 10)

            res_missing = bridge.copy_graph_ole(graph_name="NoSuchGraph")
            self.assertFalse(res_missing["ok"])
            self.assertIn("NoSuchGraph", res_missing["error"])

    def test_send_graphs_to_powerpoint_validation_and_empty_project(self) -> None:
        self.assertFalse(powerpoint.send_graphs_to_powerpoint(graphs=[])["ok"])
        self.assertFalse(powerpoint.send_graphs_to_powerpoint(ppt_path="report.txt")["ok"])

        fake_op = MagicMock()
        fake_op.pages.return_value = iter([])
        with (
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
        ):
            res = powerpoint.send_graphs_to_powerpoint()
        self.assertFalse(res["ok"])
        self.assertIn("No graphs found", res["error"])

    def test_send_graphs_to_powerpoint_missing_powerpoint_error(self) -> None:
        gp = _FakeGraph("Graph1", "Plot 1")
        fake_op = MagicMock()
        fake_op.pages.return_value = iter([gp])

        with (
            patch.object(bridge, "get_origin_dialogs", return_value=[]),
            patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
            patch.object(powerpoint, "_dispatch_powerpoint", side_effect=RuntimeError("No PowerPoint")),
        ):
            res = powerpoint.send_graphs_to_powerpoint()
        self.assertFalse(res["ok"])
        self.assertIn("mode='clipboard'", res["error"])

    def test_send_graphs_to_powerpoint_new_deck_titles_and_centering(self) -> None:
        gp1 = _FakeGraph("Graph1", "Gaussian Fit")
        gp2 = _FakeGraph("Graph2", "")
        fake_op = MagicMock()
        fake_op.pages.return_value = iter([gp1, gp2])

        pres = _FakePresentation(slide_width=960.0, slide_height=540.0)
        fake_ppt = MagicMock()
        fake_ppt.Presentations.Add.return_value = pres

        with tempfile.TemporaryDirectory() as tmp:
            out_pptx = Path(tmp) / "nested" / "deck.pptx"
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=fake_ppt),
            ):
                res = powerpoint.send_graphs_to_powerpoint(ppt_path=str(out_pptx), ratio=150)

            self.assertTrue(res["ok"])
            self.assertEqual(res["slide_count_added"], 2)
            self.assertEqual(res["graphs"], ["Graph1", "Graph2"])
            self.assertTrue(res["saved"])
            self.assertEqual(res["format"], "OLE")
            self.assertEqual(res["ppt_path"], powerpoint.redact_paths(str(out_pptx.resolve())))

        fake_ppt.Presentations.Add.assert_called_once()
        fake_ppt.Presentations.Open.assert_not_called()
        self.assertEqual(gp1.copy_calls, [("OLE", 150)])
        self.assertEqual(gp2.copy_calls, [("OLE", 150)])

        s1, s2 = pres.slides
        self.assertEqual(s1.layout, powerpoint.PP_LAYOUT_TITLE_ONLY)
        self.assertEqual(s1.title_shape.TextFrame.TextRange.Text, "Gaussian Fit")
        self.assertEqual(s2.title_shape.TextFrame.TextRange.Text, "Graph2")

        # Aspect ratio 800:400 = 2.0 preserved, centered horizontally, placed below title
        shape1 = s1.pasted_shape
        self.assertAlmostEqual(shape1.Width / shape1.Height, 2.0, places=5)
        self.assertAlmostEqual(shape1.Left, (960.0 - shape1.Width) / 2.0, places=5)
        self.assertGreaterEqual(shape1.Top, s1.title_shape.Top + s1.title_shape.Height)

    def test_send_graphs_to_powerpoint_append_vs_overwrite_and_paste_retry(self) -> None:
        gp = _FakeGraph("Graph1", "Plot 1")
        fake_op = MagicMock()
        fake_op.find_graph.return_value = gp

        pres_open = _FakePresentation(initial_slides=3)
        slide_with_retry = _FakeSlide(layout=powerpoint.PP_LAYOUT_BLANK, shape_width=400.0, shape_height=800.0, paste_failures=2)
        pres_open.Slides.Add.side_effect = lambda _idx, _layout: pres_open.slides.append(slide_with_retry) or slide_with_retry

        fake_ppt = MagicMock()
        fake_ppt.Presentations.Open.return_value = pres_open
        fake_ppt.Presentations.Add.return_value = _FakePresentation()

        with tempfile.TemporaryDirectory() as tmp:
            existing = Path(tmp) / "existing.pptx"
            existing.write_bytes(b"placeholder")

            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=fake_ppt),
                patch.object(powerpoint.time, "sleep") as mock_sleep,
            ):
                res_append = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"],
                    ppt_path=str(existing),
                    add_titles=False,
                    append=True,
                    save=False,
                )
                self.assertTrue(res_append["ok"])
                self.assertFalse(res_append["saved"])
                fake_ppt.Presentations.Open.assert_called_once_with(str(existing.resolve()))
                self.assertEqual(slide_with_retry.paste_attempts, 3)
                self.assertEqual(mock_sleep.call_count, 2)
                self.assertAlmostEqual(
                    slide_with_retry.pasted_shape.Width / slide_with_retry.pasted_shape.Height,
                    0.5,
                    places=5,
                )

                res_blocked = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"],
                    ppt_path=str(existing),
                    append=False,
                    save=True,
                )
                self.assertFalse(res_blocked["ok"])
                self.assertIn("overwrite", res_blocked["error"].lower())
                fake_ppt.Presentations.Add.assert_not_called()

                res_new = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"],
                    ppt_path=str(existing),
                    append=False,
                    save=True,
                    overwrite=True,
                )
                self.assertTrue(res_new["ok"])
                self.assertTrue(res_new["saved"])
                fake_ppt.Presentations.Add.assert_called_once()

    @unittest.skipUnless(sys.platform == "win32", "Requires pywin32 on Windows")
    def test_dispatch_powerpoint_repairs_broken_gen_py_and_falls_back(self) -> None:
        import win32com.client  # type: ignore[import-untyped]
        import win32com.client.dynamic  # type: ignore[import-untyped]
        import win32com.client.gencache as gencache  # type: ignore[import-untyped]

        with tempfile.TemporaryDirectory() as tmp:
            gen_dir = Path(tmp)
            broken = gen_dir / "91493440-5A91-11CF-8700-00AA0060263Bx0x2x12"
            (broken / "__pycache__").mkdir(parents=True)
            healthy = gen_dir / "00000000-0000-0000-0000-000000000000x0x1x0"
            healthy.mkdir()
            (healthy / "__init__.py").write_text("# ok\n", encoding="utf-8")

            fake_ppt = MagicMock()
            err = AttributeError(
                "module 'win32com.gen_py.91493440-5A91-11CF-8700-00AA0060263Bx0x2x12' "
                "has no attribute 'CLSIDToClassMap'"
            )
            with (
                patch.object(gencache, "GetGeneratePath", return_value=str(gen_dir)),
                patch.object(gencache, "__init__", return_value=None),
                patch.object(win32com.client, "Dispatch", side_effect=[err, fake_ppt]) as mock_dispatch,
            ):
                got = powerpoint._dispatch_powerpoint()

            self.assertIs(got, fake_ppt)
            self.assertEqual(mock_dispatch.call_count, 2)
            self.assertFalse(broken.exists())
            self.assertTrue(healthy.exists())

            fallback_ppt = MagicMock()
            with (
                patch.object(gencache, "GetGeneratePath", return_value=str(gen_dir)),
                patch.object(gencache, "__init__", return_value=None),
                patch.object(win32com.client, "Dispatch", side_effect=[err, err]),
                patch.object(win32com.client.dynamic, "Dispatch", return_value=fallback_ppt) as mock_dyn,
            ):
                got_fallback = powerpoint._dispatch_powerpoint()

            self.assertIs(got_fallback, fallback_ppt)
            mock_dyn.assert_called_once_with("PowerPoint.Application")

    def test_defaults_headless_slide_title_refresh_and_ppt_lifecycle(self) -> None:
        import inspect

        sig = inspect.signature(powerpoint.send_graphs_to_powerpoint)
        self.assertIs(sig.parameters["visible"].default, False)
        self.assertIs(sig.parameters["keep_open"].default, False)
        self.assertIs(sig.parameters["update_titles"].default, True)

        gp = _FakeGraph("Graph1", "Updated Graph Title")
        gp.get_int = lambda _k: 0  # type: ignore[attr-defined]
        gp.get_str = lambda _k: ""  # type: ignore[attr-defined]
        fake_op = MagicMock()
        fake_op.find_graph.return_value = gp

        def _make_existing_pres(out_bytes: bytes = b"PK\x03\x04upd"):
            old_shape = MagicMock(Left=40.0, Top=60.0, Width=500.0, Height=300.0)
            old_shape.Tags.Item.return_value = "Graph1"
            title_shape = _FakeShape(width=860.0, height=48.0, top=10.0)
            title_shape.TextFrame.TextRange.Text = "Old Title"
            new_shape = _FakeShape(width=500.0, height=300.0)
            existing_slide = MagicMock()
            existing_slide.Shapes.Count = 1
            existing_slide.Shapes.HasTitle = True
            existing_slide.Shapes.Title = title_shape
            existing_slide.Shapes.side_effect = lambda _i: old_shape
            existing_slide.Shapes.Paste.return_value = new_shape
            pres = MagicMock()
            pres.PageSetup.SlideWidth = 960.0
            pres.PageSetup.SlideHeight = 540.0
            pres.Slides.Count = 1
            pres.Slides.side_effect = lambda _i: existing_slide
            pres.SaveAs.side_effect = lambda p: Path(p).write_bytes(out_bytes)
            return pres, title_shape

        with tempfile.TemporaryDirectory() as tmp:
            deck = Path(tmp) / "deck.pptx"
            deck.write_bytes(b"PK\x03\x04init")

            # 1. Spawned POWERPNT.EXE + update_existing refreshes title from gp.lname, closes & quits
            pres1, title1 = _make_existing_pres()
            ppt1 = MagicMock()
            ppt1.Presentations.Open.return_value = pres1
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_list_powerpoint_pids", return_value=[]),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=ppt1),
            ):
                res1 = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"], ppt_path=str(deck), update_existing=True
                )
            self.assertTrue(res1["ok"])
            self.assertTrue(res1["powerpoint_launched"])
            self.assertTrue(res1["presentation_closed"])
            self.assertTrue(res1["powerpoint_closed"])
            self.assertEqual(title1.TextFrame.TextRange.Text, "Updated Graph Title")
            self.assertTrue(res1["slide_mapping"][0]["title_updated"])
            pres1.Close.assert_called_once()
            ppt1.Quit.assert_called_once()

            # 2. Pre-existing POWERPNT.EXE + explicit slide_title closes presentation but NEVER quits PPT
            pres2, title2 = _make_existing_pres()
            ppt2 = MagicMock()
            ppt2.Presentations.Open.return_value = pres2
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_list_powerpoint_pids", return_value=[4242]),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=ppt2),
            ):
                res2 = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"],
                    ppt_path=str(deck),
                    update_existing=True,
                    slide_title="Custom Refreshed Title",
                )
            self.assertTrue(res2["ok"])
            self.assertFalse(res2["powerpoint_launched"])
            self.assertTrue(res2["presentation_closed"])
            self.assertFalse(res2["powerpoint_closed"])
            self.assertEqual(title2.TextFrame.TextRange.Text, "Custom Refreshed Title")
            pres2.Close.assert_called_once()
            ppt2.Quit.assert_not_called()

            # 3. update_titles=False + keep_open=True preserves title and leaves deck/PPT open
            pres3, title3 = _make_existing_pres()
            ppt3 = MagicMock()
            ppt3.Presentations.Open.return_value = pres3
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_list_powerpoint_pids", return_value=[]),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=ppt3),
            ):
                res3 = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"],
                    ppt_path=str(deck),
                    update_existing=True,
                    update_titles=False,
                    keep_open=True,
                )
            self.assertTrue(res3["ok"])
            self.assertFalse(res3["presentation_closed"])
            self.assertFalse(res3["powerpoint_closed"])
            self.assertEqual(title3.TextFrame.TextRange.Text, "Old Title")
            self.assertFalse(res3["slide_mapping"][0]["title_updated"])
            pres3.Close.assert_not_called()
            ppt3.Quit.assert_not_called()

    def test_fallback_png_antialias_3d_only_and_close_before_quit(self) -> None:
        fake_op = MagicMock()
        fake_op.lt_exec.return_value = True
        fake_op.lt_float.side_effect = lambda name: 1.0 if name == "__mcp_sentinel" else 0.0
        gp_2d = MagicMock()
        gp_2d.name = "Graph2D"
        gp_2d.__iter__.return_value = iter([MagicMock(get_int=lambda k: 0)])
        gp_2d.save_fig.side_effect = lambda p, **_kw: (Path(p).write_bytes(b"\x89PNG\r\n\x1a\n2D"), p)[1]

        gp_3d = MagicMock()
        gp_3d.name = "Graph3D"
        gp_3d.__iter__.return_value = iter([MagicMock(get_int=lambda k: 1 if k == "is3DGL" else 0)])
        gp_3d.save_fig.side_effect = lambda p, **_kw: (Path(p).write_bytes(b"\x89PNG\r\n\x1a\n3D"), p)[1]

        with tempfile.TemporaryDirectory() as tmp:
            powerpoint._export_graph_fallback_png(fake_op, gp_2d, Path(tmp), 300)
            cmd_2d = str(fake_op.lt_exec.call_args.args[0])
            self.assertNotIn("tr.AntiAlias", cmd_2d)
            self.assertNotIn("tr.OpenGLGraph.AntiAlias", cmd_2d)

            fake_op.lt_exec.reset_mock()
            powerpoint._export_graph_fallback_png(fake_op, gp_3d, Path(tmp), 300)
            cmd_3d = str(fake_op.lt_exec.call_args.args[0])
            self.assertNotIn("tr.AntiAlias", cmd_3d)
            self.assertIn("tr.OpenGLGraph.AntiAlias:=1", cmd_3d)

            # Verify pres.Close() executes strictly before ppt.Quit()
            call_order: list[str] = []
            gp = _FakeGraph("Graph1", "Order Test")
            gp.get_int = lambda _k: 0  # type: ignore[attr-defined]
            gp.get_str = lambda _k: ""  # type: ignore[attr-defined]
            fake_op.find_graph.return_value = gp
            pres = _FakePresentation()
            pres.Close = lambda: call_order.append("close")  # type: ignore[attr-defined]
            ppt = MagicMock()
            ppt.Presentations.Add.return_value = pres
            ppt.Quit.side_effect = lambda: call_order.append("quit")
            with (
                patch.object(bridge, "get_origin_dialogs", return_value=[]),
                patch.object(bridge, "_attach_existing_origin", return_value=fake_op),
                patch.object(powerpoint, "_list_powerpoint_pids", return_value=[]),
                patch.object(powerpoint, "_dispatch_powerpoint", return_value=ppt),
            ):
                res = powerpoint.send_graphs_to_powerpoint(
                    graphs=["Graph1"], ppt_path=str(Path(tmp) / "order.pptx")
                )
            self.assertTrue(res["ok"])
            self.assertEqual(call_order, ["close", "quit"])


if __name__ == "__main__":
    unittest.main()
