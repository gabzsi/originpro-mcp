"""Unit tests for originpro_mcp.server (FastMCP profile filtering, isError, capture_window, logging)."""

from __future__ import annotations

import asyncio
import base64
import json
import os
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import patch

from mcp.types import CallToolResult, ImageContent, TextContent

from originpro_mcp import config, server


class TestServer(unittest.TestCase):
    def test_tool_registration_full_vs_core_profile(self) -> None:
        expected_core_new = {
            "create_graph",
            "inspect_graph",
            "linear_fit",
            "nonlinear_fit",
            "set_graph_axes",
            "list_matrices",
            "manage_sheet",
            "query_origin_help",
            "copy_graph_ole",
            "send_graphs_to_powerpoint",
            "import_multiple_files",
            "get_user_preferences",
            "set_user_preferences",
        }
        with patch.dict(os.environ, {config.ORIGIN_TOOL_PROFILE_ENV: "full"}):
            full_tools = asyncio.run(server.mcp.list_tools())
        full_names = {t.name for t in full_tools}
        self.assertEqual(len(full_names), 41)
        self.assertTrue(config.OPTIONAL_FULL_ONLY_TOOLS.issubset(full_names))
        self.assertNotIn("create_html_report", full_names)
        self.assertIn("send_graphs_to_powerpoint", config.PROGRESS_HEARTBEAT_TOOL_NAMES)
        self.assertIn("import_multiple_files", config.PROGRESS_HEARTBEAT_TOOL_NAMES)
        self.assertTrue(expected_core_new.issubset(full_names))

        with patch.dict(os.environ, {config.ORIGIN_TOOL_PROFILE_ENV: "core"}):
            core_tools = asyncio.run(server.mcp.list_tools())
        core_names = {t.name for t in core_tools}
        self.assertEqual(len(core_names), 38)
        self.assertTrue(core_names.isdisjoint(config.OPTIONAL_FULL_ONLY_TOOLS))
        self.assertNotIn("create_html_report", core_names)
        self.assertTrue(expected_core_new.issubset(core_names))

    def test_query_origin_help_and_powerpoint_delegation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.knowledge,
                    "search_knowledge",
                    return_value={"ok": True, "count": 1, "results": [{"document_id": "manual_fitfunc_e_h"}]},
                ) as mock_search,
                patch.object(
                    server.powerpoint,
                    "send_graphs_to_powerpoint",
                    return_value={"ok": True, "slide_count_added": 2, "graphs": ["Graph1", "Graph2"], "format": "OLE"},
                ) as mock_ppt,
                patch.object(
                    server.bridge,
                    "copy_graph_ole",
                    return_value={"ok": True, "graph": "Graph1", "long_name": "Plot 1", "format": "OLE", "ratio": 100},
                ) as mock_ole,
            ):
                help_res = asyncio.run(server.mcp.call_tool("query_origin_help", {"query": "Gauss", "limit": 5}))
                ole_res = asyncio.run(server.mcp.call_tool("copy_graph_ole", {"graph_name": "Graph1", "ratio": 120}))
                ppt_res = asyncio.run(
                    server.mcp.call_tool(
                        "send_graphs_to_powerpoint",
                        {"ppt_path": str(Path(tmp) / "deck.pptx")},
                    )
                )

        mock_search.assert_called_once_with(query="Gauss", collection="manuals", limit=5)
        mock_ole.assert_called_once_with(graph_name="Graph1", ratio=120, timeout=None)
        mock_ppt.assert_called_once_with(
            graphs=None,
            ppt_path=str(Path(tmp) / "deck.pptx"),
            ratio=100,
            add_titles=True,
            append=True,
            save=True,
            visible=True,
            overwrite=False,
            timeout=None,
        )
        self.assertEqual(help_res[1]["count"], 1)
        self.assertTrue(ole_res[1]["ok"])
        self.assertTrue(ppt_res[1]["ok"])

    def test_get_origin_dialogs_include_uia_delegation(self) -> None:
        fake_dialogs = [
            {
                "hwnd": 777,
                "title": "Alert",
                "uia": {"ok": True, "title": "Alert", "texts": ["Ready"], "buttons": ["OK"]},
            }
        ]
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(server.dialogs, "get_origin_dialogs", return_value=fake_dialogs) as mock_dlgs,
            ):
                res = asyncio.run(server.mcp.call_tool("get_origin_dialogs", {"include_uia": True}))

        mock_dlgs.assert_called_once_with(include_uia=True)
        self.assertIsInstance(res, tuple)
        _content, structured = res
        self.assertEqual(structured["count"], 1)
        self.assertEqual(structured["dialogs"], fake_dialogs)

    def test_is_error_conversion_and_origin_status_exemption(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.bridge,
                    "execute_labtalk",
                    return_value={"ok": False, "error": "OriginPro is not running."},
                ),
            ):
                res = asyncio.run(server.mcp.call_tool("execute_labtalk", {"script": "type 1;"}))

        self.assertIsInstance(res, CallToolResult)
        self.assertTrue(res.isError)
        self.assertEqual(res.structuredContent["ok"], False)

        # origin_status is never converted to isError=True even if ok=False
        self.assertFalse(server._is_error_result("origin_status", {"ok": False, "error": "diag"}))
        self.assertTrue(server._is_error_result("execute_labtalk", {"ok": False}))
        self.assertTrue(server._is_error_result("execute_labtalk", {"ok": True, "error": "warn"}))

    def test_capture_window_returns_text_and_image_without_duplicate_base64(self) -> None:
        fake_png = b"\x89PNG\r\n\x1a\nSERVERPNG"
        b64_png = base64.b64encode(fake_png).decode("ascii")
        bridge_payload = {
            "ok": True,
            "graph": "Graph1",
            "long_name": "Plot 1",
            "width_requested": 1200,
            "bytes": len(fake_png),
            "image_base64": b64_png,
        }

        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(server.bridge, "capture_window", return_value=bridge_payload),
            ):
                res = asyncio.run(server.mcp.call_tool("capture_window", {"graph_name": "Graph1"}))

        self.assertIsInstance(res, CallToolResult)
        self.assertFalse(res.isError)
        self.assertEqual(len(res.content), 2)
        self.assertIsInstance(res.content[0], TextContent)
        self.assertIsInstance(res.content[1], ImageContent)

        meta = json.loads(res.content[0].text)
        self.assertEqual(meta["graph"], "Graph1")
        self.assertNotIn("image_base64", meta)
        self.assertNotIn("image_base64", res.structuredContent or {})
        self.assertEqual(res.content[1].mimeType, "image/png")
        self.assertEqual(res.content[1].data, b64_png)

        # Error path for capture_window
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.bridge,
                    "capture_window",
                    return_value={"ok": False, "error": "Graph 'Missing' not found."},
                ),
            ):
                err_res = asyncio.run(server.mcp.call_tool("capture_window", {"graph_name": "Missing"}))
        self.assertTrue(err_res.isError)

    def test_session_logging_hook_and_best_effort_resilience(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sdir = Path(tmp)
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.bridge,
                    "origin_status",
                    return_value={"ok": True, "running": False, "processes": [], "dialogs": []},
                ),
            ):
                asyncio.run(server.mcp.call_tool("origin_status", {}))

            log_files = list(sdir.glob("tool-calls-*.jsonl"))
            self.assertEqual(len(log_files), 1)
            rec = json.loads(log_files[0].read_text(encoding="utf-8").strip())
            self.assertEqual(rec["tool"], "origin_status")
            self.assertTrue(rec["ok"])

        # Logging failure must not break tool execution
        with (
            patch.object(server.sessions, "append_tool_call_record", side_effect=OSError("disk full")),
            patch.object(
                server.bridge,
                "origin_status",
                return_value={"ok": True, "running": False, "processes": [], "dialogs": []},
            ),
        ):
            res = asyncio.run(server.mcp.call_tool("origin_status", {}))
        self.assertIsNotNone(res)

    def test_sync_tools_offload_without_progress_token(self) -> None:
        loop_thread_id = threading.get_ident()
        tool_started = threading.Event()
        release_tool = threading.Event()
        observed_thread_ids: list[int] = []

        def _blocking_status():
            observed_thread_ids.append(threading.get_ident())
            tool_started.set()
            assert release_tool.wait(timeout=2.0), "Event loop was blocked by sync tool!"
            return {"ok": True, "running": False, "processes": [], "dialogs": []}

        async def _run() -> tuple[object, bool]:
            async def _unblocker() -> bool:
                for _ in range(100):
                    if tool_started.is_set():
                        release_tool.set()
                        return True
                    await asyncio.sleep(0.01)
                return False

            return await asyncio.gather(
                server.mcp.call_tool("origin_status", {}),
                _unblocker(),
            )

        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(server.bridge, "origin_status", side_effect=_blocking_status),
            ):
                res, unblocked = asyncio.run(_run())

        self.assertTrue(unblocked)
        self.assertIsNotNone(res)
        self.assertEqual(len(observed_thread_ids), 1)
        self.assertNotEqual(observed_thread_ids[0], loop_thread_id)

    def test_main_starts_background_warmup_before_run(self) -> None:
        call_order: list[str] = []
        with (
            patch.object(
                server.knowledge,
                "start_background_warmup",
                side_effect=lambda: call_order.append("warmup") or True,
            ),
            patch.object(
                server.mcp,
                "run",
                side_effect=lambda: call_order.append("run"),
            ),
            patch.object(server.sys, "argv", ["originpro-mcp"]),
        ):
            server.main()
        self.assertEqual(call_order, ["warmup", "run"])

    def test_create_graph_delegates_apply_default_style(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.bridge,
                    "create_graph",
                    return_value={"ok": True, "graph": "Graph1", "default_style_applied": False},
                ) as mock_create,
            ):
                res = asyncio.run(
                    server.mcp.call_tool(
                        "create_graph",
                        {"book": "Book1", "y_cols": [1], "apply_default_style": False},
                    )
                )

        mock_create.assert_called_once_with(
            book="Book1",
            sheet=0,
            x_col=0,
            y_cols=[1],
            plot_type="l",
            template="",
            long_name="",
            x_title="",
            y_title="",
            apply_default_style=False,
            palette="auto",
            timeout=None,
        )
        self.assertTrue(res[1]["ok"])

    def test_preferences_and_import_multiple_files_tools(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pref_path = Path(tmp) / "prefs.json"
            with (
                patch.dict(
                    os.environ,
                    {
                        config.ORIGIN_SESSION_DIR_ENV: tmp,
                        config.ORIGIN_PREFERENCES_PATH_ENV: str(pref_path),
                    },
                ),
                patch.object(
                    server.bridge,
                    "import_multiple_files",
                    return_value={"ok": True, "book": "Book1", "file_stems": ["a", "b"]},
                ) as mock_imp,
            ):
                get_res = asyncio.run(server.mcp.call_tool("get_user_preferences", {}))
                set_res = asyncio.run(
                    server.mcp.call_tool(
                        "set_user_preferences",
                        {"updates": {"figure_defaults": {"line_width": 2.5}}},
                    )
                )
                imp_res = asyncio.run(
                    server.mcp.call_tool(
                        "import_multiple_files",
                        {"paths": ["a.txt", "b.txt"], "book_name": "Spectra"},
                    )
                )

        self.assertTrue(get_res[1]["ok"])
        self.assertEqual(get_res[1]["preferences"]["figure_defaults"]["axis_title_font_size"], 31)
        self.assertTrue(set_res[1]["ok"])
        self.assertEqual(set_res[1]["preferences"]["figure_defaults"]["line_width"], 2.5)
        self.assertTrue(imp_res[1]["ok"])
        mock_imp.assert_called_once_with(
            paths=["a.txt", "b.txt"],
            book_name="Spectra",
            shared_x=True,
            baseline_path="",
            folder="",
            pattern="*.txt",
            dtype="double",
            keep_dc=False,
            timeout=None,
        )


if __name__ == "__main__":
    unittest.main()
