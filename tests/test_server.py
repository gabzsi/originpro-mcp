"""Unit tests for originpro_mcp.server (22-tool surface, profiles, capture_graph, logging)."""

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

EXPECTED_22_TOOLS = {
    # read-only (10)
    "origin_status",
    "inspect_project",
    "inspect_worksheet",
    "inspect_graph",
    "capture_graph",
    "profile_project",
    "search_origin_docs",
    "read_origin_document",
    "search_session_memory",
    "read_session_memory",
    # analyze extras (11)
    "ensure_origin",
    "dismiss_origin_dialogs",
    "manage_project",
    "import_data",
    "write_worksheet",
    "plot_and_style_graph",
    "fit_curve",
    "batch_analyze",
    "export_to_powerpoint",
    "set_style_preferences",
    "capture_session",
    # execute (1)
    "execute_labtalk",
}


class TestServer(unittest.TestCase):
    def tearDown(self) -> None:
        config.set_cli_tool_profile(None)

    def test_tool_registration_full_vs_core_vs_analyze_vs_readonly(self) -> None:
        with patch.dict(os.environ, {config.ORIGIN_TOOL_PROFILE_ENV: "full"}):
            full_names = {t.name for t in asyncio.run(server.mcp.list_tools())}
        self.assertEqual(full_names, EXPECTED_22_TOOLS)
        self.assertEqual(len(full_names), 22)
        self.assertIn("export_to_powerpoint", config.PROGRESS_HEARTBEAT_TOOL_NAMES)
        self.assertIn("batch_analyze", config.PROGRESS_HEARTBEAT_TOOL_NAMES)

        with patch.dict(os.environ, {config.ORIGIN_TOOL_PROFILE_ENV: "core"}):
            core_names = {t.name for t in asyncio.run(server.mcp.list_tools())}
        self.assertEqual(len(core_names), 19)
        self.assertTrue(core_names.isdisjoint(config.OPTIONAL_FULL_ONLY_TOOLS))

        with patch.dict(
            os.environ,
            {config.ORIGIN_TOOL_PROFILE_ENV: "analyze", config.ORIGIN_ALLOW_EXECUTE_ENV: ""},
        ):
            analyze_names = {t.name for t in asyncio.run(server.mcp.list_tools())}
        self.assertEqual(len(analyze_names), 21)
        self.assertNotIn("execute_labtalk", analyze_names)

        with patch.dict(os.environ, {config.ORIGIN_TOOL_PROFILE_ENV: "read-only"}):
            ro_names = {t.name for t in asyncio.run(server.mcp.list_tools())}
        self.assertEqual(len(ro_names), 10)
        self.assertEqual(ro_names, set(config.READ_ONLY_TOOLS))

    def test_search_docs_and_powerpoint_and_execute_delegation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.knowledge,
                    "search_knowledge",
                    return_value={"ok": True, "count": 1, "results": [{"document_id": "origin_labtalk_quirks"}]},
                ) as mock_search,
                patch.object(
                    server.knowledge,
                    "list_documents",
                    return_value={"ok": True, "count": 6, "documents": []},
                ) as mock_list,
                patch.object(
                    server.powerpoint,
                    "send_graphs_to_powerpoint",
                    return_value={"ok": True, "slide_count_added": 2, "graphs": ["Graph1", "Graph2"], "format": "OLE"},
                ) as mock_ppt,
                patch.object(
                    server.bridge,
                    "run_xfunction",
                    return_value={"ok": True, "command": "smooth npts:=5;"},
                ) as mock_xf,
            ):
                docs_res = asyncio.run(
                    server.mcp.call_tool("search_origin_docs", {"query": "legend.x", "collection": "quirks", "limit": 5})
                )
                list_res = asyncio.run(server.mcp.call_tool("search_origin_docs", {"query": ""}))
                ppt_res = asyncio.run(
                    server.mcp.call_tool("export_to_powerpoint", {"ppt_path": str(Path(tmp) / "deck.pptx")})
                )
                xf_res = asyncio.run(
                    server.mcp.call_tool("execute_labtalk", {"xfunction": "smooth", "args": {"npts": 5}})
                )

        mock_search.assert_called_once_with(query="legend.x", collection="quirks", limit=5)
        mock_list.assert_called_once_with(collection=None)
        mock_ppt.assert_called_once()
        mock_xf.assert_called_once_with(
            name="smooth",
            args={"npts": 5},
            flags="",
            timeout=None,
            verify_completion=True,
            read_vars=None,
        )
        self.assertEqual(docs_res[1]["count"], 1)
        self.assertEqual(list_res[1]["count"], 6)
        self.assertTrue(ppt_res[1]["ok"])
        self.assertTrue(xf_res[1]["ok"])

    def test_origin_status_lock_free_and_uia_delegation(self) -> None:
        fake_status = {"ok": True, "running": True, "dialogs": [{"hwnd": 777}], "dialog_count": 1}
        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(server.bridge, "origin_status", return_value=fake_status) as mock_st,
            ):
                res = asyncio.run(
                    server.mcp.call_tool("origin_status", {"probe_com": False, "include_uia": True})
                )
        mock_st.assert_called_once_with(probe_com=False, include_uia=True)
        self.assertEqual(res[1]["dialog_count"], 1)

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

        self.assertFalse(server._is_error_result("origin_status", {"ok": False, "error": "diag"}))
        self.assertTrue(server._is_error_result("execute_labtalk", {"ok": False}))
        self.assertTrue(server._is_error_result("execute_labtalk", {"ok": True, "error": "warn"}))

    def test_capture_graph_returns_text_and_image_without_duplicate_base64(self) -> None:
        fake_png = b"\x89PNG\r\n\x1a\nSERVERPNG"
        b64_png = base64.b64encode(fake_png).decode("ascii")
        bridge_payload = {
            "ok": True,
            "graph": "Graph1",
            "long_name": "Plot 1",
            "mode": "preview",
            "format": "png",
            "dpi": 120,
            "width_requested": 1000,
            "bytes": len(fake_png),
            "verified": True,
            "image_base64": b64_png,
        }

        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(server.bridge, "capture_graph", return_value=bridge_payload),
            ):
                res = asyncio.run(server.mcp.call_tool("capture_graph", {"graph_name": "Graph1"}))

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

        with tempfile.TemporaryDirectory() as tmp:
            with (
                patch.dict(os.environ, {config.ORIGIN_SESSION_DIR_ENV: tmp}),
                patch.object(
                    server.bridge,
                    "capture_graph",
                    return_value={"ok": False, "error": "Graph 'Missing' not found."},
                ),
            ):
                err_res = asyncio.run(server.mcp.call_tool("capture_graph", {"graph_name": "Missing"}))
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

        def _blocking_status(probe_com: bool = True, include_uia: bool = False):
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

    def test_import_data_single_vs_batch_and_preferences_tool(self) -> None:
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
                    "import_delimited_text",
                    return_value={"ok": True, "book": "Book1"},
                ) as mock_single,
                patch.object(
                    server.bridge,
                    "import_multiple_files",
                    return_value={"ok": True, "book": "Book2", "file_stems": ["a", "b"]},
                ) as mock_multi,
            ):
                bad = asyncio.run(
                    server.mcp.call_tool("import_data", {"path": "a.txt", "paths": ["b.txt"]})
                )
                one = asyncio.run(server.mcp.call_tool("import_data", {"path": "a.txt"}))
                many = asyncio.run(
                    server.mcp.call_tool("import_data", {"paths": ["a.txt", "b.txt"], "book_name": "Spectra"})
                )
                pref_res = asyncio.run(
                    server.mcp.call_tool(
                        "set_style_preferences",
                        {"updates": {"figure_defaults": {"line_width": 2.5}}},
                    )
                )

        self.assertTrue(bad.isError)
        self.assertTrue(one[1]["ok"])
        self.assertTrue(many[1]["ok"])
        mock_single.assert_called_once()
        mock_multi.assert_called_once()
        self.assertTrue(pref_res[1]["ok"])
        self.assertEqual(pref_res[1]["preferences"]["figure_defaults"]["line_width"], 2.5)


if __name__ == "__main__":
    unittest.main()
