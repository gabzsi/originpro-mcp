"""Unit tests for originpro_mcp.sessions."""

from __future__ import annotations

import json
import re
import tempfile
import unittest
from pathlib import Path

from originpro_mcp import sessions


class TestSessions(unittest.TestCase):
    def test_append_tool_call_record_redacts_secrets_and_omits_bulk_keys(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sdir = Path(tmp)
            rid = sessions.append_tool_call_record(
                "set_column_data",
                {
                    "api_key": "super-secret-key",
                    "authToken": "bearer-xyz",
                    "data": [1, 2, 3, 4],
                    "file_path": r"C:\Users\alice\secret_dir\sample.csv",
                    "book": "Book1",
                },
                result={
                    "ok": True,
                    "image_base64": "AAAA" * 50,
                    "password_hint": "hunter2",
                    "values": {"a": 1, "b": 2},
                },
                duration_ms=12.345,
                session_dir=sdir,
            )
            self.assertIsNotNone(rid)
            self.assertRegex(rid, r"^[0-9a-f]{32}$")

            log_files = list(sdir.glob("tool-calls-*.jsonl"))
            self.assertEqual(len(log_files), 1)
            lines = log_files[0].read_text(encoding="utf-8").splitlines()
            self.assertEqual(len(lines), 1)
            rec = json.loads(lines[0])

            self.assertEqual(rec["record_id"], rid)
            self.assertEqual(rec["tool"], "set_column_data")
            self.assertTrue(rec["ok"])
            self.assertEqual(rec["duration_ms"], 12.35)
            self.assertEqual(rec["arguments"]["api_key"], "<redacted>")
            self.assertEqual(rec["arguments"]["authToken"], "<redacted>")
            self.assertEqual(rec["arguments"]["data"], "<omitted list len=4>")
            self.assertEqual(rec["arguments"]["file_path"], "sample.csv")
            self.assertEqual(rec["arguments"]["book"], "Book1")
            self.assertEqual(rec["result_summary"]["image_base64"], "<omitted>")
            self.assertEqual(rec["result_summary"]["password_hint"], "<redacted>")
            self.assertEqual(rec["result_summary"]["values"], "<omitted dict keys=2>")

    def test_append_tool_call_record_truncates_oversized_record(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sdir = Path(tmp)
            big_result = {f"k{i}": "x" * 450 for i in range(40)}
            rid = sessions.append_tool_call_record(
                "inspect_project",
                {"max_depth": 5},
                result=big_result,
                session_dir=sdir,
            )
            self.assertIsNotNone(rid)
            log_file = next(sdir.glob("tool-calls-*.jsonl"))
            rec = json.loads(log_file.read_text(encoding="utf-8").strip())
            self.assertTrue(rec.get("truncated"))
            self.assertNotIn("result_summary", rec)

    def test_capture_markdown_session_validation_and_write(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sdir = Path(tmp)
            self.assertFalse(sessions.capture_markdown_session("", "body", session_dir=sdir)["ok"])
            self.assertFalse(sessions.capture_markdown_session("title", "   ", session_dir=sdir)["ok"])
            self.assertFalse(
                sessions.capture_markdown_session(
                    "too big", "a" * (sessions._MAX_SUMMARY_BYTES + 1), session_dir=sdir
                )["ok"]
            )

            res = sessions.capture_markdown_session(
                "XRD Fit Run 1",
                "Fitted Gaussian peak at 28.4 deg.",
                tags=["xrd", "fitting"],
                session_dir=sdir,
            )
            self.assertTrue(res["ok"])
            self.assertRegex(res["record_id"], r"^[0-9a-f]{32}$")
            md_path = sdir / res["filename"]
            self.assertTrue(md_path.is_file())
            content = md_path.read_text(encoding="utf-8")
            self.assertIn("record_type: summary", content)
            self.assertIn("# XRD Fit Run 1", content)
            self.assertIn("Fitted Gaussian peak at 28.4 deg.", content)

    def test_search_and_read_session_memory_and_hex_validation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            sdir = Path(tmp)
            sum_res = sessions.capture_markdown_session(
                "Raman Calibration",
                "Silicon peak calibrated to 520.7 cm-1.",
                tags=["raman"],
                session_dir=sdir,
            )
            call_id = sessions.append_tool_call_record(
                "execute_labtalk",
                {"script": "win -a Book1;"},
                error="OriginPro reported LabTalk execution failure.",
                session_dir=sdir,
            )

            # Invalid record_type
            bad_type = sessions.search_session_memory(record_type="invalid", session_dir=sdir)
            self.assertFalse(bad_type["ok"])

            # Search all
            all_hits = sessions.search_session_memory(query="silicon", session_dir=sdir)
            self.assertTrue(all_hits["ok"])
            self.assertEqual(all_hits["count"], 1)
            self.assertEqual(all_hits["results"][0]["record_id"], sum_res["record_id"])

            # Search tool calls only
            call_hits = sessions.search_session_memory(
                query="labtalk", record_type="tool_call", session_dir=sdir
            )
            self.assertTrue(call_hits["ok"])
            self.assertEqual(call_hits["count"], 1)
            self.assertEqual(call_hits["results"][0]["record_id"], call_id)
            self.assertFalse(call_hits["results"][0]["ok"])

            # Hex ID validation
            for bad_id in ("", "abc", "g" * 32, "a" * 31, "a" * 33):
                r = sessions.read_session_memory(bad_id, session_dir=sdir)
                self.assertFalse(r["ok"], f"Expected failure for id={bad_id!r}")

            # Uppercase hex is normalized to lowercase and validated
            upper_read = sessions.read_session_memory(sum_res["record_id"].upper(), session_dir=sdir)
            self.assertTrue(upper_read["ok"])
            self.assertEqual(upper_read["record"]["record_type"], "summary")

            # Valid hex ID not found
            missing = sessions.read_session_memory("0" * 32, session_dir=sdir)
            self.assertFalse(missing["ok"])


if __name__ == "__main__":
    unittest.main()
