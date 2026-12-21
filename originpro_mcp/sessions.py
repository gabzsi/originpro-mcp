"""Bounded JSONL tool-call logging and explicit Markdown session summaries."""

from __future__ import annotations

import hashlib
import json
import os
import re
import threading
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .config import get_session_dir
from .preferences import get_user_preferences
from .safety import redact_paths, redact_payload

_MAX_LOG_FILE_BYTES = 1_000_000
_MAX_LOG_FILES = 64
_MAX_RECORD_BYTES = 16_000
_MAX_SUMMARY_BYTES = 64_000

_OMIT_BULK_KEYS = frozenset(
    {
        "data",
        "values",
        "column_data",
        "columns_data",
        "rows",
        "image_base64",
        "png_base64",
    }
)
_SECRET_KEY_SUBSTRINGS = ("token", "secret", "password", "passwd", "apikey", "api_key", "auth")
_HEX_ID_PATTERN = re.compile(r"^[0-9a-f]{32}$")
_SLUG_PATTERN = re.compile(r"[^a-z0-9]+")

_log_lock = threading.Lock()
_PROCESS_START_STAMP = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
_PID_HEX = f"{os.getpid():x}"
_segment_index = 0


def _sanitize_value(key: str, value: Any, depth: int = 0) -> Any:
    lower_key = key.lower()
    if any(s in lower_key for s in _SECRET_KEY_SUBSTRINGS):
        return "<redacted>"
    if lower_key in _OMIT_BULK_KEYS:
        if isinstance(value, (list, tuple)):
            return f"<omitted list len={len(value)}>"
        if isinstance(value, dict):
            return f"<omitted dict keys={len(value)}>"
        return "<omitted>"
    if depth > 4:
        return "<nested>"
    if isinstance(value, dict):
        return {str(k): _sanitize_value(str(k), v, depth + 1) for k, v in list(value.items())[:40]}
    if isinstance(value, (list, tuple)):
        if len(value) > 25:
            return [_sanitize_value(key, v, depth + 1) for v in value[:20]] + [
                f"...({len(value) - 20} more)"
            ]
        return [_sanitize_value(key, v, depth + 1) for v in value]
    if isinstance(value, str):
        # Strip directory prefixes from obvious Windows/POSIX paths for privacy (cross-platform)
        if ("path" in lower_key or "file" in lower_key) and ("\\" in value or "/" in value):
            value = value.replace("\\", "/").rsplit("/", 1)[-1] or value
        value = redact_paths(value)
        if len(value) > 500:
            return value[:480] + f"...({len(value)} chars)"
        return value
    if isinstance(value, (int, float, bool)) or value is None:
        return value
    return str(value)[:300]


def _current_log_path(session_dir: Path) -> Path:
    global _segment_index
    while True:
        candidate = session_dir / f"tool-calls-{_PROCESS_START_STAMP}-{_PID_HEX}-{_segment_index:03d}.jsonl"
        if not candidate.exists() or candidate.stat().st_size < _MAX_LOG_FILE_BYTES:
            return candidate
        _segment_index += 1


def _prune_old_logs(session_dir: Path) -> None:
    logs = sorted(session_dir.glob("tool-calls-*.jsonl"), key=lambda p: p.stat().st_mtime)
    excess = len(logs) - _MAX_LOG_FILES
    for old in logs[: max(0, excess)]:
        try:
            old.unlink(missing_ok=True)
        except OSError:
            pass


def append_tool_call_record(
    tool_name: str,
    arguments: dict[str, Any],
    *,
    result: Any = None,
    error: str | None = None,
    duration_ms: float | None = None,
    session_dir: Path | None = None,
) -> str | None:
    """Append a bounded, sanitized JSONL record for an MCP tool call."""
    target_dir = session_dir or get_session_dir()
    record_id = uuid.uuid4().hex
    record: dict[str, Any] = {
        "record_id": record_id,
        "record_type": "tool_call",
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "tool": tool_name,
        "arguments": _sanitize_value("arguments", arguments),
        "ok": error is None,
    }
    if duration_ms is not None:
        record["duration_ms"] = round(duration_ms, 2)
    if error is not None:
        record["error"] = redact_paths(str(error))[:800]
    if isinstance(result, dict):
        record["result_summary"] = _sanitize_value("result", result)

    encoded = json.dumps(record, ensure_ascii=False, separators=(",", ":"))
    if len(encoded.encode("utf-8")) > _MAX_RECORD_BYTES:
        record.pop("result_summary", None)
        record["truncated"] = True
        encoded = json.dumps(record, ensure_ascii=False, separators=(",", ":"))

    try:
        with _log_lock:
            target_dir.mkdir(parents=True, exist_ok=True)
            log_path = _current_log_path(target_dir)
            with log_path.open("a", encoding="utf-8") as fh:
                fh.write(encoded + "\n")
            _prune_old_logs(target_dir)
        return record_id
    except OSError:
        return None


def _house_style_path(session_dir: Path | None = None) -> Path:
    return (session_dir or get_session_dir()) / "house_style.json"


def _deep_merge_dict(base: dict[str, Any], updates: dict[str, Any]) -> dict[str, Any]:
    merged = dict(base)
    for k, v in updates.items():
        if isinstance(v, dict) and isinstance(merged.get(k), dict):
            merged[k] = _deep_merge_dict(merged[k], v)
        else:
            merged[k] = v
    return merged


def load_house_style_profile(session_dir: Path | None = None) -> dict[str, Any] | None:
    """Load the saved redacted lab house-style profile, or None if not yet created."""
    path = _house_style_path(session_dir)
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else None
    except (OSError, ValueError):
        return None


def save_house_style_profile(
    profile: dict[str, Any],
    *,
    session_dir: Path | None = None,
) -> dict[str, Any]:
    """Deep-merge and save a compact, redacted lab house-style profile locally."""
    target_dir = session_dir or get_session_dir()
    target_dir.mkdir(parents=True, exist_ok=True)
    path = _house_style_path(target_dir)
    existing = load_house_style_profile(target_dir) or {}
    sanitized = redact_payload(profile)
    if not isinstance(sanitized, dict):
        raise ValueError("House-style profile must be a dict.")
    merged = _deep_merge_dict(existing, sanitized)
    merged["updated_at"] = datetime.now(timezone.utc).isoformat()
    path.write_text(json.dumps(merged, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return merged


def capture_markdown_session(
    title: str,
    summary: str,
    tags: list[str] | None = None,
    session_dir: Path | None = None,
) -> dict[str, Any]:
    """Write an explicit redacted Markdown session summary stamped with a 32-char hex record_id."""
    clean_title = redact_paths((title or "").strip())
    clean_summary = redact_paths((summary or "").strip())
    if not clean_title:
        return {"ok": False, "error": "title must be non-empty."}
    if not clean_summary:
        return {"ok": False, "error": "summary must be non-empty."}
    if len(clean_summary.encode("utf-8")) > _MAX_SUMMARY_BYTES:
        return {"ok": False, "error": f"summary exceeds {_MAX_SUMMARY_BYTES} bytes."}

    target_dir = session_dir or get_session_dir()
    target_dir.mkdir(parents=True, exist_ok=True)

    record_id = uuid.uuid4().hex
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    slug = _SLUG_PATTERN.sub("-", clean_title.lower()).strip("-")[:40] or "session"
    clean_tags = [redact_paths(str(t).strip()) for t in (tags or []) if str(t).strip()][:20]
    sha256 = hashlib.sha256(clean_summary.encode("utf-8")).hexdigest()

    body = (
        f"---\n"
        f"record_id: {record_id}\n"
        f"record_type: summary\n"
        f"timestamp: {datetime.now(timezone.utc).isoformat()}\n"
        f"title: {json.dumps(clean_title)}\n"
        f"tags: {json.dumps(clean_tags)}\n"
        f"sha256: {sha256}\n"
        f"---\n\n"
        f"# {clean_title}\n\n"
        f"{clean_summary}\n"
    )
    file_path = target_dir / f"{stamp}-{slug}-{record_id}.md"
    file_path.write_text(body, encoding="utf-8")
    return {
        "ok": True,
        "record_id": record_id,
        "record_type": "summary",
        "title": clean_title,
        "tags": clean_tags,
        "sha256": sha256,
        "filename": file_path.name,
    }


def _iter_records(
    session_dir: Path,
    record_type: str = "all",
) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    if not session_dir.is_dir():
        return records

    if record_type in ("all", "summary"):
        for md_path in sorted(session_dir.glob("*.md"), reverse=True):
            try:
                text = md_path.read_text(encoding="utf-8", errors="replace")
            except OSError:
                continue
            rid_match = re.search(r"^record_id:\s*([0-9a-f]{32})\s*$", text, re.MULTILINE)
            title_match = re.search(r"^title:\s*(.+)$", text, re.MULTILINE)
            ts_match = re.search(r"^timestamp:\s*(.+)$", text, re.MULTILINE)
            record_id = rid_match.group(1) if rid_match else ""
            title = title_match.group(1).strip().strip('"') if title_match else md_path.stem
            timestamp = ts_match.group(1).strip() if ts_match else ""
            records.append(
                {
                    "record_id": record_id,
                    "record_type": "summary",
                    "timestamp": timestamp,
                    "title": title,
                    "text": text,
                }
            )

    if record_type in ("all", "tool_call"):
        for log_path in sorted(session_dir.glob("tool-calls-*.jsonl"), reverse=True):
            try:
                lines = log_path.read_text(encoding="utf-8", errors="replace").splitlines()
            except OSError:
                continue
            for line in reversed(lines):
                if not line.strip():
                    continue
                try:
                    obj = json.loads(line)
                except json.JSONDecodeError:
                    continue
                if isinstance(obj, dict) and obj.get("record_id"):
                    records.append(obj)

    return records


def search_session_memory(
    query: str = "",
    record_type: str = "all",
    limit: int = 10,
    session_dir: Path | None = None,
) -> dict[str, Any]:
    """Search logged tool calls and Markdown session summaries."""
    if record_type not in ("all", "summary", "tool_call"):
        return {"ok": False, "error": "record_type must be 'all', 'summary', or 'tool_call'."}
    limit = max(1, min(int(limit), 50))
    target_dir = session_dir or get_session_dir()
    tokens = [t.lower() for t in re.findall(r"[A-Za-z0-9_.-]+", query or "") if t]

    hits: list[dict[str, Any]] = []
    for rec in _iter_records(target_dir, record_type=record_type):
        haystack = json.dumps(rec, ensure_ascii=False).lower()
        if tokens and not all(tok in haystack for tok in tokens):
            continue
        item: dict[str, Any] = {
            "record_id": rec.get("record_id", ""),
            "record_type": rec.get("record_type", ""),
            "timestamp": rec.get("timestamp", ""),
        }
        if rec.get("record_type") == "summary":
            item["title"] = rec.get("title", "")
            item["snippet"] = str(rec.get("text", ""))[:300]
        else:
            item["tool"] = rec.get("tool", "")
            item["ok"] = rec.get("ok", True)
            if rec.get("error"):
                item["error"] = rec.get("error")
        hits.append(item)
        if len(hits) >= limit:
            break

    return {
        "ok": True,
        "query": query,
        "record_type": record_type,
        "count": len(hits),
        "has_house_style_profile": load_house_style_profile(target_dir) is not None,
        "results": hits,
    }


def read_session_memory(
    record_id: str,
    session_dir: Path | None = None,
) -> dict[str, Any]:
    """Read a session record by 32-char hex ID, 'house_style', or 'preferences'."""
    clean_id = (record_id or "").strip().lower()
    if clean_id == "house_style":
        profile = load_house_style_profile(session_dir)
        if profile is None:
            return {"ok": False, "error": "No saved house-style profile found. Run profile_project(save_profile=True) first."}
        return {"ok": True, "record_id": "house_style", "record_type": "house_style", "profile": profile}
    if clean_id == "preferences":
        return {"ok": True, "record_id": "preferences", "record_type": "preferences", "preferences": get_user_preferences()}
    if not _HEX_ID_PATTERN.match(clean_id):
        return {"ok": False, "error": "record_id must be a 32-character lowercase hex string, 'house_style', or 'preferences'."}

    target_dir = session_dir or get_session_dir()
    for rec in _iter_records(target_dir, record_type="all"):
        if rec.get("record_id") == clean_id:
            return {"ok": True, "record": rec}
    return {"ok": False, "error": f"Record '{clean_id}' not found."}
