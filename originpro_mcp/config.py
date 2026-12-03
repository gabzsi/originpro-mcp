"""Configuration constants and environment resolution for originpro-mcp."""

from __future__ import annotations

import os
from pathlib import Path

SERVER_VERSION = "0.1.0"

ORIGIN_EXECUTABLE_ENV = "ORIGIN_PRO_EXE"
ORIGIN_TOOL_PROFILE_ENV = "ORIGIN_TOOL_PROFILE"
ORIGIN_KNOWLEDGE_DIR_ENV = "ORIGIN_KNOWLEDGE_DIR"
ORIGIN_SESSION_DIR_ENV = "ORIGIN_SESSION_DIR"
ORIGIN_PREFERENCES_PATH_ENV = "ORIGIN_PREFERENCES_PATH"
ORIGIN_COM_IDLE_DETACH_ENV = "ORIGIN_COM_IDLE_DETACH_SECONDS"

VALID_TOOL_PROFILES = frozenset({"full", "core"})

ORIGIN_EXECUTABLE_NAMES = frozenset({"origin64.exe", "origin.exe"})


def _env_float(name: str, default: float) -> float:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        val = float(raw)
        return val if val > 0 else default
    except ValueError:
        return default


STARTUP_TIMEOUT_SECONDS = 30.0
STARTUP_POLL_SECONDS = 0.35
DEFAULT_COMMAND_TIMEOUT_SECONDS = 25.0
MIN_USER_TIMEOUT_SECONDS = 1.0
MAX_USER_TIMEOUT_SECONDS = 600.0
COMMAND_WORKER_LOCK_WAIT_SECONDS = 1.0
COM_IDLE_DETACH_SECONDS = _env_float(ORIGIN_COM_IDLE_DETACH_ENV, 1.5)

MAX_LABTALK_BYTES = 16_000
MAX_COLUMN_POINTS = 10_000
MAX_IMPORT_FILE_BYTES = 25_000_000
MAX_CAPTURE_IMAGE_BYTES = 20_000_000

PROGRESS_HEARTBEAT_INITIAL_DELAY_SECONDS = 2.0
PROGRESS_HEARTBEAT_INTERVAL_SECONDS = 2.0

PROGRESS_HEARTBEAT_TOOL_NAMES = frozenset(
    {
        "ensure_origin",
        "execute_labtalk",
        "run_xfunction",
        "open_project",
        "save_project",
        "import_delimited_text",
        "import_multiple_files",
        "capture_window",
        "create_graph",
        "linear_fit",
        "nonlinear_fit",
        "send_graphs_to_powerpoint",
    }
)

OPTIONAL_FULL_ONLY_TOOLS = frozenset(
    {
        "search_session_memory",
        "read_session_memory",
        "capture_session",
    }
)


def repo_root() -> Path:
    return Path(__file__).resolve().parent.parent


def get_tool_profile() -> str:
    raw = os.environ.get(ORIGIN_TOOL_PROFILE_ENV, "full").strip().lower()
    return raw if raw in VALID_TOOL_PROFILES else "full"


def find_origin_executable() -> Path | None:
    """Locate Origin64.exe / Origin.exe from env override or standard OriginLab install paths."""
    override = os.environ.get(ORIGIN_EXECUTABLE_ENV, "").strip()
    if override:
        candidate = Path(override)
        if candidate.is_file():
            return candidate
        return candidate

    search_roots = [
        Path(r"C:\Program Files\OriginLab"),
        Path(r"C:\Program Files (x86)\OriginLab"),
    ]
    candidates: list[Path] = []
    for root in search_roots:
        if not root.is_dir():
            continue
        for child in sorted(root.iterdir(), reverse=True):
            if not child.is_dir():
                continue
            for exe_name in ("Origin64.exe", "Origin.exe"):
                exe = child / exe_name
                if exe.is_file():
                    candidates.append(exe)
    return candidates[0] if candidates else None


def get_knowledge_dir() -> Path:
    override = os.environ.get(ORIGIN_KNOWLEDGE_DIR_ENV, "").strip()
    if override:
        return Path(override)
    local_dir = repo_root() / ".local" / "knowledge"
    if (local_dir / "manifest.json").is_file():
        return local_dir
    return repo_root() / "knowledge"


def get_session_dir() -> Path:
    override = os.environ.get(ORIGIN_SESSION_DIR_ENV, "").strip()
    if override:
        return Path(override)
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "originpro-mcp" / "sessions"
    return Path.home() / ".originpro-mcp" / "sessions"


def get_preferences_path() -> Path:
    override = os.environ.get(ORIGIN_PREFERENCES_PATH_ENV, "").strip()
    if override:
        return Path(override)
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / "originpro-mcp" / "preferences.json"
    return Path.home() / ".originpro-mcp" / "preferences.json"
