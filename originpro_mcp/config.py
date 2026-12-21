"""Configuration constants and environment resolution for originpro-mcp."""

from __future__ import annotations

import math
import os
import sys
from pathlib import Path

SERVER_VERSION = "0.1.0"

ORIGIN_EXECUTABLE_ENV = "ORIGIN_PRO_EXE"
ORIGIN_TOOL_PROFILE_ENV = "ORIGIN_TOOL_PROFILE"
ORIGIN_ALLOW_EXECUTE_ENV = "ORIGIN_ALLOW_EXECUTE"
ORIGIN_STRICT_PREFLIGHT_ENV = "ORIGIN_STRICT_PREFLIGHT"
ORIGIN_ALLOWED_DIRS_ENV = "ORIGIN_ALLOWED_DIRS"
ORIGIN_MAX_ROWS_ENV = "ORIGIN_MAX_ROWS"
ORIGIN_MAX_CELLS_ENV = "ORIGIN_MAX_CELLS"
ORIGIN_KNOWLEDGE_DIR_ENV = "ORIGIN_KNOWLEDGE_DIR"
ORIGIN_SESSION_DIR_ENV = "ORIGIN_SESSION_DIR"
ORIGIN_PREFERENCES_PATH_ENV = "ORIGIN_PREFERENCES_PATH"
ORIGIN_COM_IDLE_DETACH_ENV = "ORIGIN_COM_IDLE_DETACH_SECONDS"

VALID_TOOL_PROFILES = frozenset({"read-only", "analyze", "core", "full", "dev"})
_PROFILE_ALIASES = {"readonly": "read-only"}

_cli_profile_override: str | None = None

ORIGIN_EXECUTABLE_NAMES = frozenset({"origin64.exe", "origin.exe"})


def _env_float(name: str, default: float, *, minimum: float = 0.0) -> float:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        val = float(raw)
        if not math.isfinite(val):
            return default
        return val if val >= minimum else default
    except ValueError:
        return default


def _env_int(name: str, default: int, *, minimum: int = 1, maximum: int = 1_000_000) -> int:
    raw = os.environ.get(name, "").strip()
    if not raw:
        return default
    try:
        val = int(raw)
        return max(minimum, min(val, maximum))
    except ValueError:
        return default


def _env_truthy(name: str) -> bool:
    raw = os.environ.get(name, "").strip().lower()
    return raw in {"1", "true", "yes", "on"}


STARTUP_TIMEOUT_SECONDS = 30.0
STARTUP_POLL_SECONDS = 0.35
DEFAULT_COMMAND_TIMEOUT_SECONDS = 25.0
MIN_USER_TIMEOUT_SECONDS = 1.0
MAX_USER_TIMEOUT_SECONDS = 600.0
COMMAND_WORKER_LOCK_WAIT_SECONDS = 1.0
COM_IDLE_DETACH_SECONDS = _env_float(ORIGIN_COM_IDLE_DETACH_ENV, 0.0, minimum=0.0)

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
        "manage_project",
        "import_data",
        "capture_graph",
        "plot_and_style_graph",
        "fit_curve",
        "batch_analyze",
        "export_to_powerpoint",
        "profile_project",
    }
)

# Read-only inspection, diagnostics, preview, profiling, docs, and session read tools (10 tools).
READ_ONLY_TOOLS = frozenset(
    {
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
    }
)

# Safe day-to-day OriginPro workflow additions (11 tools; 21 total in 'analyze').
ANALYZE_EXTRA_TOOLS = frozenset(
    {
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
    }
)

ANALYZE_TOOLS = READ_ONLY_TOOLS | ANALYZE_EXTRA_TOOLS

# Arbitrary script/X-Function execution tool gated by ORIGIN_ALLOW_EXECUTE=1 in 'analyze' (1 tool).
EXECUTE_TOOLS = frozenset({"execute_labtalk"})

# Optional session memory tools hidden only in backward-compat 'core' profile (19 tools).
OPTIONAL_FULL_ONLY_TOOLS = frozenset(
    {
        "search_session_memory",
        "read_session_memory",
        "capture_session",
    }
)

# Tools whose return payloads may contain untrusted strings from OriginPro files/UI.
UNTRUSTED_DATA_TOOLS = frozenset(
    {
        "origin_status",
        "inspect_project",
        "inspect_worksheet",
        "inspect_graph",
        "profile_project",
        "execute_labtalk",
    }
)


def repo_root() -> Path:
    return Path(__file__).resolve().parent.parent


def set_cli_tool_profile(profile: str | None) -> None:
    """Set a CLI ``--profile`` override taking precedence over ORIGIN_TOOL_PROFILE."""
    global _cli_profile_override
    if profile is None:
        _cli_profile_override = None
        return
    norm = profile.strip().lower()
    norm = _PROFILE_ALIASES.get(norm, norm)
    if norm not in VALID_TOOL_PROFILES:
        raise ValueError(
            f"Invalid profile '{profile}'. Expected one of: {', '.join(sorted(VALID_TOOL_PROFILES))}."
        )
    _cli_profile_override = norm


def get_tool_profile() -> str:
    """Return active tool profile (CLI override > ORIGIN_TOOL_PROFILE > 'full').

    An unrecognized non-empty ORIGIN_TOOL_PROFILE value fails closed to 'read-only'.
    """
    if _cli_profile_override is not None:
        return _cli_profile_override
    raw = os.environ.get(ORIGIN_TOOL_PROFILE_ENV, "").strip().lower()
    if not raw:
        return "full"
    raw = _PROFILE_ALIASES.get(raw, raw)
    if raw in VALID_TOOL_PROFILES:
        return raw
    print(
        f"originpro-mcp: unrecognized {ORIGIN_TOOL_PROFILE_ENV} value; failing closed to 'read-only'.",
        file=sys.stderr,
        flush=True,
    )
    return "read-only"


def is_execute_allowed() -> bool:
    """Return True if ORIGIN_ALLOW_EXECUTE opts into execute tools in the 'analyze' profile."""
    return _env_truthy(ORIGIN_ALLOW_EXECUTE_ENV)


def is_tool_enabled(
    tool_name: str,
    *,
    profile: str | None = None,
    allow_execute: bool | None = None,
) -> bool:
    """Check whether ``tool_name`` is permitted under the active tool profile."""
    active_profile = profile if profile is not None else get_tool_profile()
    exec_opt_in = is_execute_allowed() if allow_execute is None else allow_execute

    if active_profile in ("full", "dev"):
        return True
    if active_profile == "core":
        return tool_name not in OPTIONAL_FULL_ONLY_TOOLS
    if active_profile == "read-only":
        return tool_name in READ_ONLY_TOOLS
    if active_profile == "analyze":
        if tool_name in ANALYZE_TOOLS:
            return True
        if exec_opt_in and tool_name in EXECUTE_TOOLS:
            return True
        return False
    # Fail closed on unexpected profile strings
    return tool_name in READ_ONLY_TOOLS


def get_preflight_mode() -> str:
    """Return pre-flight safety mode: 'strict' (default), 'warn', or 'off'."""
    raw = os.environ.get(ORIGIN_STRICT_PREFLIGHT_ENV, "").strip().lower()
    if not raw or raw in {"1", "true", "yes", "on", "strict", "block"}:
        return "strict"
    if raw in {"warn", "warning"}:
        return "warn"
    if raw in {"0", "false", "no", "off", "disable", "disabled"}:
        return "off"
    return "strict"


def get_allowed_dirs() -> list[Path]:
    """Return resolved directories from ORIGIN_ALLOWED_DIRS (split by os.pathsep)."""
    raw = os.environ.get(ORIGIN_ALLOWED_DIRS_ENV, "").strip()
    if not raw:
        return []
    dirs: list[Path] = []
    for part in raw.split(os.pathsep):
        cleaned = part.strip()
        if cleaned:
            dirs.append(Path(cleaned).expanduser().resolve())
    return dirs


def get_max_rows() -> int:
    """Return configured maximum rows returned per column read (ORIGIN_MAX_ROWS)."""
    return _env_int(ORIGIN_MAX_ROWS_ENV, MAX_COLUMN_POINTS, minimum=1, maximum=MAX_COLUMN_POINTS)


def get_max_cells() -> int:
    """Return configured maximum cells returned per read (ORIGIN_MAX_CELLS)."""
    return _env_int(ORIGIN_MAX_CELLS_ENV, MAX_COLUMN_POINTS, minimum=1, maximum=MAX_COLUMN_POINTS)


def find_origin_executable() -> Path | None:
    """Locate Origin64.exe / Origin.exe from env override or standard OriginLab install paths."""
    override = os.environ.get(ORIGIN_EXECUTABLE_ENV, "").strip()
    if override:
        return Path(override)

    if sys.platform != "win32":
        return None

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


def get_bundled_knowledge_dir() -> Path:
    return repo_root() / "knowledge"


def get_knowledge_dir() -> Path:
    override = os.environ.get(ORIGIN_KNOWLEDGE_DIR_ENV, "").strip()
    if override:
        return Path(override)
    local_dir = repo_root() / ".local" / "knowledge"
    if (local_dir / "manifest.json").is_file():
        return local_dir
    return get_bundled_knowledge_dir()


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
