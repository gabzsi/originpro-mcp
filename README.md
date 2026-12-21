# originpro-mcp

Windows MCP (Model Context Protocol) server for **OriginLab OriginPro** automation via the official `originpro` (`OriginExt`) Python package and COM.

## What Makes It Different

- **Editable PowerPoint / OLE graph export**: `copy_graph_ole` copies graphs to the clipboard as editable OLE objects, and `send_graphs_to_powerpoint` builds slides with up to 30 centered, aspect-ratio-preserved OLE Origin graphs directly in Microsoft PowerPoint (double-click in PowerPoint to edit inside OriginPro).
- **No Origin Start/Stop bridge app required**: Connects directly to OriginPro via official `originpro` + COM on a dedicated serialized STA thread — no separate launcher/bridge utility or manual Origin plugin server to keep running.

## Features

- **Safe COM serialization**: Dedicated worker thread with `pythoncom.CoInitialize()` / `CoUninitialize()`, bounded timeouts, idle COM auto-detach, and an unknown-outcome lock hold so mutating calls never overlap.
- **Non-intrusive startup**: `origin_status` never launches OriginPro; `ensure_origin` attaches to a running instance or launches `Origin64.exe` without stealing focus.
- **Lock-free dialog diagnostics**: `get_origin_state` and `get_origin_dialogs` inspect Origin processes and modal dialogs via Win32 without acquiring COM or worker locks. `dismiss_origin_dialogs` only clicks `Cancel`/`Close` (or `OK` if requested) or posts `WM_CLOSE`—never `Save`, `Yes`, or `Delete`.
- **Progress heartbeats**: Long-running tools emit 2-second MCP progress notifications when a `progressToken` is supplied.
- **Bundled Markdown knowledge**: Deterministic SHA-256 verified heading-aware search and bounded document reader, plus `scripts/update_knowledge.py` to refresh local OriginPro reference manuals into `.local/knowledge/`.
- **Session memory**: Bounded, sanitized JSONL tool-call logging and explicit Markdown session summaries.
- **Linux/headless introspection ready**: Windows-only modules (`originpro`, `pywin32`, `win32com`, `pythoncom`, `ctypes.WINFUNCTYPE`) are imported lazily so `initialize` and `tools/list` work cleanly on non-Windows hosts or without OriginPro installed.

## Compatibility

- **Tested on**: Windows with **OriginPro 2025** and Python 3.10–3.12 (unit tests run on both `windows-latest` and `ubuntu-latest` in CI).
- **Expected compatibility**: Newer OriginPro releases supporting the official `originpro` (`OriginExt`) package and COM automation are expected to work, though only **OriginPro 2025** has been directly tested here.
- **Microsoft PowerPoint**: Optional; required only for `send_graphs_to_powerpoint` on Windows.
- **Python**: 3.10+ (`mcp>=1.30.0,<2`; `originpro>=1.1` and `pywin32>=308` are guarded with `; sys_platform == 'win32'`).

## Security & Profiles

See [SECURITY.md](SECURITY.md) for the full trust model, prompt-injection notes, pre-flight seatbelt limitations, PowerPoint/OLE overwrite behavior, and OS-level isolation guidance.

The server defaults to `full` for backward compatibility, **but `analyze` or `read-only` is recommended for daily use**:

- `read-only`: Inspection, status, dialog listing, PNG capture, docs search, and preferences read only (20 tools).
- `analyze` *(recommended)*: `read-only` + startup, project open/save, data import, column writes, plotting, fitting, sheet/note management, safe dialog dismissal, PowerPoint/OLE export, and preferences updates (36 tools). Arbitrary `execute_labtalk` and `run_xfunction` stay disabled unless `ORIGIN_ALLOW_EXECUTE=1`.
- `core`: Backward-compatible profile hiding session memory tools (38 tools).
- `full` / `dev`: All 41 registered tools (default when `ORIGIN_TOOL_PROFILE` is unset).

Override the profile on the command line with `--profile <name>` (takes precedence over `ORIGIN_TOOL_PROFILE`). Profile limits are enforced at both `tools/list` and `tools/call`. Unrecognized `ORIGIN_TOOL_PROFILE` values fail closed to `read-only`.

## Setup (Windows)

Run the setup script from PowerShell:

```powershell
.\setup.ps1
```

This creates `.venv`, installs `originpro-mcp` in editable mode (`pip install -e .`), builds the local knowledge corpus in `.local/knowledge/` (pass `-SkipKnowledge` to skip), and generates `.local/mcp-config.example.json` and `.local/mcp-config.codex.toml`.

To install into your system Python instead (or specify a custom Python executable):

```powershell
.\setup.ps1 -UseSystemPython
# or
.\setup.ps1 -PythonExe "C:\Path\To\python.exe"
```

## MCP Client Configuration

Add the following to your MCP client configuration (recommended `analyze` profile with directory scoping):

```json
{
  "mcpServers": {
    "originpro": {
      "command": "C:\\Users\\<you>\\Desktop\\originpro-mcp\\.venv\\Scripts\\python.exe",
      "args": ["-B", "-m", "originpro_mcp", "--profile", "analyze"],
      "env": {
        "ORIGIN_ALLOWED_DIRS": "C:\\Users\\<you>\\Documents\\OriginData",
        "ORIGIN_STRICT_PREFLIGHT": "1"
      }
    }
  }
}
```

Or run via the installed console script: `originpro-mcp --profile analyze`.

## Environment Variables

| Variable | Default | Description |
| --- | --- | --- |
| `ORIGIN_PRO_EXE` | Auto-detected under `C:\Program Files\OriginLab` | Explicit path to `Origin64.exe` or `Origin.exe`. |
| `ORIGIN_TOOL_PROFILE` | `full` | `read-only`, `analyze` (recommended), `core`, `full`, or `dev`. Unrecognized values fail closed to `read-only`. Overridden by `--profile`. |
| `ORIGIN_ALLOW_EXECUTE` | unset (`0`) | Set to `1` to enable `execute_labtalk` and `run_xfunction` inside the `analyze` profile. |
| `ORIGIN_STRICT_PREFLIGHT` | `1` (`strict`) | Best-effort static seatbelt for LabTalk/X-Function calls: `1`/`strict` blocks, `warn` allows with warning, `0`/`off` disables. Not a sandbox. |
| `ORIGIN_ALLOWED_DIRS` | unset | `os.pathsep`-delimited (`;` on Windows) directory allowlist enforced across project open/save, data import, and PowerPoint export. Bundled docs remain readable. |
| `ORIGIN_MAX_ROWS` | `10000` | Maximum rows returned per `get_column_data` read (1 to 10,000). |
| `ORIGIN_MAX_CELLS` | `10000` | Maximum cells returned per `get_column_data` read (1 to 10,000). |
| `ORIGIN_KNOWLEDGE_DIR` | `.local/knowledge` (if `manifest.json` exists) or `knowledge/` | Override directory for Markdown knowledge documents and `manifest.json`. |
| `ORIGIN_SESSION_DIR` | `%LOCALAPPDATA%\originpro-mcp\sessions` | Override directory for JSONL tool-call logs and Markdown session summaries. |
| `ORIGIN_PREFERENCES_PATH` | `%LOCALAPPDATA%\originpro-mcp\preferences.json` | Override path for persistent figure defaults and publication color palettes. |
| `ORIGIN_COM_IDLE_DETACH_SECONDS` | `1.5` | Seconds of inactivity before detaching COM proxy so OriginPro can close cleanly. |

## Tool Overview (41 tools in `full`/`dev`, 38 in `core`, 36 in `analyze`, 20 in `read-only`)

- **Inspection & Status (`read-only`)**: `origin_status`, `inspect_project`, `list_workbooks`, `list_columns`, `get_column_data`, `read_variable`, `list_windows`, `capture_window`, `get_system_information`, `inspect_graph`, `list_matrices`, `list_notes`, `read_note`, `get_origin_state`, `get_origin_dialogs` (`include_uia=True`), `get_user_preferences`
- **Knowledge (`read-only`)**: `search_origin_knowledge`, `query_origin_help`, `read_origin_document`, `list_origin_guides`
- **Analysis & Export (`analyze` adds)**: `ensure_origin`, `open_project`, `save_project`, `import_delimited_text`, `import_multiple_files`, `set_column_data`, `create_graph`, `set_graph_axes`, `linear_fit`, `nonlinear_fit`, `manage_sheet`, `write_note`, `dismiss_origin_dialogs`, `copy_graph_ole`, `send_graphs_to_powerpoint`, `set_user_preferences`
- **Script Execution (`core`/`full`/`dev`, or `analyze` with `ORIGIN_ALLOW_EXECUTE=1`)**: `execute_labtalk`, `run_xfunction`
- **Session Memory (`full`/`dev`)**: `search_session_memory`, `read_session_memory`, `capture_session`

## Refreshing Local Knowledge Manuals

Run `scripts/update_knowledge.py` to populate or update `.local/knowledge/` with OriginPro reference manuals (queried via `query_origin_help`):

```powershell
.\.venv\Scripts\python.exe scripts\update_knowledge.py
```

## Running Tests

Run the offline unit test suite (uses mocks for COM/OriginPro so it runs without OriginPro open and on Linux):

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
```

## License

MIT — see [LICENSE](LICENSE).
