# originpro-mcp

Fast, token-efficient, research-safe Windows MCP (Model Context Protocol) server for **OriginLab OriginPro** automation via the official `originpro` (`OriginExt`) Python package and COM — with **zero Origin Start/Stop bridge app required**.

## Highlights

- **Zero bridge app required**: Connects directly to OriginPro via official `originpro` + COM on a single persistent STA worker thread (`pythoncom.CoInitialize()` / `CoUninitialize()`), detaching immediately after every tool call by default so OriginPro can always be closed manually (opt into a keepalive window via `ORIGIN_COM_IDLE_DETACH_SECONDS`).
- **Low-latency batched workflows**: Bulk file import (`from_file`) and whole-column vector transfers (`from_list` / `to_list`), single-transaction batched graph styling ending in one `doc -uw;` redraw, report-free `NLFit.result()` fitting by default, and a single-call `batch_analyze` helper returning compact summary tables.
- **Verification-first readback & 3-layer error detection**: Mutating LabTalk calls use COM `Execute()` status + a completion sentinel (Layer A), a fast `<50 ms` Win32 non-modal toast scanner for OriginPro's auto-dismissing pink banners (Layer B), and Messages Log diffing + `type.redirection` scratch Notes capture (Layer C), surfacing `origin_errors` and `toast_detected` and failing closed (`verified: false`) on any error. Graph styling verifies axis limits/scales/titles and legend frame/quadrant; `manage_project(action="new")` refuses to discard unsaved non-empty content unless `force=True` or `save_first=True`; saved `.opju`, image, and `.pptx` outputs are verified non-empty.
- **Fast visual self-correction loop**: `capture_graph` renders graphs or layout windows using fast preview defaults (`120 DPI`, `1000 px`, Speed Mode on) to minimize latency and vision token cost, and supports explicit non-sticky `expGraph` publication exports (`300–600 DPI`, Speed Mode off, `png`/`pdf`/`svg`/`tif`/`eps`), emitting `tr.OpenGLGraph.AntiAlias` **only** on 3D OpenGL graphs (omitting it on 2D graphs).
- **Editable PowerPoint / OLE round-trip**: `export_to_powerpoint` defaults to headless mode (`visible=False`, `keep_open=False`), creates new decks, inserts at a target slide index/position, refreshes tagged slides and their titles in place (`update_existing=True`, `slide_title`, `update_titles=True`), refuses silent overwrites (supporting `backup_copy=True`), detects graphs with **Master Page** elements upfront (falling back to high-DPI PNG instead of crashing), verifies non-empty `.pptx` output, and quits only PowerPoint instances it launched (leaving pre-existing user `POWERPNT.EXE` windows open).
- **Intelligence layer**: `profile_project` summarizes `.opju`/`.opj` conventions and saves a redacted lab house-style profile locally; `capture_session` / `search_session_memory` / `read_session_memory` persist redacted JSONL logs and Markdown notes; `search_origin_docs` queries an in-memory cached index over bundled guides (always merged alongside any `.local/knowledge/` corpus), optional local manuals, and a curated **12-trap Origin/LabTalk quirks guide**.
- **Lean 22-tool surface & headless CI ready**: Windows-only modules (`originpro`, `pywin32`, `win32com`, `pythoncom`, `ctypes.WINFUNCTYPE`) are imported lazily so `initialize` and `tools/list` run cleanly on Linux or without OriginPro installed.

## Compatibility

- **Directly verified on**: Windows with **OriginPro 2025** and Python 3.10–3.14 (offline CI runs on both `windows-latest` and `ubuntu-latest` for Python 3.10 and 3.12).
- **Expected compatibility**: Newer OriginPro releases supporting the official `originpro` (`OriginExt`) package and COM automation are expected to work, though only **OriginPro 2025** has been directly tested here.
- **Microsoft PowerPoint**: Optional; required only for `export_to_powerpoint(mode="deck")` on Windows.
- **Python & MCP SDK**: Python 3.10+, pinned to `mcp>=1.30.0,<2` (staying on the security-patched 1.x line covering `CVE-2026-116684`, `CVE-2026-115563` / `GHSA-qx49-fqc8-xw99`, `CVE-2026-116685`, `CVE-2026-116686`, and `CVE-2026-109527` / `GHSA-fmmv-w9g8-j3gc` rather than silently adopting breaking `mcp>=2` protocol changes). `originpro>=1.1` and `pywin32>=308` use `; sys_platform == 'win32'`.

## Quickstart (Windows)

```powershell
.\setup.ps1
```

This creates `.venv`, installs `originpro-mcp` in editable mode (`pip install -e .`), optionally builds local reference manuals in `.local/knowledge/` (pass `-SkipKnowledge` to skip), and generates ready-to-copy MCP snippets recommending `ORIGIN_TOOL_PROFILE=analyze`:

- `.local/mcp-config.example.json`
- `.local/mcp-config.codex.toml`

Or run directly via `uvx` (without publishing to PyPI):

```powershell
uvx --from git+https://github.com/gabzsi/originpro-mcp originpro-mcp-server --profile analyze
```

## Security & Tool Profiles

See [SECURITY.md](SECURITY.md) for the full trust model, prompt-injection framing, AI provider egress notes, pre-flight seatbelt limitations, overwrite rules, and OS-level isolation guidance.

The server defaults to `full` for backward compatibility, **but `analyze` or `read-only` is recommended for everyday use**:

| Profile | Tools | Description |
| --- | --- | --- |
| `read-only` | 10 | Inspection, lock-free diagnostics, inline PNG previews (`save_path` blocked), read-only `profile_project`, cached docs/quirks, and session memory reads. |
| `analyze` *(recommended)* | 21 | `read-only` + startup, safe dialog dismissal, project open/save, data import, bulk column/sheet/note writes, batched plotting/styling, report-free fitting, `batch_analyze`, PowerPoint/OLE export, style prefs, and session capture. `execute_labtalk` stays disabled unless `ORIGIN_ALLOW_EXECUTE=1`. |
| `core` | 19 | Backward-compatible profile hiding session memory tools. |
| `full` / `dev` *(default)* | 22 | All 22 tools, including `execute_labtalk` (raw LabTalk and X-Functions). |

Override on the CLI with `--profile <name>` (takes precedence over `ORIGIN_TOOL_PROFILE`). Unrecognized `ORIGIN_TOOL_PROFILE` values fail closed to `read-only`. Restrictions are enforced at both `tools/list` and `tools/call`.

## Tool Reference (22 tools)

- **Status, Startup, Dialogs & Project**: `origin_status` (`read-only`), `ensure_origin`, `dismiss_origin_dialogs`, `manage_project` (`open`/`save`/`new`)
- **Inspection & Data**: `inspect_project` (`read-only`), `inspect_worksheet` (`read-only`), `import_data`, `write_worksheet`
- **Graphing, Preview, Fitting & Batch**: `inspect_graph` (`read-only`), `plot_and_style_graph`, `capture_graph` (`read-only` inline preview), `fit_curve`, `batch_analyze`
- **PowerPoint / OLE**: `export_to_powerpoint`
- **House Style & Preferences**: `profile_project` (`read-only` when `save_profile=False`), `set_style_preferences`
- **Cached Docs & Curated Quirks**: `search_origin_docs` (`read-only`), `read_origin_document` (`read-only`)
- **Session Memory**: `search_session_memory` (`read-only`), `read_session_memory` (`read-only`), `capture_session`
- **Gated Raw Execution**: `execute_labtalk` (`full`/`dev`, or `analyze` with `ORIGIN_ALLOW_EXECUTE=1`)

## Key Environment Variables

| Variable | Default | Description |
| --- | --- | --- |
| `ORIGIN_PRO_EXE` | Auto-detected | Explicit path to `Origin64.exe` or `Origin.exe`. |
| `ORIGIN_TOOL_PROFILE` | `full` | `read-only`, `analyze` (recommended), `core`, `full`, or `dev`. Overridden by `--profile`. |
| `ORIGIN_ALLOW_EXECUTE` | unset (`0`) | Set to `1` to enable `execute_labtalk` inside `analyze`. |
| `ORIGIN_STRICT_PREFLIGHT` | `1` (`strict`) | Best-effort static seatbelt for LabTalk/X-Functions (`1`/`strict`, `warn`, or `0`/`off`). Not a sandbox. |
| `ORIGIN_ALLOWED_DIRS` | unset | Semicolon-separated (`os.pathsep`) directory allowlist enforced on all user file-path tools. Emits stderr warning if unset. |
| `ORIGIN_MAX_ROWS` / `ORIGIN_MAX_CELLS` | `10000` | Row and total-cell caps for `inspect_worksheet(..., include_data=True)`. |
| `ORIGIN_COM_IDLE_DETACH_SECONDS` | `0` | Detach the OriginPro COM handle immediately after each tool call (`0`); set `> 0` to opt into a keepalive window. |
| `ORIGIN_KNOWLEDGE_DIR` | `.local/knowledge` or `knowledge/` | Override Markdown docs directory. |
| `ORIGIN_SESSION_DIR` | `%LOCALAPPDATA%\originpro-mcp\sessions` | Override directory for JSONL logs, session summaries, and `house_style.json`. |
| `ORIGIN_PREFERENCES_PATH` | `%LOCALAPPDATA%\originpro-mcp\preferences.json` | Override path for persistent figure defaults and palettes. |

## Running Tests

```powershell
.\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
```

## License

MIT — see [LICENSE](LICENSE).
