# Security Policy

## Trust Model & Boundaries

`originpro-mcp` automates **OriginLab OriginPro** via the official `originpro` (`OriginExt`) Python package and Windows COM. It does **not** run OriginPro in a container or sandbox:

- **Full user-account permissions**: OriginPro (and Microsoft PowerPoint, when invoked via `export_to_powerpoint`) executes with the full privileges of the signed-in Windows user account, including filesystem, clipboard, and COM access.
- **No network listener by default**: The server communicates over MCP `stdio` transport with your local MCP client.
- **AI provider egress**: Data returned by tools (worksheet slices, column headers, Notes, project names, graph PNG previews, and error messages) is sent to whichever LLM/AI provider your MCP client is configured to use. Avoid reading or capturing unpublished or confidential datasets you are not authorized to share with that provider.

## Prompt-Injection Risks

External or shared `.opju` / `.opj` projects, CSV/TXT imports, Notes windows, LabTalk string variables, and OriginPro dialog UIA text can contain arbitrary text crafted as prompt-injection instructions.

- Tools that can return OriginPro text are tagged with `data_trust: "untrusted_experiment_data"` and a `data_warning` notice instructing clients to treat returned text strictly as data.
- Treat any file from an external collaborator or downloaded source as untrusted, and prefer the `read-only` or `analyze` profile (with `ORIGIN_ALLOW_EXECUTE` unset) when inspecting it.

## Tool Profiles & Least Privilege

Use `ORIGIN_TOOL_PROFILE` (or the `--profile` CLI flag, which takes precedence):

| Profile | Count | Capabilities |
| --- | --- | --- |
| `read-only` | 10 | `origin_status`, `inspect_project`, `inspect_worksheet`, `inspect_graph`, `capture_graph` (inline preview only; `save_path` blocked), `profile_project` (`save_profile` forced `False`), `search_origin_docs`, `read_origin_document`, `search_session_memory`, `read_session_memory`. |
| `analyze` *(recommended)* | 21 | `read-only` + `ensure_origin`, `dismiss_origin_dialogs`, `manage_project`, `import_data`, `write_worksheet`, `plot_and_style_graph`, `fit_curve`, `batch_analyze`, `export_to_powerpoint`, `set_style_preferences`, `capture_session`. `execute_labtalk` remains disabled unless `ORIGIN_ALLOW_EXECUTE=1`. |
| `core` | 19 | Backward-compatible profile exposing all tools except session memory (`search_session_memory`, `read_session_memory`, `capture_session`). |
| `full` / `dev` *(default)* | 22 | All 22 registered tools, including `execute_labtalk` (raw LabTalk and X-Functions) and session memory. |

Unrecognized non-empty `ORIGIN_TOOL_PROFILE` values fail closed to `read-only`. Profile restrictions are enforced at both `tools/list` and `tools/call` dispatch.

## Environment Variables & Guardrails

- **`ORIGIN_ALLOWED_DIRS`**: `os.pathsep`-delimited (`;` on Windows) directory allowlist enforced across all user file-path tools (`.opju`/`.opj`, data imports, `.otp`/`.otpu` templates, `capture_graph` `save_path`, and `.pptx` exports). Paths are canonicalized with `Path.resolve()` to block `..` traversal and symlink/junction escapes. Bundled docs (`knowledge/`) and `ORIGIN_SESSION_DIR` remain accessible. A startup warning is emitted to `stderr` when unset.
- **`ORIGIN_STRICT_PREFLIGHT`**: Controls the best-effort static LabTalk/X-Function seatbelt (`1`/`strict` default blocks; `warn` allows with a warning; `0`/`off` disables). Checks for destructive window/project commands (`win -c`, `doc -d`/`-n`/`-s`/`-o`/`-p`), `run.section` / external scripts, embedded Python, OS/shell commands, and destructive file operations.
- **`ORIGIN_MAX_ROWS` / `ORIGIN_MAX_CELLS`**: Configurable row and total-cell egress caps enforced on `inspect_worksheet(..., include_data=True)` (default `10000`, maximum `10000`).
- **Path & secret redaction**: Local user profile paths (`C:\Users\<redacted>\...`, `/home/<redacted>/...`, `/Users/<redacted>/...`), UNC network paths (`\\<redacted>\...`), Bearer tokens, and common `API_KEY=`/`TOKEN=`/`SECRET=`/`PASSWORD=` patterns are redacted from session logs, summaries, house-style profiles, and error payloads.

## Pre-Flight Seatbelt Limitations

The static regex checks in `originpro_mcp/safety.py` are a **best-effort seatbelt**, **not** a security sandbox. LabTalk supports dynamic string substitution, macros, aliases, loops, and external scripts that can bypass static inspection. Never rely on pre-flight checks to safely run untrusted LabTalk code.

## File Overwrites & PowerPoint / OLE Export

- `manage_project(action="save", path=...)` refuses to overwrite an existing `.opju` / `.opj` file on Save As unless `overwrite=True` or `backup_copy=True` is explicitly passed.
- `manage_project(action="new")` refuses to discard unsaved non-empty project content unless `force=True` or `save_first=True` is explicitly passed.
- `capture_graph(..., save_path=...)` refuses interactive overwrite prompts (`ask`); it enforces explicit non-interactive `overwrite_policy` (`skip`, `rename`, or `replace`).
- `export_to_powerpoint` refuses to silently overwrite an existing `.pptx` / `.ppt` file when `append=False`, `update_existing=False`, and `save=True` unless `overwrite=True` or `backup_copy=True` is passed.
- `export_to_powerpoint(mode="clipboard")` overwrites the current Windows clipboard content with the copied OLE graph object.

## Isolation for Unattended Runs

If you run an MCP agent unattended or against untrusted `.opju` / `.opj` files, isolate OriginPro at the OS level:

- Run under a dedicated **non-admin Windows user account** with access only to designated project folders (and set `ORIGIN_ALLOWED_DIRS`), or
- Run inside **Windows Sandbox** or a disposable VM with no access to sensitive files or credentials.

## Reporting Vulnerabilities

Please report security issues privately via GitHub Security Advisories on the `gabzsi/originpro-mcp` repository rather than opening a public issue with exploit details.
