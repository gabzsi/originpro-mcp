# Security Policy

## Trust Model & Boundaries

`originpro-mcp` automates **OriginLab OriginPro** via the official `originpro` (`OriginExt`) Python package and Windows COM. It does **not** run OriginPro in a container or sandbox:

- **Full user-account permissions**: OriginPro (and Microsoft PowerPoint, when invoked via `send_graphs_to_powerpoint`) executes with the full privileges of the signed-in Windows user account, including filesystem, clipboard, and COM access.
- **No network listener by default**: The server communicates over MCP `stdio` transport with your local MCP client.
- **AI provider egress**: Data returned by tools (worksheet slices, column headers, Notes, project names, graph PNGs, and error messages) is sent to whichever LLM/AI provider your MCP client is configured to use. Avoid reading unpublished or confidential datasets you are not authorized to share with that provider.

## Prompt-Injection Risks

External or shared `.opju` / `.opj` projects, CSV/TXT imports, Notes windows, LabTalk string variables, and OriginPro dialog UIA text can contain arbitrary text crafted as prompt-injection instructions.

- Tools that can return OriginPro text are tagged with `data_trust: "untrusted_experiment_data"` and a `data_warning` notice instructing clients to treat returned text strictly as data.
- Treat any file from an external collaborator or downloaded source as untrusted, and prefer the `read-only` or `analyze` profile (with `ORIGIN_ALLOW_EXECUTE` unset) when inspecting it.

## Tool Profiles & Least Privilege

Use `ORIGIN_TOOL_PROFILE` (or the `--profile` CLI flag, which takes precedence):

| Profile | Capabilities |
| --- | --- |
| `read-only` | Inspection, status, lock-free dialog listing, PNG capture, docs search, and reading preferences only (20 tools). |
| `analyze` *(recommended)* | `read-only` + startup, project open/save, data import, column writes, plotting, fitting, sheet/note management, safe dialog dismissal, PowerPoint/OLE export, and preferences updates (36 tools). `execute_labtalk` and `run_xfunction` remain disabled unless `ORIGIN_ALLOW_EXECUTE=1`. |
| `core` | Backward-compatible profile with all tools except session memory (38 tools). |
| `full` / `dev` *(current default)* | All 41 registered tools, including `execute_labtalk`, `run_xfunction`, and session memory. |

Unrecognized non-empty `ORIGIN_TOOL_PROFILE` values fail closed to `read-only`. Profile restrictions are enforced at both `tools/list` and `tools/call` dispatch.

## Environment Variables & Guardrails

- **`ORIGIN_ALLOWED_DIRS`**: `os.pathsep`-delimited (`;` on Windows) list of allowed directories enforced across project open/save, data import, and PowerPoint export tools. Paths are canonicalized with `Path.resolve()` to block `..` traversal and symlink/junction escapes. Bundled documentation (`knowledge/`) remains readable independently.
- **`ORIGIN_STRICT_PREFLIGHT`**: Controls the best-effort static LabTalk/X-Function seatbelt (`1`/`strict` default blocks; `warn` allows with a warning; `0`/`off` disables). Checks for destructive window/project commands (`win -c`, `doc -d`/`-n`/`-s`/`-o`/`-p`), `run.section` / external scripts, embedded Python, OS/shell commands, and destructive file operations.
- **`ORIGIN_MAX_ROWS` / `ORIGIN_MAX_CELLS`**: Configurable row/cell egress caps on `get_column_data` (default `10000`, maximum `10000`).
- **Path redaction**: Local user profile paths (`C:\Users\<name>\...`, `/home/<name>/...`, `/Users/<name>/...`) and Bearer tokens are redacted from logs and error payloads.

## Pre-Flight Seatbelt Limitations

The static regex checks in `originpro_mcp/safety.py` are a **best-effort seatbelt**, **not** a security sandbox. LabTalk supports dynamic string substitution, macros, aliases, loops, and external scripts that can bypass static inspection. Never rely on pre-flight checks to safely run untrusted LabTalk code.

## File Overwrites & PowerPoint / OLE Export

- `save_project` refuses to overwrite an existing `.opju` / `.opj` file on Save As unless `overwrite=True` is explicitly passed (saving the currently open project in place with `path=""` writes directly to that active file).
- `send_graphs_to_powerpoint` refuses to silently overwrite an existing `.pptx` / `.ppt` file when `append=False` and `save=True` unless `overwrite=True` is passed. When `append=True`, it opens the existing deck and appends slides.
- `copy_graph_ole` overwrites the current Windows clipboard content with the copied OLE graph object.

## Isolation for Unattended Runs

If you run an MCP agent unattended or against untrusted `.opju` / `.opj` files, isolate OriginPro at the OS level:

- Run under a dedicated **non-admin Windows user account** with access only to designated project folders (and set `ORIGIN_ALLOWED_DIRS`), or
- Run inside **Windows Sandbox** or a disposable VM with no access to sensitive files or credentials.

## Reporting Vulnerabilities

Please report security issues privately via GitHub Security Advisories on the `gabzsi/originpro-mcp` repository rather than opening a public issue with exploit details.
