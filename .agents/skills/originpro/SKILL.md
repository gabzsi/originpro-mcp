---
name: originpro
description: >-
  Automate, inspect, plot, fit, and execute LabTalk/X-Functions in OriginPro
  2025 through the originpro MCP server. Use for Origin startup, project
  inspection, worksheet data, graphing, fitting, visual verification, and
  modal dialog recovery.
---

# OriginPro MCP

Use this skill whenever a task involves OriginPro 2025. Route all Origin operations through the connected `originpro` MCP server rather than launching OriginPro directly from a shell.

## Recommended Workflow

Follow this sequence for reliable automation:

1. **`origin_status`** — Non-intrusive check of server configuration, running Origin processes, and connection state. Never launches OriginPro.
2. **`ensure_origin`** — Attach to a running OriginPro instance or launch `Origin64.exe` without stealing focus.
3. **`inspect_project`** — Single-shot read-only overview of the active Project Explorer folder, workbooks/sheets, graphs, notes, and open windows.
4. **Origin-First Data, Plot & Fit**:
   - **Always import raw data directly into OriginPro first** (`import_multiple_files` for batch files with optional baseline subtraction, or `import_delimited_text` / `set_column_data`), then inspect, transform, plot, and fit inside OriginPro rather than analyzing with external Python scripts.
   - **Data**: `list_workbooks`, `manage_sheet`, `list_matrices`, `list_columns`, `get_column_data`, `set_column_data`, `import_delimited_text`, `import_multiple_files`
   - **Plot & Preferences**: `create_graph` (applies user-preference styling and `palette` colors when `apply_default_style=True`), `set_graph_axes`, `inspect_graph`, `get_user_preferences`, `set_user_preferences`
   - **Fit & Analysis**: `linear_fit`, `nonlinear_fit`, `run_xfunction`, `execute_labtalk`, `read_variable`
5. **Visual Verification & PowerPoint OLE Export**:
   - **`capture_window`** — Capture a PNG image of a graph window to visually verify plots, labels, and layout.
   - **`copy_graph_ole`** — Copy an active or named graph to the Windows clipboard as an editable OLE object.
   - **`send_graphs_to_powerpoint`** — Export selected or all project graphs (up to 30) as editable OLE objects into Microsoft PowerPoint slides.

## Knowledge & Session Memory

- Use `list_origin_guides`, `search_origin_knowledge` (curated `guides`), `query_origin_help` (reference `manuals` when populated via `scripts/update_knowledge.py`), and `read_origin_document` before guessing unfamiliar LabTalk or X-Function syntax.
- In the `full` tool profile, tool calls are logged automatically to JSONL. Use `search_session_memory`, `read_session_memory`, and `capture_session` to reuse or record nontrivial workflows and workarounds.

## Dialog Recovery & Timeouts

- OriginPro operations run on a serialized COM worker thread. If a LabTalk command or X-Function opens a modal dialog, the worker can block until the dialog is closed.
- Use **`get_origin_state`** and **`get_origin_dialogs(include_uia=True)`** to diagnose hung or timed-out calls—both are lock-free Win32 checks that work even while COM is blocked.
- Use **`dismiss_origin_dialogs`** to safely close blocking dialogs. It only clicks `Cancel` / `Close` (or `OK` if `allow_ok=True`) or posts `WM_CLOSE`; it never clicks `Save`, `Yes`, `Delete`, `Overwrite`, or `Quit`.
- After a timeout, always inspect `get_origin_state` and `get_origin_dialogs` before retrying a mutating call.

## LabTalk & Worksheet Tips

- **Active window & ranges**: `%H` holds the active window short name; `%X` / `%G` hold active book/graph names. Reference columns with range notation such as `[Book1]Sheet1!Col(B)` or `[Book1]1!2`.
- **Reading variables**: Prefer `read_variable` over `execute_labtalk("type ...")` when you need numeric or string LabTalk variables returned cleanly.
- **Iterating windows**: Use `doc -e W { ... }` (workbooks) or `doc -e P { ... }` (graphs) in LabTalk when batching across pages.
- **Non-destructive habits**: Write derived results into new columns or sheets rather than overwriting raw imported data, and check `inspect_graph` + `capture_window` after plotting.

## Memory-Efficient Imports & Data Types

- **Shared X for spectral/time-series**: `import_multiple_files(..., shared_x=True)` (default) stores the X column once and appends only Y columns, avoiding duplicate X arrays.
- **`dtype="float"` vs `"double"`**: Pass `dtype="float"` to set imported numeric Y columns to 32-bit single-precision (`wks.colN.numerictype = 2`), halving worksheet RAM for large spectral or time-series datasets; keep `"double"` (default) when full 64-bit precision is needed.
- **`keep_dc=False` vs `True`**: Keep `keep_dc=False` (default) to release Data Connector overhead from RAM after import; set `keep_dc=True` when linking very large external files without bloating the `.opju` project.
- **Natural numeric sorting**: Use `folder="...", pattern="*.txt"` in `import_multiple_files` to discover and sort files naturally (`spiro3_2uL` before `spiro3_10uL` before `spiro3_100uL`).
- **Avoid stray workbooks with `impASC`**: Prefer `import_multiple_files` / `import_delimited_text`; if calling `impASC` directly in LabTalk, pass `options.ImpMode:=0 options.Names.FNameToBk:=0 options.Names.FNameToSht:=0` so OriginPro imports into the active sheet instead of spawning extra books.
