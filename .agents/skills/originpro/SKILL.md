---
name: originpro
description: >-
  Automate, inspect, plot, fit, and execute LabTalk/X-Functions in OriginPro
  2025 through the originpro MCP server. Use for Origin startup, project
  inspection, worksheet data, batched graphing, report-free fitting, fast PNG
  verification, PowerPoint/OLE export, house-style profiling, and modal dialog
  recovery.
---

# OriginPro MCP (22-Tool Surface)

Route all OriginPro operations through the connected `originpro` MCP server rather than launching OriginPro from a shell.

## Recommended Low-Latency Workflow

1. **`origin_status`** — Non-launching status check. Pass `probe_com=False, include_uia=True` for lock-free process and dialog inspection when a call times out.
2. **`ensure_origin`** — Attach to a running OriginPro instance or launch `Origin64.exe` without stealing focus.
3. **`inspect_project`** / **`profile_project`** — Inspect Project Explorer hierarchy, or profile lab styling/naming/fit patterns (`save_profile=True` saves a redacted house-style profile locally).
4. **Origin-First Data, Plot & Fit**:
   - **Data**: `import_data` (single or batch files with optional baseline subtraction), `inspect_worksheet` (metadata + capped bulk reads, `mode='sheet'|'books'|'matrices'|'notes'`), `write_worksheet` (bulk whole-column vectors, add/rename sheets, write Notes).
   - **Plot & Style (1 call)**: `plot_and_style_graph` creates or restyles a graph in one batched COM/LabTalk transaction ending in a single `doc -uw;` redraw, with presets (`acs_single`, `acs_double`, `nature_single`, `nature_double`, `house_style`) and axis verification readback.
   - **Fit (report-free default)**: `fit_curve` runs `LinearFit` or `NLFit.result()` without generating heavy report sheets unless `create_report=True`.
   - **Batch**: `batch_analyze` imports, optionally fits (report-free), and plots multiple files or XY pairs in one call.
5. **Fast Visual Self-Correction & PowerPoint/OLE**:
   - **`capture_graph`** — Fast preview PNG defaults (`120 DPI`, `1000 px`, Speed Mode on, fast 3D AA); switch to `mode='publication'` (`300–600 DPI`, Speed Mode off) for final exports.
   - **`export_to_powerpoint`** — Export editable OLE slides (`mode='deck'`) or clipboard OLE (`mode='clipboard'`), supporting `update_existing=True`, `slide_index`, `position`, upfront Master Page detection + PNG fallback, and COM cleanup.
6. **Docs, Quirks & Session Memory**:
   - **`search_origin_docs`** (pass `collection='quirks'` for the 11 high-signal LabTalk/Origin traps) and **`read_origin_document`**.
   - **`search_session_memory`**, **`read_session_memory`** (accepts hex ID, `'house_style'`, or `'preferences'`), and **`capture_session`**.
   - **`execute_labtalk`** (raw LabTalk or `xfunction`+`args`+`flags`, sentinel completion check, pre-flight seatbelt; gated in `analyze` unless `ORIGIN_ALLOW_EXECUTE=1`).
7. **Dialog Recovery**:
   - Always check `origin_status(probe_com=False, include_uia=True)` after a timeout before calling **`dismiss_origin_dialogs`** (never clicks Save/Yes/Delete).
