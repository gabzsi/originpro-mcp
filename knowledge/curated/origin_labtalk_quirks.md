# OriginPro and LabTalk Curated Quirks Guide

High-signal traps that frequently cause silent failures, mispositioned elements, or wasted agent retries in OriginPro 2025 automation.

## 1. `legend.x` / `legend.y` vs. `legend.left` / `legend.top`

- `legend.x` and `legend.y` use **data/layer coordinates** (set `legend.attach = 2;` so the legend moves with the axis frame).
- `legend.left` and `legend.top` use **page units** (absolute coordinates on the page, independent of axis scaling).
- Mixing them puts the legend completely off-canvas. Prefer `legend.attach = 2;` with `legend.x` / `legend.y` computed from layer `xlim` / `ylim`, or use `plot_and_style_graph(legend_position=...)`.

## 2. `plotxy ogl:=<new>` vs. `ogl:=[<new>]`

- `plotxy iy:=(1,2) ogl:=<new>;` creates a **new layer inside the active graph** (overlapping axes!).
- `plotxy iy:=(1,2) ogl:=[<new>];` creates a **new graph page**.
- Always include the square brackets `[<new>]` when you want a separate graph window, and read back the created page name (`%H`) and layer count to verify.

## 3. Bar Charts Silently Swap X and Y Axes

- Horizontal **bar charts** (`plot_type="b"`) silently swap the visual X and Y axes compared to vertical **column charts** (`plot_type="c"`).
- When setting `x_from`/`x_to`/`y_from`/`y_to` or axis titles on a bar chart, verify the resulting axis limits and titles via `inspect_graph` and visual inspection with `capture_graph`.

## 4. Line Width `-w` (`points * 500`) vs. `-wp`

- In LabTalk `set` commands, `-w` specifies line width in **points × 500** (for example, `set %C -w 1500;` sets a **3 pt** line, while `set %C -w 3;` makes the line virtually invisible).
- Use `-wp` when passing literal points (`set %C -wp 3;`), or use `dp.set_float("line.width", 3.0)` via `originpro` Python API.

## 5. Pattern Fill `-pfp` Is Invisible Without `-pfc`

- Setting a pattern fill style with `set %C -pfp 1;` renders nothing unless the **pattern fill color** (`-pfc`) is also explicitly set (e.g., `set %C -pfc color(blue);`).
- Always pair `-pfp` and `-pfc` in the same command batch.

## 6. Sticky `expGraph` Per-Graph Export Settings (Origin 2021+)

- OriginPro 2021+ persists the last `expGraph` dialog/script settings **per graph window**. Omitting a parameter (DPI, width, margin, Speed Mode, anti-aliasing, overwrite mode) silently reuses stale settings from a previous export.
- Always pass explicit `type:=`, `overwrite:=replace`, `path:=`, `filename:=`, `tr1.unit:=2`, `tr1.width:=`, `tr2.<fmt>.dots:=`, `tr.Margin:=tight`, `tr.SpeedMode:=`, and `tr.AntiAlias:=` on every `expGraph` call. `capture_graph` does this automatically.

## 7. Master Page Elements Break PowerPoint OLE Embedding

- OriginLab does **not** support embedding a graph as an editable OLE object in PowerPoint if the graph uses **Master Page** elements (`page.usemaster > 0` or non-empty `page.master$`).
- Detect Master Page usage upfront before calling `copy_page("OLE")`, warn clearly, and fall back to a high-DPI PNG (Speed Mode off) via `export_to_powerpoint(master_page_fallback="image")`.

## 8. Speed Mode Export Flags (Preview vs. Publication)

- Large dense datasets slow down graph export dramatically when Speed Mode is off.
- Use **Speed Mode on** (`tr.SpeedMode:=1`, ~120 DPI, ~1000 px, fast 3D anti-aliasing `tr.AntiAlias:=1`) for fast visual self-correction previews.
- Always turn **Speed Mode off** (`tr.SpeedMode:=0`, 300–600 DPI, `tr.AntiAlias:=2`) for publication exports so no points are decimated.

## 9. Report-Free `NLFit.result()` vs. Heavy Report Sheets

- Calling `model.report()` generates full Origin hierarchical report sheets, plots, and tables, adding heavy COM latency and bloating `.opju` projects.
- For automated parameter extraction and batch fitting, compute parameters, standard errors, R², and convergence directly via `NLFit.result()` (`fit_curve(..., create_report=False)` by default). Only set `create_report=True` when the user explicitly wants Origin report sheets.

## 10. Non-Interactive Overwrite Flags (Never `ask`)

- Passing interactive overwrite modes (like `ask`) or exporting into a non-existent directory triggers blocking Win32 modal dialogs that stall COM until timeout.
- Always pre-create parent directories before calling Origin, and pass explicit non-interactive overwrite policies (`replace`, `rename`, or `skip`—never `ask`).

## 11. `originpro` Single-Threaded STA COM Constraints

- OriginExt / COM proxies are apartment-threaded (STA) and bound to the thread that called `pythoncom.CoInitialize()`.
- Route **every** `originpro` and COM call through one dedicated persistent STA worker thread (reusing the warm handle instead of re-attaching per call), serialize calls strictly, and call `op.detach()` cleanly on idle timeout or shutdown.
- Never replay a timed-out mutating command automatically after dispatch—inspect lock-free state with `origin_status(probe_com=False, include_uia=True)` first.
