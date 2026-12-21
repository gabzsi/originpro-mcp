"""PowerPoint OLE graph export via OriginPro COM + PowerPoint COM.

Capabilities:
- Create new .pptx or insert/append into an existing deck at a specified slide index/position.
- Safe update/refresh of previously exported slides matched by shape Tag / AlternativeText.
- Upfront Master Page detection (OriginLab does not support OLE embedding for graphs with
  Master Page elements) with clean high-DPI PNG fallback, skip, or error modes.
- Refuses silent overwrites unless overwrite=True, append=True, update_existing=True, or
  backup_copy=True.
- Verifies saved .pptx exists and is non-empty, and deterministically releases PowerPoint COM
  references so orphaned POWERPNT.EXE processes are never left running.
"""

from __future__ import annotations

import gc
import re
import shutil
import sys
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from . import bridge, dialogs
from .safety import redact_paths, validate_path_in_allowed_dirs

MAX_POWERPOINT_GRAPHS = 30
PP_LAYOUT_TITLE_ONLY = 11
PP_LAYOUT_BLANK = 12
_POWERPOINT_EXECUTABLE_NAMES = frozenset({"powerpnt.exe"})
_TAG_KEY_GRAPH = "originpro_mcp_graph"
_ALT_PREFIX = "originpro-mcp:graph="
_PASTE_MAX_ATTEMPTS = 5
_PASTE_RETRY_DELAY_SECONDS = 0.15


def _repair_gen_py_cache(exc: Exception) -> None:
    """Remove broken/incomplete win32com.gen_py typelib directories and reset gencache."""
    try:
        import win32com.client.gencache as gencache  # type: ignore[import-untyped]

        gen_path = Path(gencache.GetGeneratePath())
        broken_names = set(re.findall(r"win32com\.gen_py\.([A-Za-z0-9_x-]+)", str(exc)))

        if gen_path.is_dir():
            for entry in gen_path.iterdir():
                if not entry.is_dir() or entry.name == "__pycache__":
                    continue
                if entry.name in broken_names or not (entry / "__init__.py").is_file():
                    shutil.rmtree(entry, ignore_errors=True)

        for mod_name in [k for k in sys.modules if k.startswith("win32com.gen_py.")]:
            sys.modules.pop(mod_name, None)

        gencache.__init__()
    except Exception:  # noqa: BLE001
        pass


def _dispatch_powerpoint() -> Any:
    """Connect to PowerPoint COM, repairing broken gen_py cache or falling back to dynamic dispatch."""
    if sys.platform != "win32":
        raise RuntimeError("Microsoft PowerPoint COM automation is only supported on Windows.")
    import win32com.client  # type: ignore[import-untyped]
    import win32com.client.dynamic  # type: ignore[import-untyped]

    try:
        return win32com.client.Dispatch("PowerPoint.Application")
    except AttributeError as exc:
        _repair_gen_py_cache(exc)
        try:
            return win32com.client.Dispatch("PowerPoint.Application")
        except AttributeError:
            return win32com.client.dynamic.Dispatch("PowerPoint.Application")


def _list_powerpoint_pids() -> list[int]:
    """Return PIDs of currently running POWERPNT.EXE processes (empty on non-Windows)."""
    return dialogs.list_process_pids(_POWERPOINT_EXECUTABLE_NAMES)


def _connect_powerpoint() -> tuple[Any, bool]:
    """Attach to an existing PowerPoint instance if running, else launch a new one.

    Returns ``(ppt_app, created_new)``.
    """
    preexisting_pids = _list_powerpoint_pids()
    if preexisting_pids:
        if sys.platform == "win32":
            try:
                import win32com.client  # type: ignore[import-untyped]

                existing = win32com.client.GetActiveObject("PowerPoint.Application")
                if existing is not None:
                    return existing, False
            except Exception:  # noqa: BLE001
                pass
        return _dispatch_powerpoint(), False

    return _dispatch_powerpoint(), True


def _paste_ole_shape(slide: Any) -> Any:
    """Paste OLE graph from clipboard with brief retries if clipboard is momentarily busy."""
    last_exc: Exception | None = None
    for attempt in range(_PASTE_MAX_ATTEMPTS):
        try:
            pasted = slide.Shapes.Paste()
            if hasattr(pasted, "Count"):
                return pasted(1)
            return pasted
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
            if attempt < _PASTE_MAX_ATTEMPTS - 1:
                time.sleep(_PASTE_RETRY_DELAY_SECONDS)
    raise RuntimeError(f"Failed to paste OLE graph into PowerPoint slide: {last_exc}")


def _place_shape_centered(
    shape: Any,
    slide_width: float,
    slide_height: float,
    *,
    title_bottom: float = 0.0,
) -> None:
    """Scale and center a shape within slide margins while preserving aspect ratio."""
    try:
        shape.LockAspectRatio = -1
    except Exception:
        pass

    margin_x = slide_width * 0.05
    margin_y = slide_height * 0.04
    top_bound = max(margin_y, title_bottom + slide_height * 0.02) if title_bottom > 0 else margin_y

    avail_w = max(1.0, slide_width - 2.0 * margin_x)
    avail_h = max(1.0, slide_height - top_bound - margin_y)

    orig_w = float(shape.Width)
    orig_h = float(shape.Height)
    if orig_w <= 0 or orig_h <= 0:
        return

    scale = min(avail_w / orig_w, avail_h / orig_h)
    new_w = orig_w * scale
    new_h = orig_h * scale

    shape.Width = new_w
    shape.Height = new_h
    shape.Left = (slide_width - new_w) / 2.0
    shape.Top = top_bound + (avail_h - new_h) / 2.0


def _apply_explicit_position(
    shape: Any,
    position: dict[str, Any],
    slide_width: float,
    slide_height: float,
) -> None:
    """Place a shape using explicit points or normalized 0..1 fractions of slide size."""
    def _resolve(key: str, axis_len: float) -> float | None:
        raw = position.get(key)
        if raw is None or isinstance(raw, bool):
            return None
        val = float(raw)
        if 0.0 < val <= 1.0:
            return val * axis_len
        return val

    w = _resolve("width", slide_width)
    h = _resolve("height", slide_height)
    left = _resolve("left", slide_width)
    top = _resolve("top", slide_height)
    if w is not None and w > 0:
        shape.Width = w
    if h is not None and h > 0:
        shape.Height = h
    if left is not None:
        shape.Left = left
    if top is not None:
        shape.Top = top


def _tag_shape(shape: Any, graph_name: str) -> None:
    """Tag inserted shape for deterministic future update/refresh."""
    try:
        shape.Tags.Add(_TAG_KEY_GRAPH, graph_name)
    except Exception:
        pass
    try:
        shape.AlternativeText = f"{_ALT_PREFIX}{graph_name}"
    except Exception:
        pass


def _shape_matches_graph(shape: Any, graph_name: str) -> bool:
    """Check whether a PowerPoint shape matches a previously exported Origin graph."""
    try:
        tags = getattr(shape, "Tags", None)
        if tags is not None:
            tagged = tags.Item(_TAG_KEY_GRAPH)
            if isinstance(tagged, str) and tagged == graph_name:
                return True
    except Exception:
        pass
    try:
        alt = getattr(shape, "AlternativeText", None)
        if isinstance(alt, str) and alt == f"{_ALT_PREFIX}{graph_name}":
            return True
    except Exception:
        pass
    return False


def _find_existing_graph_shape(pres: Any, graph_name: str) -> tuple[Any, Any, int] | None:
    """Locate ``(slide, shape, slide_index_1based)`` matching ``graph_name`` inside ``pres``."""
    try:
        count = int(pres.Slides.Count)
    except Exception:
        return None
    for s_idx in range(1, count + 1):
        try:
            slide = pres.Slides(s_idx)
        except Exception:
            continue
        shapes = getattr(slide, "Shapes", None)
        if shapes is None:
            continue
        try:
            sh_count = int(shapes.Count)
        except Exception:
            continue
        for sh_idx in range(1, sh_count + 1):
            try:
                shape = shapes(sh_idx)
            except Exception:
                continue
            if _shape_matches_graph(shape, graph_name):
                return slide, shape, s_idx
    return None


def _update_slide_title(slide: Any, new_title: str) -> bool:
    """Update a slide's title text box if present (supports Title placeholder fallback)."""
    shapes = getattr(slide, "Shapes", None)
    if shapes is None:
        return False
    has_title = getattr(shapes, "HasTitle", True)
    if has_title:
        try:
            title_shape = shapes.Title
            if title_shape is not None:
                title_shape.TextFrame.TextRange.Text = new_title
                return True
        except Exception:
            pass
    try:
        sh_count = int(shapes.Count)
    except Exception:
        return False
    for sh_idx in range(1, sh_count + 1):
        try:
            candidate = shapes(sh_idx)
            ph = getattr(candidate, "PlaceholderFormat", None)
            if ph is not None and int(ph.Type) in (1, 3):  # ppPlaceholderTitle, ppPlaceholderCenterTitle
                candidate.TextFrame.TextRange.Text = new_title
                return True
        except Exception:
            continue
    return False


def _export_graph_fallback_png(op: Any, gp: Any, tmpdir: Path, dpi: int) -> Path:
    """Render a high-DPI PNG (Speed Mode off) for graphs incompatible with OLE embedding."""
    bound_dpi = max(150, min(int(dpi), 600))
    width_px = max(1200, min(int(round(bound_dpi * 6.0)), 4096))
    out_path = tmpdir / f"{gp.name}_fallback.png"
    used_expgraph = False
    try:
        is_3d_gl = bridge._is_3d_opengl_graph(op, gp)
        aa_arg = " tr.OpenGLGraph.AntiAlias:=1" if is_3d_gl else ""
        escaped_dir = str(tmpdir).replace('"', '""')
        cmd = (
            f'win -a "{gp.name}"; '
            f'expGraph type:=png overwrite:=replace path:="{escaped_dir}" '
            f'filename:="{gp.name}_fallback" tr1.unit:=2 tr1.width:={width_px} '
            f'tr2.png.dots:={bound_dpi} tr.Margin:=tight tr.SpeedMode:=0{aa_arg};'
        )
        lt_res = bridge._exec_labtalk_checked(op, cmd)
        if lt_res["labtalk_completed"] and out_path.is_file() and out_path.stat().st_size > 0:
            used_expgraph = True
    except Exception:
        pass
    if not used_expgraph:
        exported = gp.save_fig(str(out_path), type="png", replace=True, width=width_px)
        if exported and Path(exported).is_file():
            return Path(exported)
    if not out_path.is_file() or out_path.stat().st_size == 0:
        raise RuntimeError(f"Failed to render high-DPI fallback PNG for graph '{gp.name}'.")
    return out_path


def _create_backup_copy(target: Path) -> Path:
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    backup = target.with_name(f"{target.stem}.backup-{stamp}{target.suffix}")
    shutil.copy2(target, backup)
    return backup


def send_graphs_to_powerpoint(
    graphs: list[str] | None = None,
    ppt_path: str = "",
    ratio: int = 100,
    add_titles: bool = True,
    append: bool = True,
    save: bool = True,
    visible: bool = False,
    keep_open: bool = False,
    slide_title: str | None = None,
    update_titles: bool = True,
    overwrite: bool = False,
    backup_copy: bool = False,
    slide_index: int | None = None,
    position: dict[str, Any] | None = None,
    update_existing: bool = False,
    master_page_fallback: str = "image",
    fallback_dpi: int = 300,
    mode: str = "deck",
    timeout: float | None = None,
) -> dict[str, Any]:
    """Export OriginPro graphs to PowerPoint as editable OLE objects (or clipboard OLE).

    Detects Master Page elements upfront (OLE embedding unsupported by OriginLab) and applies
    ``master_page_fallback`` ('image', 'skip', or 'error'). Supports safe update/refresh of
    previously exported slides via shape Tags and deterministic PowerPoint COM cleanup.
    """
    norm_mode = (mode or "deck").strip().lower()
    if norm_mode not in {"deck", "clipboard"}:
        return {"ok": False, "error": "mode must be 'deck' or 'clipboard'."}

    norm_fallback = (master_page_fallback or "image").strip().lower()
    if norm_fallback not in {"image", "skip", "error"}:
        return {"ok": False, "error": "master_page_fallback must be 'image', 'skip', or 'error'."}

    if slide_index is not None and int(slide_index) < 1:
        return {"ok": False, "error": "slide_index must be >= 1 when specified."}

    bound_ratio = max(10, min(int(ratio), 400))

    if norm_mode == "clipboard":
        target_name = ""
        if graphs:
            target_name = next((g.strip() for g in graphs if isinstance(g, str) and g.strip()), "")

        def _clip_fn() -> dict[str, Any]:
            gp: Any = None
            try:
                op = bridge._attach_existing_origin()
                gp = op.find_graph(target_name) if target_name else op.find_graph()
                if gp is None:
                    raise ValueError(
                        f"Graph '{target_name}' not found." if target_name else "No active graph found."
                    )
                uses_mp = bridge._graph_uses_master_page(op, gp)
                warnings: list[str] = []
                if uses_mp:
                    msg = (
                        f"Graph '{gp.name}' uses Master Page elements; OriginLab does not support "
                        "OLE embedding for Master Page graphs. Consider PNG export fallback."
                    )
                    if norm_fallback == "error":
                        return {"ok": False, "error": msg, "uses_master_page": True, "graph": gp.name}
                    warnings.append(msg)
                gp.copy_page("OLE", ratio=bound_ratio)
                payload: dict[str, Any] = {
                    "ok": True,
                    "mode": "clipboard",
                    "graph": gp.name,
                    "long_name": gp.lname,
                    "format": "OLE",
                    "ratio": bound_ratio,
                    "uses_master_page": uses_mp,
                }
                if warnings:
                    payload["warnings"] = warnings
                return payload
            finally:
                gp = None
                gc.collect()

        return bridge.run_serialized("export_to_powerpoint", _clip_fn, timeout=timeout or 30.0)

    clean_path = ppt_path.strip()
    target_path: Path | None = None
    if clean_path:
        raw_target = Path(clean_path)
        if raw_target.suffix.lower() not in {".pptx", ".ppt"}:
            return {"ok": False, "error": "ppt_path must have a .pptx or .ppt extension."}
        resolved_target, path_err = validate_path_in_allowed_dirs(clean_path)
        if path_err or resolved_target is None:
            return {"ok": False, "error": path_err or "Invalid ppt_path."}
        target_path = resolved_target
        if save and not append and not update_existing and not overwrite and not backup_copy and target_path.exists():
            return {
                "ok": False,
                "error": (
                    f"Refusing to overwrite existing presentation '{target_path.name}'. "
                    "Pass overwrite=True, backup_copy=True, append=True, or update_existing=True."
                ),
            }

    if graphs is not None:
        cleaned_graphs = [g.strip() for g in graphs if isinstance(g, str) and g.strip()]
        if not cleaned_graphs:
            return {"ok": False, "error": "No graphs specified (graphs list is empty)."}
        cleaned_graphs = cleaned_graphs[:MAX_POWERPOINT_GRAPHS]
    else:
        cleaned_graphs = None

    def _op_fn() -> dict[str, Any]:
        target_gps: list[Any] = []
        gp: Any = None
        ppt: Any = None
        pres: Any = None
        slide: Any = None
        shape: Any = None
        old_shape: Any = None
        title_shape: Any = None
        existing_match: tuple[Any, Any, int] | None = None
        created_new_ppt = False
        backup_path_str = ""
        try:
            op = bridge._attach_existing_origin()

            if cleaned_graphs is not None:
                for name in cleaned_graphs:
                    gp = op.find_graph(name)
                    if gp is None:
                        raise ValueError(f"Graph '{name}' not found in OriginPro.")
                    target_gps.append(gp)
                gp = None
            else:
                target_gps = list(op.pages("g"))[:MAX_POWERPOINT_GRAPHS]
                if not target_gps:
                    raise ValueError("No graphs found in the current OriginPro project.")

            # Detect Master Page incompatibility upfront before launching PowerPoint
            master_page_flags: dict[str, bool] = {}
            warnings: list[str] = []
            for gp in target_gps:
                uses_mp = bridge._graph_uses_master_page(op, gp)
                master_page_flags[gp.name] = uses_mp
                if uses_mp:
                    msg = (
                        f"Graph '{gp.name}' uses Master Page elements "
                        "(unsupported by OriginLab OLE embedding)."
                    )
                    if norm_fallback == "error":
                        return {
                            "ok": False,
                            "error": msg + " Use master_page_fallback='image' or 'skip'.",
                            "graph": gp.name,
                            "uses_master_page": True,
                        }
                    warnings.append(msg)
            gp = None

            # Check PowerPoint COM availability
            try:
                ppt, created_new_ppt = _connect_powerpoint()
            except Exception as exc:  # noqa: BLE001
                return {
                    "ok": False,
                    "error": redact_paths(
                        f"Microsoft PowerPoint is unavailable ({exc}). "
                        "Use mode='clipboard' to copy a graph to the clipboard as an OLE object instead."
                    ),
                }

            try:
                if visible or keep_open:
                    ppt.Visible = True
                elif created_new_ppt:
                    ppt.Visible = False
            except Exception:
                pass

            if target_path is not None and target_path.is_file() and (append or update_existing):
                if backup_copy:
                    backup_path_str = redact_paths(str(_create_backup_copy(target_path)))
                pres = ppt.Presentations.Open(str(target_path.resolve()))
            else:
                if target_path is not None and target_path.is_file() and backup_copy:
                    backup_path_str = redact_paths(str(_create_backup_copy(target_path)))
                pres = ppt.Presentations.Add()

            slide_width = float(pres.PageSetup.SlideWidth)
            slide_height = float(pres.PageSetup.SlideHeight)

            exported: list[str] = []
            skipped: list[str] = []
            updated: list[str] = []
            image_fallbacks: list[str] = []
            slide_mapping: list[dict[str, Any]] = []
            layout = PP_LAYOUT_TITLE_ONLY if add_titles else PP_LAYOUT_BLANK
            next_insert_idx = int(slide_index) if slide_index is not None else None
            explicit_title = slide_title.strip() if isinstance(slide_title, str) and slide_title.strip() else ""

            with tempfile.TemporaryDirectory(prefix="originpro_mcp_ppt_") as tmpdir_str:
                tmpdir = Path(tmpdir_str)
                for gp in target_gps:
                    uses_mp = master_page_flags.get(gp.name, False)
                    if uses_mp and norm_fallback == "skip":
                        skipped.append(gp.name)
                        continue

                    use_image = uses_mp and norm_fallback == "image"
                    fmt_used = "PNG_fallback" if use_image else "OLE"
                    desired_title = explicit_title or (getattr(gp, "lname", "") or gp.name)
                    title_updated = False

                    # Check for existing tagged shape when update_existing=True
                    existing_match = _find_existing_graph_shape(pres, gp.name) if update_existing else None
                    saved_geom: dict[str, float] | None = None
                    if existing_match is not None:
                        slide, old_shape, mapped_slide_idx = existing_match
                        saved_geom = {
                            "left": float(old_shape.Left),
                            "top": float(old_shape.Top),
                            "width": float(old_shape.Width),
                            "height": float(old_shape.Height),
                        }
                        try:
                            old_shape.Delete()
                        except Exception:
                            pass
                        old_shape = None
                        title_bottom = 0.0
                        if update_titles and (add_titles or explicit_title):
                            title_updated = _update_slide_title(slide, desired_title)
                    else:
                        total_slides = int(pres.Slides.Count)
                        if next_insert_idx is not None:
                            insert_at = max(1, min(next_insert_idx, total_slides + 1))
                            next_insert_idx = insert_at + 1
                        else:
                            insert_at = total_slides + 1
                        slide = pres.Slides.Add(insert_at, layout)
                        mapped_slide_idx = insert_at

                        title_bottom = 0.0
                        if add_titles or explicit_title:
                            try:
                                title_shape = slide.Shapes.Title
                                title_shape.TextFrame.TextRange.Text = desired_title
                                title_bottom = float(title_shape.Top) + float(title_shape.Height)
                            except Exception:
                                title_bottom = 0.0
                            finally:
                                title_shape = None

                    if use_image:
                        png_path = _export_graph_fallback_png(op, gp, tmpdir, fallback_dpi)
                        shape = slide.Shapes.AddPicture(
                            str(png_path),
                            False,
                            True,
                            0.0,
                            0.0,
                            -1,
                            -1,
                        )
                        image_fallbacks.append(gp.name)
                    else:
                        gp.copy_page("OLE", ratio=bound_ratio)
                        shape = _paste_ole_shape(slide)

                    if saved_geom is not None:
                        _apply_explicit_position(shape, saved_geom, slide_width, slide_height)
                        updated.append(gp.name)
                    elif position:
                        _apply_explicit_position(shape, position, slide_width, slide_height)
                    else:
                        _place_shape_centered(
                            shape,
                            slide_width,
                            slide_height,
                            title_bottom=title_bottom,
                        )

                    _tag_shape(shape, gp.name)
                    exported.append(gp.name)
                    entry: dict[str, Any] = {
                        "graph": gp.name,
                        "slide_index": mapped_slide_idx,
                        "format": fmt_used,
                        "updated": saved_geom is not None,
                    }
                    if saved_geom is not None:
                        entry["title_updated"] = title_updated
                    slide_mapping.append(entry)
                    existing_match = None
                gp = None

            saved = False
            verified = False
            file_size = 0
            resolved_out = ""
            if target_path is not None:
                resolved_path = target_path.resolve()
                resolved_out = str(resolved_path)
                if save:
                    resolved_path.parent.mkdir(parents=True, exist_ok=True)
                    pres.SaveAs(resolved_out)
                    saved = True
                    if resolved_path.is_file() and resolved_path.stat().st_size > 0:
                        verified = True
                        file_size = int(resolved_path.stat().st_size)
                    else:
                        return {
                            "ok": False,
                            "error": f"Saved presentation missing or empty at '{resolved_path.name}'.",
                            "ppt_path": redact_paths(resolved_out),
                            "verified": False,
                        }

            result: dict[str, Any] = {
                "ok": True,
                "mode": "deck",
                "slide_count_added": len(exported) - len(updated),
                "graphs": exported,
                "slide_mapping": slide_mapping,
                "ppt_path": redact_paths(resolved_out),
                "saved": saved,
                "verified": verified if saved else None,
                "format": "OLE" if not image_fallbacks else "OLE+PNG_fallback",
                "powerpoint_launched": created_new_ppt,
                "presentation_closed": not keep_open,
                "powerpoint_closed": bool(not keep_open and created_new_ppt),
            }
            if saved:
                result["file_size_bytes"] = file_size
            if updated:
                result["updated_graphs"] = updated
            if skipped:
                result["skipped_graphs"] = skipped
            if image_fallbacks:
                result["image_fallback_graphs"] = image_fallbacks
            if backup_path_str:
                result["backup_path"] = backup_path_str
            if warnings:
                result["warnings"] = warnings
            return result
        finally:
            # Release child COM references and close presentation before Quit() so POWERPNT.EXE exits cleanly
            target_gps = []
            gp = None
            old_shape = None
            existing_match = None
            title_shape = None
            shape = None
            slide = None
            if not keep_open and pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            pres = None
            gc.collect()
            if not keep_open and created_new_ppt and ppt is not None:
                try:
                    ppt.Quit()
                except Exception:
                    pass
            ppt = None
            gc.collect()

    return bridge.run_serialized("send_graphs_to_powerpoint", _op_fn, timeout=timeout or 120.0)
