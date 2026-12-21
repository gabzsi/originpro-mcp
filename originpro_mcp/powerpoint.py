"""PowerPoint OLE graph export via OriginPro COM + PowerPoint COM."""

from __future__ import annotations

import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any

from . import bridge
from .safety import redact_paths, validate_path_in_allowed_dirs

MAX_POWERPOINT_GRAPHS = 30
PP_LAYOUT_TITLE_ONLY = 11
PP_LAYOUT_BLANK = 12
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


def _paste_ole_shape(slide: Any) -> Any:
    """Paste OLE graph from clipboard with brief retries if clipboard is momentarily busy."""
    last_exc: Exception | None = None
    for attempt in range(_PASTE_MAX_ATTEMPTS):
        try:
            pasted = slide.Shapes.Paste()
            # PowerPoint Shapes.Paste() returns a ShapeRange; extract first Shape if indexed.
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
    """Scale and center a pasted OLE shape within slide margins while preserving aspect ratio."""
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


def send_graphs_to_powerpoint(
    graphs: list[str] | None = None,
    ppt_path: str = "",
    ratio: int = 100,
    add_titles: bool = True,
    append: bool = True,
    save: bool = True,
    visible: bool = True,
    overwrite: bool = False,
    timeout: float | None = None,
) -> dict[str, Any]:
    """Export OriginPro graphs as editable OLE objects into a PowerPoint presentation."""
    clean_path = ppt_path.strip()
    target_path: Path | None = None
    if clean_path:
        raw_target = Path(clean_path)
        if raw_target.suffix.lower() not in {".pptx", ".ppt"}:
            return {
                "ok": False,
                "error": "ppt_path must have a .pptx or .ppt extension.",
            }
        resolved_target, path_err = validate_path_in_allowed_dirs(clean_path)
        if path_err or resolved_target is None:
            return {"ok": False, "error": path_err or "Invalid ppt_path."}
        target_path = resolved_target
        if save and not append and not overwrite and target_path.exists():
            return {
                "ok": False,
                "error": (
                    f"Refusing to overwrite existing presentation '{target_path.name}'. "
                    "Pass overwrite=True to replace it, append=True to add slides, or choose a new filename."
                ),
            }

    if graphs is not None:
        cleaned_graphs = [g.strip() for g in graphs if isinstance(g, str) and g.strip()]
        if not cleaned_graphs:
            return {
                "ok": False,
                "error": "No graphs specified (graphs list is empty).",
            }
        cleaned_graphs = cleaned_graphs[:MAX_POWERPOINT_GRAPHS]
    else:
        cleaned_graphs = None

    bound_ratio = max(10, min(int(ratio), 400))

    def _op_fn() -> dict[str, Any]:
        op = bridge._attach_existing_origin()

        if cleaned_graphs is not None:
            target_gps: list[Any] = []
            for name in cleaned_graphs:
                gp = op.find_graph(name)
                if gp is None:
                    raise ValueError(f"Graph '{name}' not found in OriginPro.")
                target_gps.append(gp)
        else:
            target_gps = list(op.pages("g"))[:MAX_POWERPOINT_GRAPHS]
            if not target_gps:
                raise ValueError("No graphs found in the current OriginPro project.")

        try:
            ppt = _dispatch_powerpoint()
        except Exception as exc:  # noqa: BLE001
            return {
                "ok": False,
                "error": redact_paths(
                    f"Microsoft PowerPoint is unavailable ({exc}). "
                    "Use copy_graph_ole to copy a graph to the clipboard as an OLE object instead."
                ),
            }

        try:
            ppt.Visible = bool(visible)
        except Exception:
            pass

        if target_path is not None and append and target_path.is_file():
            pres = ppt.Presentations.Open(str(target_path.resolve()))
        else:
            pres = ppt.Presentations.Add()

        slide_width = float(pres.PageSetup.SlideWidth)
        slide_height = float(pres.PageSetup.SlideHeight)

        exported: list[str] = []
        layout = PP_LAYOUT_TITLE_ONLY if add_titles else PP_LAYOUT_BLANK

        for gp in target_gps:
            gp.copy_page("OLE", ratio=bound_ratio)
            slide_index = int(pres.Slides.Count) + 1
            slide = pres.Slides.Add(slide_index, layout)

            title_bottom = 0.0
            if add_titles:
                title_text = getattr(gp, "lname", "") or gp.name
                try:
                    title_shape = slide.Shapes.Title
                    title_shape.TextFrame.TextRange.Text = title_text
                    title_bottom = float(title_shape.Top) + float(title_shape.Height)
                except Exception:
                    title_bottom = 0.0

            shape = _paste_ole_shape(slide)
            _place_shape_centered(
                shape,
                slide_width,
                slide_height,
                title_bottom=title_bottom,
            )
            exported.append(gp.name)

        saved = False
        resolved_out = ""
        if target_path is not None:
            resolved_path = target_path.resolve()
            resolved_out = str(resolved_path)
            if save:
                resolved_path.parent.mkdir(parents=True, exist_ok=True)
                pres.SaveAs(resolved_out)
                saved = True

        return {
            "ok": True,
            "slide_count_added": len(exported),
            "graphs": exported,
            "ppt_path": resolved_out,
            "saved": saved,
            "format": "OLE",
        }

    return bridge.run_serialized("send_graphs_to_powerpoint", _op_fn, timeout=timeout or 120.0)
