"""Persistent user preferences for publication figure defaults and color palettes."""

from __future__ import annotations

import copy
import json
import math
from pathlib import Path
from typing import Any

from .config import get_preferences_path

DEFAULT_PREFERENCES: dict[str, Any] = {
    "figure_defaults": {
        "font_family": "Arial",
        "axis_title_font_size": 31,
        "axis_tick_font_size": 26,
        "show_top_right_axes": True,
        "top_right_ticks": False,
        "tick_direction": "in",
        "line_width": 3.0,
        "symbol_kind": 20,
        "symbol_interior": 0,
        "symbol_size": 12,
        "legend_font_size": 31,
        "legend_frame": False,
        "legend_auto_place": True,
    },
    "color_palettes": {
        "sequential_spectra": [
            "#5E3C99",
            "#8073AC",
            "#B2ABD2",
            "#D8DAEB",
            "#FEE0B6",
            "#FDB863",
            "#E66101",
        ],
        "categorical_traces": [
            "#000000",
            "#0072B2",
            "#CC79A7",
            "#D55E00",
            "#009E73",
            "#E69F00",
        ],
    },
}

PUBLICATION_PRESETS: dict[str, dict[str, Any]] = {
    "acs_single": {
        "page_width_in": 3.25,
        "page_height_in": 2.5,
        "font_family": "Arial",
        "axis_tick_font_size": 8,
        "axis_title_font_size": 9,
        "legend_font_size": 8,
        "line_width": 1.5,
        "symbol_size": 5,
        "tick_direction": "in",
        "show_top_right_axes": True,
        "top_right_ticks": False,
        "legend_frame": False,
    },
    "acs_double": {
        "page_width_in": 7.0,
        "page_height_in": 4.5,
        "font_family": "Arial",
        "axis_tick_font_size": 9,
        "axis_title_font_size": 10,
        "legend_font_size": 9,
        "line_width": 1.75,
        "symbol_size": 6,
        "tick_direction": "in",
        "show_top_right_axes": True,
        "top_right_ticks": False,
        "legend_frame": False,
    },
    "nature_single": {
        "page_width_in": 3.5,
        "page_height_in": 2.6,
        "font_family": "Arial",
        "axis_tick_font_size": 7,
        "axis_title_font_size": 8,
        "legend_font_size": 7,
        "line_width": 1.25,
        "symbol_size": 4,
        "tick_direction": "in",
        "show_top_right_axes": False,
        "top_right_ticks": False,
        "legend_frame": False,
    },
    "nature_double": {
        "page_width_in": 7.2,
        "page_height_in": 4.6,
        "font_family": "Arial",
        "axis_tick_font_size": 8,
        "axis_title_font_size": 9,
        "legend_font_size": 8,
        "line_width": 1.5,
        "symbol_size": 5,
        "tick_direction": "in",
        "show_top_right_axes": False,
        "top_right_ticks": False,
        "legend_frame": False,
    },
}


def resolve_style_preset(
    preset_name: str = "default",
    *,
    house_style: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Resolve merged figure_defaults + color_palettes for a preset name."""
    norm = (preset_name or "default").strip().lower()
    prefs = get_user_preferences()
    fig = copy.deepcopy(prefs.get("figure_defaults", {}))
    palettes = copy.deepcopy(prefs.get("color_palettes", {}))

    if norm in PUBLICATION_PRESETS:
        fig = _deep_merge(fig, PUBLICATION_PRESETS[norm])
    elif norm == "house_style" and isinstance(house_style, dict):
        hs_fig = house_style.get("figure_defaults")
        if isinstance(hs_fig, dict):
            fig = _deep_merge(fig, hs_fig)
        hs_pal = house_style.get("color_palettes")
        if isinstance(hs_pal, dict):
            palettes = _deep_merge(palettes, hs_pal)
        # Allow flat style dicts returned directly by profile_project
        for key in (
            "font_family",
            "axis_tick_font_size",
            "axis_title_font_size",
            "legend_font_size",
            "line_width",
            "symbol_kind",
            "symbol_size",
            "page_width_in",
            "page_height_in",
            "tick_direction",
            "show_top_right_axes",
            "top_right_ticks",
            "legend_frame",
        ):
            if key in house_style and house_style[key] is not None:
                fig[key] = copy.deepcopy(house_style[key])

    return {"figure_defaults": fig, "color_palettes": palettes, "preset": norm}


def _deep_merge(base: dict[str, Any], updates: dict[str, Any]) -> dict[str, Any]:
    """Recursively merge ``updates`` into a copy of ``base``."""
    merged = copy.deepcopy(base)
    for key, value in updates.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = _deep_merge(merged[key], value)
        else:
            merged[key] = copy.deepcopy(value)
    return merged


def hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    """Convert a ``#RRGGBB`` (or ``RRGGBB``) hex string to an ``(r, g, b)`` tuple."""
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color '{hex_color}'; expected '#RRGGBB'.")
    try:
        r = int(cleaned[0:2], 16)
        g = int(cleaned[2:4], 16)
        b = int(cleaned[4:6], 16)
    except ValueError as exc:
        raise ValueError(f"Invalid hex color '{hex_color}'; expected '#RRGGBB'.") from exc
    return (r, g, b)


def sample_palette(hex_colors: list[str], n: int) -> list[tuple[int, int, int]]:
    """Linearly interpolate RGB tuples across ``hex_colors`` for ``n`` curves."""
    if n <= 0:
        return []
    if not hex_colors:
        raise ValueError("hex_colors must contain at least one color.")
    rgb_stops = [hex_to_rgb(c) for c in hex_colors]
    if n == 1 or len(rgb_stops) == 1:
        return [rgb_stops[0]] * n

    max_idx = len(rgb_stops) - 1
    result: list[tuple[int, int, int]] = []
    for i in range(n):
        pos = i * max_idx / (n - 1)
        lo = int(math.floor(pos))
        hi = min(lo + 1, max_idx)
        t = pos - lo
        c_lo = rgb_stops[lo]
        c_hi = rgb_stops[hi]
        r = int(round(c_lo[0] + t * (c_hi[0] - c_lo[0])))
        g = int(round(c_lo[1] + t * (c_hi[1] - c_lo[1])))
        b = int(round(c_lo[2] + t * (c_hi[2] - c_lo[2])))
        result.append((r, g, b))
    return result


def get_user_preferences() -> dict[str, Any]:
    """Load persisted user preferences merged over ``DEFAULT_PREFERENCES``."""
    prefs = copy.deepcopy(DEFAULT_PREFERENCES)
    path: Path = get_preferences_path()
    if not path.is_file():
        return prefs
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return prefs
    if not isinstance(raw, dict):
        return prefs
    return _deep_merge(prefs, raw)


def set_user_preferences(
    updates: dict[str, Any] | None = None,
    reset: bool = False,
) -> dict[str, Any]:
    """Update and persist user preferences, optionally resetting to defaults first."""
    base = copy.deepcopy(DEFAULT_PREFERENCES) if reset else get_user_preferences()
    if updates is not None:
        if not isinstance(updates, dict):
            raise ValueError("updates must be a JSON object/dict.")
        merged = _deep_merge(base, updates)
    else:
        merged = base

    path = get_preferences_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(merged, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return merged
