"""Unit tests for originpro_mcp.preferences."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from originpro_mcp import config, preferences


class TestPreferences(unittest.TestCase):
    def test_defaults_and_missing_or_corrupt_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pref_path = Path(tmp) / "prefs.json"
            with patch.dict(os.environ, {config.ORIGIN_PREFERENCES_PATH_ENV: str(pref_path)}):
                loaded = preferences.get_user_preferences()
                self.assertEqual(loaded["figure_defaults"]["axis_title_font_size"], 31)
                self.assertEqual(loaded["figure_defaults"]["axis_tick_font_size"], 26)
                self.assertTrue(loaded["figure_defaults"]["show_top_right_axes"])
                self.assertFalse(loaded["figure_defaults"]["top_right_ticks"])
                self.assertEqual(loaded["figure_defaults"]["line_width"], 3.0)
                self.assertEqual(loaded["figure_defaults"]["symbol_kind"], 20)
                self.assertEqual(loaded["figure_defaults"]["symbol_interior"], 0)
                self.assertEqual(loaded["figure_defaults"]["symbol_size"], 12)
                self.assertEqual(loaded["figure_defaults"]["legend_font_size"], 31)
                self.assertFalse(loaded["figure_defaults"]["legend_frame"])
                self.assertTrue(loaded["figure_defaults"]["legend_auto_place"])
                self.assertEqual(
                    loaded["color_palettes"]["sequential_spectra"],
                    ["#5E3C99", "#8073AC", "#B2ABD2", "#D8DAEB", "#FEE0B6", "#FDB863", "#E66101"],
                )
                self.assertEqual(
                    loaded["color_palettes"]["categorical_traces"],
                    ["#000000", "#0072B2", "#CC79A7", "#D55E00", "#009E73", "#E69F00"],
                )

                pref_path.write_text("{not valid json", encoding="utf-8")
                fallback = preferences.get_user_preferences()
                self.assertEqual(fallback, loaded)

    def test_set_and_reset_preferences_persists(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            pref_path = Path(tmp) / "nested" / "prefs.json"
            with patch.dict(os.environ, {config.ORIGIN_PREFERENCES_PATH_ENV: str(pref_path)}):
                updated = preferences.set_user_preferences(
                    {"figure_defaults": {"line_width": 4.5, "legend_frame": True}}
                )
                self.assertTrue(pref_path.is_file())
                self.assertEqual(updated["figure_defaults"]["line_width"], 4.5)
                self.assertTrue(updated["figure_defaults"]["legend_frame"])
                self.assertEqual(updated["figure_defaults"]["axis_title_font_size"], 31)

                reloaded = preferences.get_user_preferences()
                self.assertEqual(reloaded["figure_defaults"]["line_width"], 4.5)

                reset_prefs = preferences.set_user_preferences(reset=True)
                self.assertEqual(reset_prefs["figure_defaults"]["line_width"], 3.0)
                self.assertFalse(reset_prefs["figure_defaults"]["legend_frame"])

    def test_sample_palette_interpolation_and_validation(self) -> None:
        stops = ["#000000", "#FFFFFF"]
        self.assertEqual(preferences.sample_palette(stops, 0), [])
        self.assertEqual(preferences.sample_palette(stops, 1), [(0, 0, 0)])
        self.assertEqual(preferences.sample_palette(stops, 2), [(0, 0, 0), (255, 255, 255)])
        self.assertEqual(
            preferences.sample_palette(stops, 3),
            [(0, 0, 0), (128, 128, 128), (255, 255, 255)],
        )

        seq = preferences.DEFAULT_PREFERENCES["color_palettes"]["sequential_spectra"]
        sampled_exact = preferences.sample_palette(seq, len(seq))
        self.assertEqual(sampled_exact[0], (94, 60, 153))
        self.assertEqual(sampled_exact[-1], (230, 97, 1))

        sampled_10 = preferences.sample_palette(seq, 10)
        self.assertEqual(len(sampled_10), 10)
        self.assertEqual(sampled_10[0], (94, 60, 153))
        self.assertEqual(sampled_10[-1], (230, 97, 1))

        with self.assertRaises(ValueError):
            preferences.sample_palette([], 2)
        with self.assertRaises(ValueError):
            preferences.sample_palette(["badhex"], 2)


if __name__ == "__main__":
    unittest.main()
