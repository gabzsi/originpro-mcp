"""Standalone optional live smoke test for OriginPro 2025.

Usage:
  python -B tests/live_smoke.py
  python -B tests/live_smoke.py --launch
"""

from __future__ import annotations

import argparse
import base64
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from originpro_mcp import bridge  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description="Live OriginPro 2025 smoke check.")
    parser.add_argument(
        "--launch",
        action="store_true",
        help="Attach/launch OriginPro and test workbook write+read and graph PNG capture.",
    )
    args = parser.parse_args()

    status = bridge.origin_status()
    print("origin_status:", json.dumps(status, indent=2))
    if not status.get("ok"):
        return 1

    if not args.launch:
        return 0

    ensured = bridge.ensure_origin(show=True)
    print("ensure_origin:", json.dumps(ensured, indent=2))
    if not ensured.get("ok") or not ensured.get("visible"):
        return 1

    w_x = bridge.set_column_data(
        [1.0, 2.0, 3.0, 4.0],
        col=0,
        book="MCPSmoke",
        long_name="Time",
        units="s",
        axis="X",
    )
    w_y = bridge.set_column_data(
        [2.0, 4.0, 6.0, 8.0],
        col=1,
        book="MCPSmoke",
        long_name="Signal",
        units="V",
        axis="Y",
    )
    if not (w_x.get("ok") and w_y.get("ok")):
        print("set_column_data failed:", w_x, w_y)
        return 1

    r_y = bridge.get_column_data(col=1, book="MCPSmoke", start=0, max_points=10)
    print("get_column_data:", json.dumps(r_y, indent=2))
    if not r_y.get("ok") or r_y.get("data") != [2.0, 4.0, 6.0, 8.0]:
        return 1

    plot_res = bridge.run_xfunction(
        "plotxy",
        args={"iy": "[MCPSmoke]Sheet1!(1,2)", "plot": 200},
    )
    print("plotxy:", json.dumps(plot_res, indent=2))
    if not plot_res.get("ok"):
        return 1

    cap = bridge.capture_window(width=800)
    if not cap.get("ok"):
        print("capture_window failed:", cap)
        return 1
    png_bytes = base64.b64decode(cap["image_base64"])
    if not png_bytes.startswith(b"\x89PNG"):
        print("Captured bytes do not start with PNG signature.")
        return 1
    print(f"Captured graph '{cap.get('graph')}' ({len(png_bytes)} bytes PNG).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
