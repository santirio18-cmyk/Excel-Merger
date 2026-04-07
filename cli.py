"""Command-line: merge Excel/CSV files into one workbook."""

from __future__ import annotations

import argparse
from pathlib import Path

from consolidate import consolidate_paths
from native_excel_merge import merge_with_excel_native


def main() -> None:
    p = argparse.ArgumentParser(
        description="Merge Excel/CSV files into one workbook."
    )
    p.add_argument(
        "inputs",
        nargs="+",
        type=Path,
        help="Input .xlsx / .xls / .csv files",
    )
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("consolidated.xlsx"),
        help="Output path (default: consolidated.xlsx)",
    )
    p.add_argument(
        "--align",
        choices=["none", "left", "center", "right"],
        default="none",
        help="Optionally force alignment on all non-empty cells.",
    )
    p.add_argument(
        "--engine",
        choices=["python", "excel_native_local"],
        default="python",
        help="Use excel_native_local only on machines with Microsoft Excel installed.",
    )
    args = p.parse_args()

    for path in args.inputs:
        if not path.is_file():
            raise SystemExit(f"Not a file: {path}")

    if args.engine == "excel_native_local":
        n = merge_with_excel_native(args.inputs, args.output)
    else:
        n = consolidate_paths(args.inputs, args.output, align_mode=args.align)
    print(f"Wrote {n} sheet(s) to {args.output.resolve()}")


if __name__ == "__main__":
    main()
