"""Command-line: merge Excel/CSV files into one workbook."""

from __future__ import annotations

import argparse
from pathlib import Path

from consolidate import consolidate_paths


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
    args = p.parse_args()

    for path in args.inputs:
        if not path.is_file():
            raise SystemExit(f"Not a file: {path}")

    n = consolidate_paths(args.inputs, args.output)
    print(f"Wrote {n} sheet(s) to {args.output.resolve()}")


if __name__ == "__main__":
    main()
