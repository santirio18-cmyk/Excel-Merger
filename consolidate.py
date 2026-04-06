"""Merge Excel/CSV inputs into one workbook (one output sheet per source sheet or CSV)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import BinaryIO, Iterable, Iterator

import pandas as pd


def _sanitize_sheet_name(name: str, max_len: int = 31) -> str:
    """Excel sheet names: max 31 chars, cannot contain : \\ / ? * [ ]."""
    invalid = r'[:\\/?*\[\]]'
    cleaned = re.sub(invalid, "_", str(name).strip()) or "Sheet"
    return cleaned[:max_len]


def _unique_name(base: str, used: set[str]) -> str:
    name = _sanitize_sheet_name(base)
    if name not in used:
        used.add(name)
        return name
    i = 1
    while True:
        suffix = f"_{i}"
        truncated = _sanitize_sheet_name(base[: 31 - len(suffix)] + suffix)
        if truncated not in used:
            used.add(truncated)
            return truncated
        i += 1


def _iter_tables(filename: str, stream: BinaryIO) -> Iterator[tuple[str, pd.DataFrame]]:
    """Yield (label, dataframe) for each logical table in the file."""
    path = Path(filename)
    stem = path.stem
    suffix = path.suffix.lower()

    if suffix == ".csv":
        df = pd.read_csv(stream, encoding="utf-8-sig")
        yield stem, df
        return

    xl = pd.ExcelFile(stream)
    for sheet_name in xl.sheet_names:
        df = pd.read_excel(xl, sheet_name=sheet_name)
        label = f"{stem}_{sheet_name}" if sheet_name else stem
        yield label, df


def consolidate_streams(
    files: Iterable[tuple[str, BinaryIO]],
    output_path: str | Path,
) -> int:
    """
    Read each (filename, file-like) pair; write one workbook with all sheets.

    CSV files become one sheet each (name = file stem). Excel files keep every
    sheet as ``{stem}_{sheet}``. Names are unique and Excel-safe.

    Returns the number of sheets written.
    """
    output_path = Path(output_path)
    used_names: set[str] = set()
    count = 0

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for filename, stream in files:
            for label, df in _iter_tables(filename, stream):
                out_name = _unique_name(label, used_names)
                df.to_excel(writer, sheet_name=out_name, index=False)
                count += 1

    return count


def consolidate_paths(paths: Iterable[str | Path], output_path: str | Path) -> int:
    """Same as consolidate_streams but from disk paths."""
    paths = list(paths)
    streams: list[tuple[str, BinaryIO]] = []
    try:
        for p in paths:
            path = Path(p)
            f = path.open("rb")
            streams.append((path.name, f))
        return consolidate_streams(streams, output_path)
    finally:
        for _, f in streams:
            f.close()
