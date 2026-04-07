"""Merge Excel/CSV inputs into one workbook (one output sheet per source sheet or CSV)."""

from __future__ import annotations

import io
import re
from copy import copy
from pathlib import Path
from typing import BinaryIO, Iterable

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment
from openpyxl.utils.dataframe import dataframe_to_rows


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


def _read_all_bytes(stream: BinaryIO) -> bytes:
    pos = getattr(stream, "tell", lambda: 0)()
    try:
        stream.seek(0)
        return stream.read()
    finally:
        try:
            stream.seek(pos)
        except OSError:
            pass


def _clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """
    Fix pandas read_excel quirks: blank header columns become 'Unnamed: N';
    NaN should export as empty cells, not the text 'nan'.
    """
    df = df.copy()
    new_cols: list = []
    for col in df.columns:
        s = str(col)
        if s.startswith("Unnamed") or s in ("nan", "NaN", "None"):
            new_cols.append("")
        else:
            new_cols.append(col)
    df.columns = new_cols
    return df.where(pd.notna(df), None)


def _append_dataframe_sheet(wb: Workbook, df: pd.DataFrame, title: str) -> None:
    """Write a dataframe to a new sheet (values only; no cell borders)."""
    ws = wb.create_sheet(title)
    for row in dataframe_to_rows(df, index=False, header=True):
        out = []
        for v in row:
            if v is None or (isinstance(v, float) and pd.isna(v)):
                out.append(None)
            else:
                out.append(v)
        ws.append(out)


def _copy_sheet_preserving_openpyxl(src_ws, dest_wb: Workbook, title: str) -> None:
    """
    Copy one worksheet: values, formulas (not calculated results), styles,
    merges, validation, conditional formatting, filters, hyperlinks, comments.
    Does not copy charts, images, or drawing objects (openpyxl limitation).
    """
    dest_ws = dest_wb.create_sheet(title)

    if src_ws.sheet_format is not None:
        dest_ws.sheet_format = copy(src_ws.sheet_format)
    if src_ws.sheet_properties is not None:
        dest_ws.sheet_properties = copy(src_ws.sheet_properties)
    if src_ws.page_margins is not None:
        dest_ws.page_margins = copy(src_ws.page_margins)
    if src_ws.page_setup is not None:
        dest_ws.page_setup = copy(src_ws.page_setup)

    dest_ws.sheet_state = src_ws.sheet_state
    dest_ws.freeze_panes = src_ws.freeze_panes

    try:
        dest_ws.protection = copy(src_ws.protection)
    except Exception:
        pass

    for col_letter, dim in src_ws.column_dimensions.items():
        if dim is not None and dim.width is not None:
            dest_ws.column_dimensions[col_letter].width = dim.width

    for idx, dim in src_ws.row_dimensions.items():
        if dim is not None and dim.height is not None:
            dest_ws.row_dimensions[idx].height = dim.height

    max_row = src_ws.max_row or 1
    max_col = src_ws.max_column or 1
    for row in src_ws.iter_rows(
        min_row=1,
        max_row=max_row,
        min_col=1,
        max_col=max_col,
    ):
        for cell in row:
            dest_cell = dest_ws.cell(row=cell.row, column=cell.column)
            dest_cell.value = cell.value
            if cell.has_style:
                dest_cell.font = copy(cell.font)
                dest_cell.border = copy(cell.border)
                dest_cell.fill = copy(cell.fill)
                dest_cell.number_format = cell.number_format
                dest_cell.protection = copy(cell.protection)
                dest_cell.alignment = copy(cell.alignment)
            if cell.hyperlink:
                try:
                    dest_cell.hyperlink = copy(cell.hyperlink)
                except Exception:
                    pass
            if cell.comment:
                try:
                    dest_cell.comment = copy(cell.comment)
                except Exception:
                    pass

    for merged_range in src_ws.merged_cells.ranges:
        dest_ws.merge_cells(str(merged_range))

    if src_ws.auto_filter and src_ws.auto_filter.ref:
        try:
            dest_ws.auto_filter = copy(src_ws.auto_filter)
        except Exception:
            pass

    for cf in src_ws.conditional_formatting:
        for rule in cf.cfRule:
            try:
                dest_ws.conditional_formatting.add(str(cf.sqref), copy(rule))
            except Exception:
                pass

    for dv in src_ws.data_validations.dataValidation:
        try:
            dest_ws.data_validations.append(copy(dv))
        except Exception:
            pass


def _apply_alignment(wb: Workbook, mode: str) -> None:
    """Apply a consistent alignment to non-empty cells across all sheets."""
    horizontal_map = {"left": "left", "center": "center", "right": "right"}
    horizontal = horizontal_map.get(mode, "left")
    for ws in wb.worksheets:
        for row in ws.iter_rows(
            min_row=1,
            max_row=ws.max_row or 1,
            min_col=1,
            max_col=ws.max_column or 1,
        ):
            for cell in row:
                if cell.value is None:
                    continue
                current = cell.alignment or Alignment()
                cell.alignment = Alignment(
                    horizontal=horizontal,
                    vertical=current.vertical or "center",
                    wrap_text=current.wrap_text,
                    text_rotation=current.text_rotation,
                    shrink_to_fit=current.shrink_to_fit,
                    indent=current.indent,
                )


def _blank_unnamed_headers(wb: Workbook) -> None:
    """Replace placeholder header labels like 'Unnamed: 0' with blank."""
    for ws in wb.worksheets:
        max_col = ws.max_column or 1
        for col in range(1, max_col + 1):
            cell = ws.cell(row=1, column=col)
            if isinstance(cell.value, str) and cell.value.startswith("Unnamed:"):
                cell.value = ""


def consolidate_streams(
    files: Iterable[tuple[str, BinaryIO]],
    output_path: str | Path,
    align_mode: str = "none",
) -> int:
    """
    Read each (filename, file-like) pair; write one workbook with all sheets.

    **``.xlsx`` / ``.xlsm`` (recommended):** Copies cell content as stored in the file:
    **formulas stay formulas** (``data_only=False``), plus styles, merges,
    conditional formatting, data validation, auto-filters, hyperlinks, and comments.
    External workbook links are loaded (``keep_links=True``) but may not resolve if
    the linked file is not present. **Macros (VBA) are not written** to the output
    ``.xlsx`` file. Charts, images, and shapes are **not** copied (openpyxl does not
    round-trip those reliably).

    **``.xls`` / ``.csv``:** Not full Excel; we read via pandas — **formulas become
    values or are lost**, formatting is not preserved. Prefer **Save As .xlsx** in
    Excel for a true merge.

    Returns the number of sheets written.
    """
    output_path = Path(output_path)
    used_names: set[str] = set()
    count = 0

    wb = Workbook()
    wb.remove(wb.active)

    for filename, stream in files:
        try:
            data = _read_all_bytes(stream)
            path = Path(filename)
            stem = path.stem
            suffix = path.suffix.lower()

            if suffix == ".csv":
                df = pd.read_csv(io.BytesIO(data), encoding="utf-8-sig")
                df = _clean_dataframe(df)
                title = _unique_name(stem, used_names)
                _append_dataframe_sheet(wb, df, title)
                count += 1
                continue

            if suffix in (".xlsx", ".xlsm"):
                load_kw: dict = {"data_only": False, "keep_links": True}
                if suffix == ".xlsm":
                    load_kw["keep_vba"] = True
                src_wb = load_workbook(io.BytesIO(data), **load_kw)
                for sheet_name in src_wb.sheetnames:
                    src_ws = src_wb[sheet_name]
                    label = f"{stem}_{sheet_name}" if sheet_name else stem
                    title = _unique_name(label, used_names)
                    _copy_sheet_preserving_openpyxl(src_ws, wb, title)
                    count += 1
                continue

            if suffix == ".xls":
                xl = pd.ExcelFile(io.BytesIO(data))
                for sheet_name in xl.sheet_names:
                    df = pd.read_excel(xl, sheet_name=sheet_name)
                    df = _clean_dataframe(df)
                    label = f"{stem}_{sheet_name}" if sheet_name else stem
                    title = _unique_name(label, used_names)
                    _append_dataframe_sheet(wb, df, title)
                    count += 1
                continue

            xl = pd.ExcelFile(io.BytesIO(data))
            for sheet_name in xl.sheet_names:
                df = pd.read_excel(xl, sheet_name=sheet_name)
                df = _clean_dataframe(df)
                label = f"{stem}_{sheet_name}" if sheet_name else stem
                title = _unique_name(label, used_names)
                _append_dataframe_sheet(wb, df, title)
                count += 1

        except Exception as exc:  # pragma: no cover - depends on user files
            raise ValueError(f"Could not read file: {filename}") from exc

    if count == 0:
        raise ValueError("No readable sheets found in uploaded files.")

    _blank_unnamed_headers(wb)

    if align_mode != "none":
        _apply_alignment(wb, align_mode)

    wb.save(output_path)
    return count


def consolidate_paths(
    paths: Iterable[str | Path],
    output_path: str | Path,
    align_mode: str = "none",
) -> int:
    """Same as consolidate_streams but from disk paths."""
    paths = list(paths)
    streams: list[tuple[str, BinaryIO]] = []
    try:
        for p in paths:
            path = Path(p)
            f = path.open("rb")
            streams.append((path.name, f))
        return consolidate_streams(streams, output_path, align_mode=align_mode)
    finally:
        for _, f in streams:
            f.close()
