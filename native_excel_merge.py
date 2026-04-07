"""Native Excel merge via xlwings (uses Excel app for true sheet copy)."""

from __future__ import annotations

from pathlib import Path
from typing import Iterable


def merge_with_excel_native(paths: Iterable[str | Path], output_path: str | Path) -> int:
    """
    Merge workbooks by copying sheets with Excel itself.

    This preserves formatting/formulas far better than parser-based libraries.
    Requires Microsoft Excel + xlwings on the machine running this code.
    """
    try:
        import xlwings as xw
    except Exception as exc:  # pragma: no cover
        raise RuntimeError(
            "Excel native mode requires 'xlwings' and Microsoft Excel installed."
        ) from exc

    files = [Path(p) for p in paths]
    for path in files:
        if not path.is_file():
            raise ValueError(f"Not a file: {path}")

    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False
    count = 0

    try:
        dst_book = app.books.add()
        default_sheet = dst_book.sheets[0]

        used_names: set[str] = set()
        for file_path in files:
            src_book = app.books.open(str(file_path), read_only=True)
            try:
                for sheet in src_book.sheets:
                    sheet.api.Copy(After=dst_book.sheets[-1].api)
                    copied = dst_book.sheets[-1]

                    base = f"{file_path.stem}_{sheet.name}"[:31]
                    name = base or "Sheet"
                    i = 1
                    while name in used_names:
                        suffix = f"_{i}"
                        name = (base[: 31 - len(suffix)] + suffix)[:31]
                        i += 1
                    copied.name = name
                    used_names.add(name)
                    count += 1
            finally:
                src_book.close()

        if count == 0:
            raise ValueError("No worksheets found in input files.")

        if any(s.name == default_sheet.name for s in dst_book.sheets):
            default_sheet.delete()

        dst_book.save(str(output_path))
        dst_book.close()
        return count
    finally:
        app.quit()
