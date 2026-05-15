"""Read every worksheet from the active Excel workbook and expand each UsedRange into cells.

This script is read-only. It does not modify the workbook.
"""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
import sys
import traceback


def _normalize_2d(values) -> list[list[str]]:
    if values is None:
        return [[]]
    if not isinstance(values, (list, tuple)):
        return [["" if values is None else str(values)]]
    if values and not isinstance(values[0], (list, tuple)):
        return [["" if item is None else str(item) for item in values]]
    matrix: list[list[str]] = []
    for row in values:
        matrix.append(["" if item is None else str(item) for item in row])
    return matrix


def _get_used_range(sheet):
    try:
        return sheet.api.UsedRange
    except Exception:
        return None


def _column_letter(index: int) -> str:
    letters = ""
    while index > 0:
        index, remainder = divmod(index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def _is_column_hidden(range_object, index: int) -> bool:
    try:
        return bool(range_object.Columns.Item(index).EntireColumn.Hidden)
    except Exception:
        try:
            return bool(range_object.Worksheet.Columns(index).Hidden)
        except Exception:
            return False


def _get_visible_column_indexes(range_object) -> tuple[list[int], list[int]]:
    try:
        column_count = int(range_object.Columns.Count)
    except Exception:
        return [], []

    visible_indexes: list[int] = []
    hidden_indexes: list[int] = []
    for index in range(1, column_count + 1):
        if _is_column_hidden(range_object, index):
            hidden_indexes.append(index)
            continue
        visible_indexes.append(index)
    return visible_indexes, hidden_indexes


def _render_sheet(sheet) -> list[str]:
    lines: list[str] = []
    used_range = _get_used_range(sheet)
    if used_range is None:
        lines.append("- UsedRange: <unavailable>")
        return lines

    try:
        address = str(used_range.Address)
    except Exception:
        address = "<unknown>"

    try:
        row_count = int(used_range.Rows.Count)
    except Exception:
        row_count = 0

    try:
        col_count = int(used_range.Columns.Count)
    except Exception:
        col_count = 0

    lines.append(f"- UsedRange: {address}")
    lines.append(f"- Size: {row_count} row(s) x {col_count} column(s)")

    visible_indexes, hidden_indexes = _get_visible_column_indexes(used_range)
    if hidden_indexes:
        hidden_labels = ", ".join(f"{_column_letter(index)}({index})" for index in hidden_indexes)
        lines.append(f"- Hidden columns skipped: {hidden_labels}")
    else:
        lines.append("- Hidden columns skipped: none")

    try:
        values = used_range.Value
    except Exception as exc:
        lines.append(f"- Value read error: {exc}")
        return lines

    matrix = _normalize_2d(values)
    if visible_indexes:
        filtered_matrix: list[list[str]] = []
        for row in matrix:
            filtered_matrix.append([row[index - 1] if index - 1 < len(row) else "" for index in visible_indexes])
        matrix = filtered_matrix

    lines.append("- Cells:")
    for row_index, row in enumerate(matrix, start=1):
        row_parts = []
        for col_index, cell in enumerate(row, start=1):
            row_parts.append(f"R{row_index}C{col_index}={cell}")
        lines.append("  - " + " | ".join(row_parts))

    return lines


def _print_lines(lines: list[str]) -> None:
    for line in lines:
        print(line)


def _get_active_book(app):
    try:
        return app.books.active
    except Exception:
        return None


def _get_active_sheet(book):
    try:
        return book.sheets.active
    except Exception:
        return None


def main() -> Path:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

    import xlwings as xw

    apps = list(xw.apps)
    if not apps:
        raise RuntimeError("Excel is not running.")

    app = apps[0]
    if not app.books:
        raise RuntimeError("No workbook is open in Excel.")

    book = _get_active_book(app)
    if book is None:
        raise RuntimeError("No active workbook is open in Excel.")

    sheet = _get_active_sheet(book)
    if sheet is None:
        raise RuntimeError("No active sheet is open in the active workbook.")

    report_dir = Path(__file__).resolve().parent / "out"
    report_dir.mkdir(parents=True, exist_ok=True)
    report_path = report_dir / f"excel_read_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.md"

    lines = [
        "# Excel Sheet Read Report",
        "",
        f"- Workbook: {getattr(book, 'name', '<unknown>')}",
        f"- Active sheet: {sheet.name}",
        "",
    ]

    lines.append(f"## Active Sheet: {sheet.name}")
    try:
        lines.extend(_render_sheet(sheet))
    except Exception as exc:
        lines.append(f"- Sheet read error: {exc}")
        lines.append(traceback.format_exc())
    lines.append("")

    _print_lines(lines)
    report_path.write_text("\n".join(lines), encoding="utf-8")
    return report_path


if __name__ == "__main__":
    output = main()
    print(output)
