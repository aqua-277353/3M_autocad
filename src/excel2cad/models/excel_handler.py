import pywintypes
import xlwings as xw

from excel2cad.models.types import ExcelStateError


class ExcelHandler:
    def __init__(self, config) -> None:
        self.config = config

    def _get_single_workbook(self):
        try:
            apps = list(xw.apps)
        except pywintypes.com_error as exc:
            raise ExcelStateError("Excel COM error. Check Excel installation/version.") from exc
        if not apps:
            raise ExcelStateError("Excel is not running.")

        books = []
        for app in apps:
            for book in app.books:
                books.append((app, book))

        if len(books) == 0:
            raise ExcelStateError("No Excel workbook is open.")
        if len(books) > 1:
            raise ExcelStateError("Multiple workbooks are open. Close all but one.")

        app, book = books[0]
        self._ensure_ready(app)
        return app, book

    def _ensure_ready(self, app) -> None:
        try:
            ready = bool(app.api.Ready)
        except pywintypes.com_error as exc:
            raise ExcelStateError("Excel COM error. Check Excel installation/version.") from exc
        except Exception as exc:
            raise ExcelStateError("Unable to read Excel state.") from exc
        if not ready:
            raise ExcelStateError("Excel is busy or in edit mode. Finish editing and retry.")

    def get_active_sheet(self):
        _, book = self._get_single_workbook()
        return book.sheets.active

    def get_all_sheets(self):
        _, book = self._get_single_workbook()
        return list(book.sheets)

    def read_sheet_values(self, sheet) -> dict:
        layout = self.config.get_excel_layout()
        start_row = int(layout.get("start_row", 1))
        tag_col = int(layout.get("tag_col", 1))
        value_col = int(layout.get("value_col", 2))

        try:
            used = sheet.used_range
            last_row = used.last_cell.row
        except Exception:
            last_row = start_row

        values = {}
        for row in range(start_row, last_row + 1):
            tag = sheet.cells(row, tag_col).value
            if tag is None:
                continue
            tag_str = str(tag).strip()
            if not tag_str:
                continue
            value = sheet.cells(row, value_col).value
            values[tag_str] = "" if value is None else str(value)
        return values
