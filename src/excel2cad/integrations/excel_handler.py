from __future__ import annotations

import xlwings as xw

from excel2cad.models.excel_handler import ExcelHandler as BaseExcelHandler
from excel2cad.models.types import ExcelStateError, TableGrid


class ExcelHandler(BaseExcelHandler):
	def get_selected_table(self) -> TableGrid:
		app, book = self._get_single_workbook()
		sheet = book.sheets.active
		source_range = self._get_source_range(sheet, app)

		try:
			values = source_range.Value
		except Exception as exc:
			raise ExcelStateError("Unable to read selected Excel range.") from exc

		matrix = self._normalize_matrix(values)
		visible_indexes = self._get_visible_column_indexes(source_range)
		if visible_indexes:
			matrix = self._filter_visible_columns(matrix, visible_indexes)
		row_heights = self._read_row_heights(source_range, len(matrix))
		col_widths = self._read_col_widths(source_range, len(visible_indexes) if visible_indexes else (len(matrix[0]) if matrix else 0))

		origin_address = ""
		try:
			origin_address = str(source_range.Address)
		except Exception:
			origin_address = ""

		return TableGrid(
			values=matrix,
			row_heights=row_heights,
			col_widths=col_widths,
			source_name=sheet.name,
			origin_address=origin_address,
		)

	def _get_source_range(self, sheet, app):
		try:
			selection = app.api.Selection
			row_count = int(selection.Rows.Count)
			col_count = int(selection.Columns.Count)
		except Exception:
			selection = None
			row_count = 0
			col_count = 0

		if selection is not None and row_count > 1 and col_count > 1:
			return selection

		try:
			return sheet.api.UsedRange
		except Exception:
			if selection is not None:
				return selection
			raise ExcelStateError("Unable to read Excel range.")

	def write_table_to_active_sheet(self, table_grid: TableGrid) -> None:
		_, book = self._get_single_workbook()
		sheet = book.sheets.active

		try:
			active_cell = sheet.api.Application.ActiveCell
			start_row = int(active_cell.Row)
			start_col = int(active_cell.Column)
		except Exception:
			start_row = 1
			start_col = 1

		rows = len(table_grid.values)
		cols = max((len(row) for row in table_grid.values), default=0)
		if rows == 0 or cols == 0:
			raise ExcelStateError("Table is empty and cannot be written to Excel.")

		for row_index, row_values in enumerate(table_grid.values):
			for col_index, value in enumerate(row_values):
				sheet.cells(start_row + row_index, start_col + col_index).value = value

		for row_index, height in enumerate(table_grid.row_heights[:rows]):
			try:
				sheet.cells(start_row + row_index, start_col).row_height = height
			except Exception:
				continue

		for col_index, width in enumerate(table_grid.col_widths[:cols]):
			try:
				sheet.cells(start_row, start_col + col_index).column_width = width
			except Exception:
				continue

	def _normalize_matrix(self, values) -> list[list[str]]:
		if values is None:
			return [[""]]
		if not isinstance(values, (list, tuple)):
			return [["" if values is None else str(values)]]

		if values and not isinstance(values[0], (list, tuple)):
			return [["" if item is None else str(item) for item in values]]

		matrix = []
		for row in values:
			normalized_row = []
			for item in row:
				normalized_row.append("" if item is None else str(item))
			matrix.append(normalized_row)
		return matrix

	def _read_row_heights(self, selection, row_count: int) -> list[float]:
		heights = []
		try:
			rows = selection.Rows
			for index in range(1, row_count + 1):
				heights.append(float(rows.Item(index).RowHeight))
		except Exception:
			heights = [18.0] * row_count
		return heights

	def _read_col_widths(self, selection, col_count: int) -> list[float]:
		widths = []
		try:
			cols = selection.Columns
			for index in range(1, col_count + 1):
				widths.append(float(cols.Item(index).ColumnWidth))
		except Exception:
			widths = [12.0] * col_count
		return widths

	def _get_visible_column_indexes(self, selection) -> list[int]:
		visible_indexes = []
		try:
			col_count = int(selection.Columns.Count)
		except Exception:
			return visible_indexes

		for index in range(1, col_count + 1):
			if self._is_column_hidden(selection, index):
				continue
			visible_indexes.append(index)
		return visible_indexes

	def _is_column_hidden(self, selection, index: int) -> bool:
		try:
			return bool(selection.Columns.Item(index).EntireColumn.Hidden)
		except Exception:
			try:
				return bool(selection.Worksheet.Columns(index).Hidden)
			except Exception:
				return False

	def _filter_visible_columns(self, matrix: list[list[str]], visible_indexes: list[int]) -> list[list[str]]:
		filtered = []
		for row in matrix:
			filtered.append([row[index - 1] if index - 1 < len(row) else "" for index in visible_indexes])
		return filtered
