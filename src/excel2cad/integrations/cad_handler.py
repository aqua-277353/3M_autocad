from __future__ import annotations

import math

import pywintypes
import win32com.client

from excel2cad.models.cad_handler import CadHandler as BaseCadHandler
from excel2cad.models.types import CadStateError, TableGrid
from excel2cad.utils.table_geometry import point_in_rect, unique_sorted


class CadHandler(BaseCadHandler):
	def create_table_from_grid(self, table_grid: TableGrid, scale: float = 1.0) -> int:
		app, doc = self.connect()
		space = self._get_active_space(doc)
		point = self._get_insertion_point(doc)

		x0 = float(point[0])
		y0 = float(point[1])
		row_heights = [float(value) for value in (table_grid.row_heights or [18.0] * len(table_grid.values))]
		col_widths = [float(value) for value in (table_grid.col_widths or [20.0] * max((len(row) for row in table_grid.values), default=0))]

		if not row_heights:
			row_heights = [18.0] * len(table_grid.values)
		if not col_widths:
			col_widths = [20.0] * max((len(row) for row in table_grid.values), default=0)

		scaled_row_heights = [height * scale for height in row_heights]
		scaled_col_widths = [width * scale for width in col_widths]

		x_positions = [x0]
		for width in scaled_col_widths:
			x_positions.append(x_positions[-1] + width)

		y_positions = [y0]
		for height in scaled_row_heights:
			y_positions.append(y_positions[-1] - height)

		created_count = 0
		for row_index in range(len(table_grid.values)):
			for col_index in range(len(x_positions) - 1):
				x1 = x_positions[col_index]
				x2 = x_positions[col_index + 1]
				y1 = y_positions[row_index]
				y2 = y_positions[row_index + 1]
				self._add_line(space, (x1, y1, 0.0), (x2, y1, 0.0))
				self._add_line(space, (x1, y2, 0.0), (x2, y2, 0.0))
				self._add_line(space, (x1, y1, 0.0), (x1, y2, 0.0))
				if col_index == len(x_positions) - 2:
					self._add_line(space, (x2, y1, 0.0), (x2, y2, 0.0))

				value = ""
				if row_index < len(table_grid.values) and col_index < len(table_grid.values[row_index]):
					value = table_grid.values[row_index][col_index]
				if value:
					self._add_text(space, str(value), ((x1 + x2) * 0.5, (y1 + y2) * 0.5, 0.0), min(abs(y1 - y2), 10.0))
					created_count += 1

		return created_count

	def read_selected_table(self) -> TableGrid:
		_, doc = self.connect()
		selection = self._pick_selection(doc)
		if not selection:
			raise CadStateError("No CAD objects selected. Select table lines and text first.")

		line_points = []
		text_items = []
		for obj in selection:
			try:
				name = str(getattr(obj, "ObjectName", ""))
			except Exception:
				name = ""

			if name in ("AcDbLine", "AcDbPolyline"):
				start, end = self._get_curve_points(obj)
				line_points.append(start)
				line_points.append(end)
			elif name in ("AcDbText", "AcDbMText"):
				text_items.append(self._get_text_item(obj))

		if not line_points and not text_items:
			raise CadStateError("Selected CAD content is empty or unsupported.")

		x_coords = unique_sorted(point[0] for point in line_points) if line_points else []
		y_coords = unique_sorted(point[1] for point in line_points) if line_points else []

		if len(x_coords) < 2 or len(y_coords) < 2:
			return TableGrid(
				values=[[item[2] for item in text_items] or [""]],
				row_heights=[18.0],
				col_widths=[20.0],
				source_name="CAD",
			)

		row_count = len(y_coords) - 1
		col_count = len(x_coords) - 1
		values = [["" for _ in range(col_count)] for _ in range(row_count)]

		for x, y, text in text_items:
			for row_index in range(row_count):
				y1 = y_coords[row_index]
				y2 = y_coords[row_index + 1]
				if not (min(y1, y2) <= y <= max(y1, y2)):
					continue
				for col_index in range(col_count):
					x1 = x_coords[col_index]
					x2 = x_coords[col_index + 1]
					if point_in_rect((x, y), x1, y1, x2, y2):
						values[row_count - 1 - row_index][col_index] = text
						break

		row_heights = [abs(y_coords[index + 1] - y_coords[index]) for index in range(row_count)]
		col_widths = [abs(x_coords[index + 1] - x_coords[index]) for index in range(col_count)]
		row_heights.reverse()

		return TableGrid(values=values, row_heights=row_heights, col_widths=col_widths, source_name="CAD")

	def _get_active_space(self, doc):
		try:
			active_space = int(getattr(doc, "ActiveSpace", 0))
		except Exception:
			active_space = 0
		return doc.PaperSpace if active_space == 1 else doc.ModelSpace

	def _get_insertion_point(self, doc):
		try:
			point = doc.Utility.GetPoint(None, "Select insertion point: ")
			return float(point[0]), float(point[1]), float(point[2] if len(point) > 2 else 0.0)
		except Exception:
			return 0.0, 0.0, 0.0

	def _add_line(self, space, start_point, end_point):
		try:
			return space.AddLine(win32com.client.VARIANT(pywintypes.VT_ARRAY | pywintypes.VT_R8, start_point), win32com.client.VARIANT(pywintypes.VT_ARRAY | pywintypes.VT_R8, end_point))
		except Exception:
			return None

	def _add_text(self, space, text, point, height):
		try:
			return space.AddText(text, win32com.client.VARIANT(pywintypes.VT_ARRAY | pywintypes.VT_R8, point), height)
		except Exception:
			return None

	def _pick_selection(self, doc):
		try:
			selection_sets = doc.SelectionSets
		except Exception as exc:
			raise CadStateError("Unable to access AutoCAD selection sets.") from exc

		name = "Excel2Cad_TableSelect"
		try:
			for item in selection_sets:
				if getattr(item, "Name", "") == name:
					item.Delete()
		except Exception:
			pass

		try:
			selection = selection_sets.Add(name)
			selection.SelectOnScreen()
			items = [selection.Item(index) for index in range(selection.Count)]
		except Exception as exc:
			raise CadStateError("Selection cancelled or unsupported in AutoCAD.") from exc
		finally:
			try:
				selection.Delete()
			except Exception:
				pass
		return items

	def _get_curve_points(self, obj):
		try:
			start = obj.StartPoint
			end = obj.EndPoint
			return (float(start[0]), float(start[1])), (float(end[0]), float(end[1]))
		except Exception:
			return (0.0, 0.0), (0.0, 0.0)

	def _get_text_item(self, obj):
		try:
			point = obj.InsertionPoint
			x = float(point[0])
			y = float(point[1])
		except Exception:
			x = 0.0
			y = 0.0

		try:
			text = str(obj.TextString)
		except Exception:
			text = ""
		return x, y, text
