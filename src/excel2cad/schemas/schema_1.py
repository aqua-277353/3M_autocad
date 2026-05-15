from excel2cad.models.types import SchemaValidationError, TableGrid
from excel2cad.schemas.base import TableSchema


class Schema1(TableSchema):
    name = "schema_1"

    header_keywords = ("STT", "BLOCK LOCATION", "FULL", "Y", "R", "B")

    def __init__(self, options: dict | None = None) -> None:
        options = options or {}
        self.min_rows = int(options.get("min_rows", 1))
        self.min_columns = int(options.get("min_columns", 1))

    def validate_table_grid(self, table_grid: TableGrid) -> None:
        values = table_grid.values if table_grid else []
        if not values:
            raise SchemaValidationError("Table is empty and cannot be processed by schema_1.")

        row_count = len(values)
        col_count = max((len(row) for row in values), default=0)
        if row_count < self.min_rows or col_count < self.min_columns:
            raise SchemaValidationError(
                f"Table has too few rows or columns for schema_1 (min rows={self.min_rows}, min columns={self.min_columns})."
            )

        has_content = any(str(cell).strip() for row in values for cell in row)
        if not has_content:
            raise SchemaValidationError("Table contains only empty cells for schema_1.")

        if not self._has_expected_header_block(values):
            raise SchemaValidationError(
                "Schema1 expects the panel schedule layout with headers like STT, BLOCK LOCATION, Full, R, Y, and B."
            )

    def normalize_table_grid(self, table_grid: TableGrid) -> TableGrid:
        values = [list(row) for row in table_grid.values]
        max_cols = max((len(row) for row in values), default=0)
        if max_cols == 0:
            return table_grid

        normalized_values = []
        for row in values:
            normalized_row = ["" if value is None else str(value) for value in row]
            if len(normalized_row) < max_cols:
                normalized_row.extend([""] * (max_cols - len(normalized_row)))
            normalized_values.append(normalized_row)

        row_heights = list(table_grid.row_heights)
        if row_heights and len(row_heights) < len(normalized_values):
            row_heights.extend([row_heights[-1]] * (len(normalized_values) - len(row_heights)))

        col_widths = list(table_grid.col_widths)
        if col_widths and len(col_widths) < max_cols:
            col_widths.extend([col_widths[-1]] * (max_cols - len(col_widths)))

        return TableGrid(
            values=normalized_values,
            row_heights=row_heights,
            col_widths=col_widths,
            source_name=table_grid.source_name,
            origin_address=table_grid.origin_address,
        )

    def _has_expected_header_block(self, values: list[list[str]]) -> bool:
        header_rows = values[: min(len(values), 6)]
        has_location_header = False
        has_phase_header = False

        for row in header_rows:
            normalized = {str(cell).strip().upper() for cell in row if str(cell).strip()}
            if "STT" in normalized or "BLOCK LOCATION" in normalized:
                has_location_header = True
            if {"FULL", "Y"}.issubset(normalized):
                has_phase_header = True

        return has_location_header and has_phase_header
