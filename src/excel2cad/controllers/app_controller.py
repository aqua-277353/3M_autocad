import threading

from excel2cad.models.types import CadStateError, ExcelStateError, SchemaValidationError
from excel2cad.schemas.registry import get_schema
from excel2cad.utils.threading_utils import run_with_com


class AppController:
    def __init__(self, view, excel_handler, cad_handler, config, logger, ui_queue) -> None:
        self.view = view
        self.excel_handler = excel_handler
        self.cad_handler = cad_handler
        self.config = config
        self.logger = logger
        self.ui_queue = ui_queue

    def excel_to_cad(self) -> None:
        self._run_async(self._excel_to_cad)

    def cad_to_excel(self) -> None:
        self._run_async(self._cad_to_excel)

    def set_active_schema(self, schema_name: str) -> None:
        self.config.set_active_schema(schema_name)
        self.logger.info("Active table type set to '%s'.", schema_name)

    def _excel_to_cad(self) -> None:
        schema_name = self.config.get_active_schema()
        schema = get_schema(schema_name, self.config.get_schema_options(schema_name))
        table_grid = self.excel_handler.get_selected_table()
        schema.validate_table_grid(table_grid)
        normalized = schema.normalize_table_grid(table_grid)
        scale = self.view.get_table_scale()
        created = self.cad_handler.create_table_from_grid(normalized, scale=scale)
        row_count = len(normalized.values)
        col_count = max((len(row) for row in normalized.values), default=0)
        self.logger.info(
            "Excel -> CAD completed for '%s' from %s (%d row(s) x %d column(s)) with scale %.3f. Created %d text items.",
            normalized.source_name or schema_name,
            normalized.origin_address or "selected range",
            row_count,
            col_count,
            scale,
            created,
        )

    def _cad_to_excel(self) -> None:
        schema_name = self.config.get_active_schema()
        schema = get_schema(schema_name, self.config.get_schema_options(schema_name))
        table_grid = self.cad_handler.read_selected_table()
        schema.validate_table_grid(table_grid)
        normalized = schema.normalize_table_grid(table_grid)
        self.excel_handler.write_table_to_active_sheet(normalized)
        self.logger.info(
            "CAD -> Excel completed for '%s' with %d row(s) and %d column(s).",
            normalized.source_name or schema_name,
            len(normalized.values),
            max((len(row) for row in normalized.values), default=0),
        )

    def _run_async(self, func) -> None:
        thread = threading.Thread(target=self._worker, args=(func,), daemon=True)
        thread.start()

    def _worker(self, func) -> None:
        try:
            run_with_com(func)
        except (ExcelStateError, CadStateError, SchemaValidationError) as exc:
            self.logger.error(str(exc))
        except Exception as exc:
            self.logger.exception("Unexpected error: %s", exc)
