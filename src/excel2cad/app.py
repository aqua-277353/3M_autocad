import queue

from excel2cad.controllers.app_controller import AppController
from excel2cad.models.config_store import ConfigStore
from excel2cad.services.logging_service import LoggingService
from excel2cad.integrations.cad_handler import CadHandler
from excel2cad.integrations.excel_handler import ExcelHandler
from excel2cad.views.app_view import AppView


def main() -> None:
    ui_queue: queue.Queue = queue.Queue()
    config = ConfigStore()
    logger = LoggingService.configure(config.log_path, ui_queue)

    excel_handler = ExcelHandler(config)
    cad_handler = CadHandler()

    view = AppView(ui_queue, active_schema=config.get_active_schema())
    controller = AppController(view, excel_handler, cad_handler, config, logger, ui_queue)
    view.set_callbacks(
        on_excel_to_cad=controller.excel_to_cad,
        on_cad_to_excel=controller.cad_to_excel,
        on_schema_change=controller.set_active_schema,
    )
    view.run()


if __name__ == "__main__":
    main()
