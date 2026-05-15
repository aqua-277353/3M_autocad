import logging
from logging.handlers import RotatingFileHandler


class QueueLogHandler(logging.Handler):
    def __init__(self, ui_queue) -> None:
        super().__init__()
        self.ui_queue = ui_queue

    def emit(self, record) -> None:
        try:
            message = self.format(record)
            self.ui_queue.put(("log", message))
        except Exception:
            pass


class LoggingService:
    @staticmethod
    def configure(log_path, ui_queue):
        logger = logging.getLogger("excel2cad")
        logger.setLevel(logging.INFO)
        logger.handlers.clear()
        logger.propagate = False

        formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")

        file_handler = RotatingFileHandler(
            log_path,
            maxBytes=2 * 1024 * 1024,
            backupCount=3,
            encoding="utf-8",
        )
        file_handler.setFormatter(formatter)
        logger.addHandler(file_handler)

        ui_handler = QueueLogHandler(ui_queue)
        ui_handler.setFormatter(formatter)
        logger.addHandler(ui_handler)

        logger.info("Logger initialized.")
        return logger
