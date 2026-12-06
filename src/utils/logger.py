"""Application logging setup with rotating file output and Qt UI forwarding."""

from __future__ import annotations

import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path

from PySide6.QtCore import QObject, Signal

from src.utils.config import get_app_data_dir


class QtLogEmitter(QObject):
    """Qt signal emitter bridging Python logging to the UI log viewer."""

    log_message = Signal(str, str)


class QtLogHandler(logging.Handler):
    """Logging handler emitting formatted records via QtLogEmitter."""

    def __init__(self, emitter: QtLogEmitter) -> None:
        super().__init__()
        self.emitter = emitter

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self.format(record)
            self.emitter.log_message.emit(record.levelname, msg)
        except RuntimeError:
            # Widget/emitter may already be destroyed on shutdown
            pass


def setup_logging(emitter: QtLogEmitter | None = None) -> Path:
    """Configure root logger with rotating file handler and optional Qt handler."""
    log_dir = get_app_data_dir() / "logs"
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / "nextgenai_extractor.log"

    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)

    formatter = logging.Formatter(
        "%(asctime)s | %(levelname)-7s | %(name)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # Avoid duplicate handlers if called more than once
    if not any(isinstance(h, RotatingFileHandler) for h in root_logger.handlers):
        file_handler = RotatingFileHandler(
            log_file, maxBytes=2 * 1024 * 1024, backupCount=3, encoding="utf-8"
        )
        file_handler.setFormatter(formatter)
        root_logger.addHandler(file_handler)

    if emitter is not None and not any(isinstance(h, QtLogHandler) for h in root_logger.handlers):
        qt_handler = QtLogHandler(emitter)
        qt_handler.setFormatter(
            logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", datefmt="%H:%M:%S")
        )
        root_logger.addHandler(qt_handler)

    return log_file
