"""Entry point for NextGenAI — Excel Contact Extractor."""

from __future__ import annotations

import logging
import sys

from PySide6.QtWidgets import QApplication

from src import __app_name__, __organization__
from src.ui.main_window import MainWindow
from src.utils.logger import QtLogEmitter, setup_logging


def main() -> int:
    """Initialize logging, Qt application, and main dashboard window."""
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setApplicationName(__app_name__)
    app.setOrganizationName(__organization__)

    log_emitter = QtLogEmitter()
    log_path = setup_logging(emitter=log_emitter)
    logging.getLogger(__name__).info("Logging initialized at %s", log_path)

    window = MainWindow(log_emitter=log_emitter)
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
