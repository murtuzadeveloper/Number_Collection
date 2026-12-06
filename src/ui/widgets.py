"""Custom PySide6 widgets and virtualized table model."""

from __future__ import annotations

from collections.abc import Sequence
from pathlib import Path
from typing import Any

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QDragEnterEvent, QDragLeaveEvent, QDropEvent
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)

from src.core.file_loader import SUPPORTED_EXTENSIONS


class DropZoneWidget(QFrame):
    """Drag-and-drop file upload zone supporting .xlsx, .xls, and .csv files."""

    file_dropped = Signal(str)
    browse_clicked = Signal()
    preview_clicked = Signal()

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("DropZone")
        self.setAcceptDrops(True)
        self.setProperty("dragActive", False)
        self.setMinimumHeight(180)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.MinimumExpanding)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(10)

        self.title_label = QLabel("Drag & drop Excel or CSV file here")
        self.title_label.setObjectName("DropTitle")
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.subtitle_label = QLabel(
            "Supports .xlsx, .xls, and .csv • Large files supported • 100% local"
        )
        self.subtitle_label.setObjectName("MutedText")
        self.subtitle_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        self.file_info_label = QLabel("No file selected")
        self.file_info_label.setObjectName("FilePill")
        self.file_info_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.file_info_label.setWordWrap(True)
        self.file_info_label.setMinimumHeight(34)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        btn_row.addStretch()

        self.browse_btn = QPushButton("Upload Excel / CSV")
        self.browse_btn.setObjectName("PrimaryBtn")
        self.browse_btn.setMinimumHeight(36)
        self.browse_btn.setMinimumWidth(160)
        self.browse_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.browse_btn.clicked.connect(self.browse_clicked.emit)

        self.preview_btn = QPushButton("Preview File")
        self.preview_btn.setMinimumHeight(36)
        self.preview_btn.setMinimumWidth(120)
        self.preview_btn.setEnabled(False)
        self.preview_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.preview_btn.clicked.connect(self.preview_clicked.emit)

        btn_row.addWidget(self.browse_btn)
        btn_row.addWidget(self.preview_btn)
        btn_row.addStretch()

        layout.addWidget(self.title_label)
        layout.addWidget(self.subtitle_label)
        layout.addWidget(self.file_info_label)
        layout.addLayout(btn_row)

    def set_file_summary(self, file_name: str, total_records: int, size_bytes: int) -> None:
        size_kb = size_bytes / 1024.0
        size_str = f"{size_kb / 1024.0:.2f} MB" if size_kb >= 1024 else f"{size_kb:.1f} KB"
        self.file_info_label.setText(
            f"File: {file_name}   |   Records: {total_records:,}   |   Size: {size_str}"
        )
        self.preview_btn.setEnabled(True)

    def set_loading_state(self, file_name: str) -> None:
        self.file_info_label.setText(f"Loading {file_name}...")
        self.preview_btn.setEnabled(False)

    def _set_drag_active(self, active: bool) -> None:
        self.setProperty("dragActive", active)
        self.style().unpolish(self)
        self.style().polish(self)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        mime = event.mimeData()
        if mime.hasUrls():
            for url in mime.urls():
                if url.isLocalFile() and Path(url.toLocalFile()).suffix.lower() in SUPPORTED_EXTENSIONS:
                    self._set_drag_active(True)
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dragLeaveEvent(self, event: QDragLeaveEvent) -> None:
        self._set_drag_active(False)
        super().dragLeaveEvent(event)

    def dropEvent(self, event: QDropEvent) -> None:
        self._set_drag_active(False)
        mime = event.mimeData()
        if mime.hasUrls():
            for url in mime.urls():
                if url.isLocalFile():
                    path = Path(url.toLocalFile())
                    if path.suffix.lower() in SUPPORTED_EXTENSIONS:
                        event.acceptProposedAction()
                        self.file_dropped.emit(str(path))
                        return
        event.ignore()


class StatCard(QFrame):
    """Dashboard KPI metric card."""

    def __init__(
        self, title: str, value_object_name: str = "StatValue", parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.setObjectName("StatCard")
        self.setMinimumHeight(76)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(4)

        self.title_label = QLabel(title)
        self.title_label.setObjectName("StatLabel")

        self.value_label = QLabel("0")
        self.value_label.setObjectName(value_object_name)

        layout.addWidget(self.title_label)
        layout.addWidget(self.value_label)

    def set_value(self, value: int) -> None:
        self.value_label.setText(f"{value:,}")


class FastTableModel(QAbstractTableModel):
    """Virtualized table model supporting large datasets and fast substring filtering."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._headers: list[str] = []
        self._all_rows: list[Sequence[Any]] = []
        self._visible_indices: list[int] | None = None

    def set_data(self, headers: list[str], rows: list[Sequence[Any]]) -> None:
        self.beginResetModel()
        self._headers = headers
        self._all_rows = rows
        self._visible_indices = None
        self.endResetModel()

    def set_filter(self, query: str) -> None:
        needle = query.strip().lower()
        self.beginResetModel()
        if not needle:
            self._visible_indices = None
        else:
            matched: list[int] = []
            for idx, row in enumerate(self._all_rows):
                if any(needle in str(cell).lower() for cell in row if cell is not None):
                    matched.append(idx)
            self._visible_indices = matched
        self.endResetModel()

    @property
    def total_row_count(self) -> int:
        return len(self._all_rows)

    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        if self._visible_indices is not None:
            return len(self._visible_indices)
        return len(self._all_rows)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        if parent.isValid():
            return 0
        return len(self._headers)

    def headerData(
        self,
        section: int,
        orientation: Qt.Orientation,
        role: int = Qt.ItemDataRole.DisplayRole,
    ) -> Any:
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal and 0 <= section < len(self._headers):
            return self._headers[section]
        if orientation == Qt.Orientation.Vertical:
            if self._visible_indices is not None and 0 <= section < len(self._visible_indices):
                return str(self._visible_indices[section] + 1)
            return str(section + 1)
        return None

    def data(self, index: QModelIndex, role: int = Qt.ItemDataRole.DisplayRole) -> Any:
        if not index.isValid() or role != Qt.ItemDataRole.DisplayRole:
            return None
        row_idx = (
            self._visible_indices[index.row()]
            if self._visible_indices is not None
            else index.row()
        )
        row = self._all_rows[row_idx]
        col = index.column()
        if col >= len(row):
            return ""
        val = row[col]
        return "" if val is None else str(val)
