"""A page body that is empty, loading, in error or showing its content (#695)."""
from __future__ import annotations

from typing import Callable

from PySide6.QtWidgets import (
    QLabel,
    QProgressBar,
    QPushButton,
    QStackedLayout,
    QVBoxLayout,
    QWidget,
)

EMPTY, LOADING, ERROR, CONTENT = "empty", "loading", "error", "content"


class StateView(QWidget):
    """Shows one of four states. A state is never told by colour alone: the error says ``Error`` in words, the
    loading state says ``Loading`` and has a progress bar, and the empty state says what to do next."""

    def __init__(self) -> None:
        super().__init__()
        self.mode = EMPTY
        self._retry: Callable[[], None] | None = None
        message = QWidget()
        column = QVBoxLayout(message)
        column.setContentsMargins(24, 24, 24, 24)
        column.setSpacing(10)
        column.addStretch(1)
        self.title = QLabel()
        self.title.setObjectName("title")
        self.hint = QLabel()
        self.hint.setObjectName("subtitle")
        self.hint.setWordWrap(True)
        self.problem = QLabel()
        self.problem.setObjectName("error")
        self.problem.setWordWrap(True)
        self.detail = QLabel()
        self.detail.setObjectName("note")
        self.detail.setWordWrap(True)
        self.bar = QProgressBar()
        self.bar.setRange(0, 0)
        self.bar.setTextVisible(False)
        self.retry = QPushButton("Try again")
        self.retry.clicked.connect(self._on_retry)
        for widget in (self.title, self.hint, self.problem, self.detail, self.bar):
            column.addWidget(widget)
        column.addWidget(self.retry)
        column.addStretch(2)
        self._content = QWidget()
        self._content_layout = QVBoxLayout(self._content)
        self._content_layout.setContentsMargins(0, 0, 0, 0)
        self._layout = QStackedLayout(self)
        self._layout.addWidget(message)
        self._layout.addWidget(self._content)
        self.show_empty("Nothing here yet", "")

    def _set(self, mode: str, title: str, hint: str, *, problem: str = "", detail: str = "",
             busy: bool = False, retry: Callable[[], None] | None = None) -> None:
        self.mode = mode
        self._retry = retry
        for label, text in ((self.title, title), (self.hint, hint), (self.problem, problem), (self.detail, detail)):
            label.setText(text)
            label.setVisible(bool(text))
        self.bar.setVisible(busy)
        self.retry.setVisible(retry is not None)
        self._layout.setCurrentIndex(0)

    def show_empty(self, title: str, hint: str) -> None:
        self._set(EMPTY, title, hint)

    def show_loading(self, message: str) -> None:
        self._set(LOADING, "Loading", message, busy=True)

    def show_error(self, message: str, detail: str = "", retry: Callable[[], None] | None = None) -> None:
        self._set(ERROR, "Something went wrong", "", problem=f"Error: {message}", detail=detail, retry=retry)

    def set_content(self, widget: QWidget) -> None:
        """Replace the content and show it."""
        while self._content_layout.count():
            item = self._content_layout.takeAt(0)
            if item.widget() is not None:
                item.widget().deleteLater()
        self._content_layout.addWidget(widget)
        self.show_content()

    def show_content(self) -> None:
        self.mode = CONTENT
        self._layout.setCurrentIndex(1)

    def _on_retry(self) -> None:
        if self._retry is not None:
            self._retry()
