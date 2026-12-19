"""In-app documentation viewer, built from the project's own published guides."""

from __future__ import annotations

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QListWidget,
    QListWidgetItem,
    QSplitter,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from edf_bill_fetcher.helpers.docs import FILENAME_TOPICS, HELP_TOPICS, read_help_topic


class HelpDialog(QDialog):
    """Browse the user guide, outputs and other guides without leaving the app."""

    def __init__(self, parent: QWidget | None = None, *, topic: str | None = None) -> None:
        """Open already showing a topic, defaulting to the quick start guide."""
        super().__init__(parent)
        self.setWindowTitle("Documentation")
        self.resize(900, 640)
        layout = QVBoxLayout(self)
        body = QSplitter(Qt.Orientation.Horizontal)
        self.topics = QListWidget()
        self.topics.setObjectName("helpTopics")
        self.topics.setFixedWidth(230)
        for key, heading, _relative in HELP_TOPICS:
            item = QListWidgetItem(heading)
            item.setData(Qt.ItemDataRole.UserRole, key)
            self.topics.addItem(item)
        self.viewer = QTextBrowser()
        self.viewer.setObjectName("helpViewer")
        self.viewer.setOpenLinks(False)
        self.viewer.anchorClicked.connect(self._follow_link)
        body.addWidget(self.topics)
        body.addWidget(self.viewer)
        body.setStretchFactor(0, 0)
        body.setStretchFactor(1, 1)
        layout.addWidget(body, 1)
        actions = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        actions.rejected.connect(self.reject)
        layout.addWidget(actions)
        self.topics.currentItemChanged.connect(self._show_topic)
        self._select(topic or HELP_TOPICS[0][0])

    def _select(self, key: str) -> None:
        for index in range(self.topics.count()):
            item = self.topics.item(index)
            if item.data(Qt.ItemDataRole.UserRole) == key:
                self.topics.setCurrentItem(item)
                return

    def _show_topic(
        self, current: QListWidgetItem | None, _previous: QListWidgetItem | None
    ) -> None:
        if current is None:
            return
        self.viewer.setMarkdown(read_help_topic(current.data(Qt.ItemDataRole.UserRole)))

    def _follow_link(self, url: QUrl) -> None:
        """Keep a link to another guide inside this dialog; open the rest externally."""
        if url.scheme() in ("http", "https"):
            QDesktopServices.openUrl(url)
            return
        key = FILENAME_TOPICS.get(url.fileName())
        if key is not None:
            self._select(key)
