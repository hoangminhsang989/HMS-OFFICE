"""Modern Threaded Comments dialog/pane supporting Add, Reply, Resolve, and Delete."""

from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from hms_excel.bridge import coord_to_a1


class ThreadedCommentsDialog(QDialog):
    """Manage Excel 365 threaded comments and @mention replies on the active worksheet."""

    def __init__(self, bridge: Any, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._bridge = bridge
        self.setWindowTitle("Threaded Comments")
        self.setMinimumSize(480, 440)

        root = QVBoxLayout(self)
        top = QHBoxLayout()
        self.cell_label = QLabel("", self)
        self.author_edit = QLineEdit("User", self)
        self.author_edit.setPlaceholderText("Author")
        self.author_edit.setMaximumWidth(140)
        top.addWidget(QLabel("Cell:", self))
        top.addWidget(self.cell_label, 1)
        top.addWidget(QLabel("Author:", self))
        top.addWidget(self.author_edit)
        root.addLayout(top)

        self.threads_list = QListWidget(self)
        root.addWidget(self.threads_list, 1)

        self.compose_edit = QTextEdit(self)
        self.compose_edit.setMaximumHeight(82)
        self.compose_edit.setPlaceholderText("Write comment or @mention reply...")
        root.addWidget(self.compose_edit)

        btns = QHBoxLayout()
        self.new_btn = QPushButton("New Thread", self)
        self.reply_btn = QPushButton("Reply", self)
        self.resolve_btn = QPushButton("Resolve / Reopen", self)
        self.delete_btn = QPushButton("Delete", self)
        self.new_btn.clicked.connect(self._on_new_thread)
        self.reply_btn.clicked.connect(self._on_reply)
        self.resolve_btn.clicked.connect(self._on_toggle_resolve)
        self.delete_btn.clicked.connect(self._on_delete)
        btns.addWidget(self.new_btn)
        btns.addWidget(self.reply_btn)
        btns.addWidget(self.resolve_btn)
        btns.addWidget(self.delete_btn)
        root.addLayout(btns)

        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close, Qt.Orientation.Horizontal, self)
        bb.rejected.connect(self.accept)
        root.addWidget(bb)

        self._bridge.comments_changed.connect(lambda _s: self.refresh())
        self._bridge.selection_changed.connect(self.refresh)
        self.refresh()

    def _selected_comment(self) -> dict[str, Any] | None:
        item = self.threads_list.currentItem()
        if item is None:
            return None
        data = item.data(Qt.ItemDataRole.UserRole)
        return dict(data) if isinstance(data, dict) else None

    def _on_new_thread(self) -> None:
        txt = self.compose_edit.toPlainText().strip()
        if not txt:
            return
        r, c = self._bridge.active_cell()
        author = self.author_edit.text().strip() or "User"
        try:
            self._bridge.add_threaded_comment(r, c, txt, author=author)
            self.compose_edit.clear()
        except Exception as exc:
            QMessageBox.warning(self, "Comment Error", str(exc))
        self.refresh()

    def _on_reply(self) -> None:
        sel = self._selected_comment()
        if sel is None:
            QMessageBox.information(self, "Reply", "Select a comment thread to reply to.")
            return
        txt = self.compose_edit.toPlainText().strip()
        if not txt:
            return
        root_id = str(sel.get("parent_id") or sel["id"])
        author = self.author_edit.text().strip() or "User"
        try:
            self._bridge.add_threaded_comment(
                int(sel["row"]),
                int(sel["col"]),
                txt,
                author=author,
                parent_id=root_id,
            )
            self.compose_edit.clear()
        except Exception as exc:
            QMessageBox.warning(self, "Reply Error", str(exc))
        self.refresh()

    def _on_toggle_resolve(self) -> None:
        sel = self._selected_comment()
        if sel is None:
            return
        root_id = str(sel.get("parent_id") or sel["id"])
        cur_done = bool(sel.get("done", False))
        try:
            self._bridge.resolve_threaded_comment(root_id, not cur_done)
        except Exception as exc:
            QMessageBox.warning(self, "Comment Thread Error", str(exc))
        self.refresh()

    def _on_delete(self) -> None:
        sel = self._selected_comment()
        if sel is None:
            return
        try:
            self._bridge.delete_threaded_comment(str(sel["id"]))
        except Exception as exc:
            QMessageBox.warning(self, "Comment Thread Error", str(exc))
        self.refresh()

    def refresh(self) -> None:
        sheet = self._bridge.active_sheet()
        ar, ac = self._bridge.active_cell()
        self.cell_label.setText(f"{sheet}!{coord_to_a1(ar, ac)}")
        self.threads_list.clear()
        items = self._bridge.list_threaded_comments(sheet=sheet)
        for tc in items:
            prefix = "  └ Reply" if tc.get("parent_id") else ("✔ [Resolved]" if tc.get("done") else "● Thread")
            label = f"{prefix} [{tc['ref']}] {tc['author']}: {tc['text']}"
            li = QListWidgetItem(label)
            li.setData(Qt.ItemDataRole.UserRole, tc)
            self.threads_list.addItem(li)
