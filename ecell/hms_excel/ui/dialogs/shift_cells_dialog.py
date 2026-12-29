"""The question Excel asks when cells are inserted (Ctrl++) or deleted (Ctrl+-)."""

from __future__ import annotations

from PySide6.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QGroupBox,
    QRadioButton,
    QVBoxLayout,
    QWidget,
)

from hms_excel.i18n import tr

#: What the user can choose: the neighbours move sideways, up/down, or whole rows/columns go.
SIDEWAYS, UP_DOWN, ROWS, COLUMNS = "sideways", "up_down", "rows", "columns"


class ShiftCellsDialog(QDialog):
    """Four choices, the most likely one already marked."""

    def __init__(
        self, *, insert: bool, default: str, lang: str | None = None, parent: QWidget | None = None
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(
            tr("Chèn ô", "Insert Cells", "셀 삽입", lang=lang)
            if insert
            else tr("Xóa ô", "Delete Cells", "셀 삭제", lang=lang)
        )
        box = QGroupBox(
            tr("Chèn", "Insert", "삽입", lang=lang)
            if insert
            else tr("Xóa", "Delete", "삭제", lang=lang),
            self,
        )
        if insert:
            texts = {
                SIDEWAYS: tr("Đẩy các ô sang p&hải", "Shift cells r&ight", "셀을 오른쪽으로 밀기(&I)", lang=lang),
                UP_DOWN: tr("Đẩy các ô &xuống dưới", "Shift cells &down", "셀을 아래로 밀기(&D)", lang=lang),
            }
        else:
            texts = {
                SIDEWAYS: tr("Dồn các ô sang &trái", "Shift cells &left", "셀을 왼쪽으로 밀기(&L)", lang=lang),
                UP_DOWN: tr("Dồn các ô &lên trên", "Shift cells &up", "셀을 위로 밀기(&U)", lang=lang),
            }
        texts[ROWS] = tr("Cả hàn&g", "Entire &row", "행 전체(&R)", lang=lang)
        texts[COLUMNS] = tr("Cả &cột", "Entire &column", "열 전체(&C)", lang=lang)
        inner = QVBoxLayout(box)
        self.choices: dict[str, QRadioButton] = {}
        for key, text in texts.items():
            self.choices[key] = QRadioButton(text, box)
            inner.addWidget(self.choices[key])
        self.choices[default].setChecked(True)
        self.choices[default].setFocus()
        buttons = QDialogButtonBox(self)
        ok = buttons.addButton(QDialogButtonBox.StandardButton.Ok)
        cancel = buttons.addButton(QDialogButtonBox.StandardButton.Cancel)
        ok.setText("OK")
        cancel.setText(tr("Hủy", "Cancel", "취소", lang=lang))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout = QVBoxLayout(self)
        layout.addWidget(box)
        layout.addWidget(buttons)

    def choice(self) -> str:
        return next(key for key, button in self.choices.items() if button.isChecked())
