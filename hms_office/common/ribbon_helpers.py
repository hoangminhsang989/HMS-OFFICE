"""Shared Ribbon helpers for mounting inline Font/Size combos inside Ribbon groups."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QLayout, QToolButton, QVBoxLayout, QWidget

from hms_office.common.ribbon import OfficeRibbon


def _take_buttons(layout: QLayout) -> list[QToolButton]:
    """Empty a layout and those inside it; returns their buttons in order."""
    found: list[QToolButton] = []
    while layout.count():
        item = layout.takeAt(0)
        if isinstance(item.widget(), QToolButton):
            found.append(item.widget())
        elif item.layout() is not None:
            found += _take_buttons(item.layout())
    return found


def mount_group_top_combos(
    ribbon: OfficeRibbon,
    tab_index: int,
    group_index: int,
    widgets: tuple[QWidget, ...],
) -> bool:
    """Place inline controls (e.g., Font & Size combos) as a top row inside a Ribbon group."""
    panel = ribbon.body_stack.widget(tab_index)
    if panel is None or panel.layout() is None:
        return False
    groups: list[QWidget] = []
    play = panel.layout()
    for i in range(play.count()):
        w = play.itemAt(i).widget()
        if w is None or isinstance(w, QFrame) and w.frameShape() == QFrame.Shape.VLine:
            continue
        if w.findChild(QLabel, "RibbonGroupLabel") is not None:
            groups.append(w)
    if not (0 <= group_index < len(groups)):
        return False

    gbox = groups[group_index]
    gl = gbox.layout()
    if not isinstance(gl, QVBoxLayout) or gl.count() < 1:
        return False

    gl.setContentsMargins(5, 3, 5, 2)
    gl.setSpacing(3)

    top_row = QHBoxLayout()
    top_row.setContentsMargins(0, 0, 0, 0)
    top_row.setSpacing(4)
    for w in widgets:
        w.setParent(gbox)
        w.setVisible(True)
        top_row.addWidget(w)
    top_row.addStretch(1)

    # Flatten the existing small-button pairs into one sleek horizontal mini toolbar row.
    cmd_item = gl.itemAt(0)
    cmd_row = cmd_item.layout() if cmd_item is not None else None
    if isinstance(cmd_row, QHBoxLayout):
        btns = _take_buttons(cmd_row)
        if btns:
            cmd_row.setSpacing(2)
            for b in btns:
                b.setParent(gbox)
                b.setFixedHeight(28)
                cmd_row.addWidget(b)
            cmd_row.addStretch(1)

    gl.insertLayout(0, top_row)
    return True
