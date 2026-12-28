"""Shared Ribbon helpers for mounting inline Font/Size combos inside Ribbon groups."""

from __future__ import annotations

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLabel, QToolButton, QVBoxLayout, QWidget

from hms_office.common.ribbon import OfficeRibbon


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
        btns: list[QToolButton] = []
        for idx in range(cmd_row.count()):
            sub_lay = cmd_row.itemAt(idx).layout()
            sub_w = cmd_row.itemAt(idx).widget()
            if isinstance(sub_w, QToolButton):
                btns.append(sub_w)
            elif sub_lay is not None:
                for j in range(sub_lay.count()):
                    bw = sub_lay.itemAt(j).widget()
                    if isinstance(bw, QToolButton):
                        btns.append(bw)
        if btns:
            while cmd_row.count():
                it = cmd_row.takeAt(0)
                if it.layout() is not None:
                    while it.layout().count():
                        it.layout().takeAt(0)
            cmd_row.setSpacing(2)
            for b in btns:
                b.setParent(gbox)
                b.setFixedHeight(28)
                cmd_row.addWidget(b)

    gl.insertLayout(0, top_row)
    return True


def stack_group_small_buttons_3rows(
    ribbon: OfficeRibbon,
    tab_index: int,
    group_index: int,
) -> bool:
    """Restack small buttons inside a Ribbon group into 3-row columns (Word 16 Clipboard/Editing style)."""
    panel = ribbon.body_stack.widget(tab_index)
    if panel is None or panel.layout() is None:
        return False
    groups: list[QWidget] = []
    play = panel.layout()
    for i in range(play.count()):
        w = play.itemAt(i).widget()
        if w is None or (isinstance(w, QFrame) and w.frameShape() == QFrame.Shape.VLine):
            continue
        if w.findChild(QLabel, "RibbonGroupLabel") is not None:
            groups.append(w)
    if not (0 <= group_index < len(groups)):
        return False
    gbox = groups[group_index]
    gl = gbox.layout()
    if not isinstance(gl, QVBoxLayout) or gl.count() < 1:
        return False
    cmd_item = gl.itemAt(0)
    cmd_row = cmd_item.layout() if cmd_item is not None else None
    if not isinstance(cmd_row, QHBoxLayout):
        return False

    ordered: list[QToolButton] = []
    for idx in range(cmd_row.count()):
        it = cmd_row.itemAt(idx)
        sub_w = it.widget()
        sub_lay = it.layout()
        if isinstance(sub_w, QToolButton):
            ordered.append(sub_w)
        elif sub_lay is not None:
            for j in range(sub_lay.count()):
                bw = sub_lay.itemAt(j).widget()
                if isinstance(bw, QToolButton):
                    ordered.append(bw)
    if not ordered:
        return False

    while cmd_row.count():
        it = cmd_row.takeAt(0)
        if it.layout() is not None:
            while it.layout().count():
                it.layout().takeAt(0)

    small_col: QVBoxLayout | None = None
    small_count = 0
    for btn in ordered:
        btn.setParent(gbox)
        if bool(btn.property("is_large")):
            small_col = None
            small_count = 0
            cmd_row.addWidget(btn)
        else:
            if small_col is None or small_count >= 3:
                small_col = QVBoxLayout()
                small_col.setContentsMargins(0, 0, 0, 0)
                small_col.setSpacing(0)
                cmd_row.addLayout(small_col)
                small_count = 0
            btn.setFixedHeight(25)
            small_col.addWidget(btn)
            small_count += 1
    return True
