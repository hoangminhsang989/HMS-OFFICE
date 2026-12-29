"""Horizontal and vertical centimeter rulers for HMS-EDOC document pages."""

from __future__ import annotations

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPolygonF
from PySide6.QtWidgets import QWidget


class WerdHorizontalRuler(QWidget):
    """Office-style horizontal cm ruler aligned above the centered page canvas."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedHeight(22)
        self._page_w = 794
        self._margin_px = 56
        self._bg_col = QColor("#E8E8E8")
        self._margin_col = QColor("#D8DDE6")
        self._tick_col = QColor("#64748B")
        self._accent_col = QColor("#0F766E")

    def set_metrics(self, page_w: int, margin_px: int) -> None:
        self._page_w = max(320, int(page_w))
        self._margin_px = max(12, min(140, int(margin_px)))
        self.update()

    def set_palette_colors(self, bg_hex: str, subtle_hex: str, accent_hex: str) -> None:
        self._bg_col = QColor(bg_hex)
        self._margin_col = QColor(bg_hex).darker(108)
        self._tick_col = QColor(subtle_hex)
        self._accent_col = QColor(accent_hex)
        self.update()

    def paintEvent(self, _event: object) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), self._bg_col)
        left_x = max(24.0, (self.width() - self._page_w) / 2.0)
        bar_rect = QRectF(left_x, 3.0, float(self._page_w), 16.0)
        p.fillRect(bar_rect, QColor("#FFFFFF"))
        p.fillRect(QRectF(left_x, 3.0, float(self._margin_px), 16.0), self._margin_col)
        p.fillRect(QRectF(bar_rect.right() - self._margin_px, 3.0, float(self._margin_px), 16.0), self._margin_col)
        p.setPen(QColor("#CBD5E1"))
        p.drawRect(bar_rect)

        px_per_cm = 37.8
        p.setFont(QFont("Segoe UI", 7))
        p.setPen(self._tick_col)
        total_cm = max(1, int(self._page_w / px_per_cm))
        for half_cm in range(1, total_cm * 2):
            rx = left_x + half_cm * (px_per_cm * 0.5)
            if rx >= bar_rect.right() - 2:
                break
            if half_cm % 2 == 0:
                cm_val = half_cm // 2
                p.drawLine(QPointF(rx, 13.0), QPointF(rx, 18.0))
                p.drawText(QRectF(rx - 8.0, 2.0, 16.0, 12.0), Qt.AlignmentFlag.AlignCenter, str(cm_val))
            else:
                p.drawLine(QPointF(rx, 14.0), QPointF(rx, 18.0))

        # Left/right margin indent triangles
        ix = left_x + self._margin_px
        rx_m = bar_rect.right() - self._margin_px
        p.setBrush(self._accent_col)
        p.setPen(Qt.PenStyle.NoPen)
        p.drawPolygon(QPolygonF([QPointF(ix - 4.0, 3.0), QPointF(ix + 4.0, 3.0), QPointF(ix, 9.0)]))
        p.drawPolygon(QPolygonF([QPointF(rx_m - 4.0, 18.0), QPointF(rx_m + 4.0, 18.0), QPointF(rx_m, 12.0)]))
        p.end()


class WerdVerticalRuler(QWidget):
    """Compact left-edge vertical centimeter ruler matching page scroll canvas."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setFixedWidth(22)
        self._bg_col = QColor("#E8E8E8")
        self._margin_col = QColor("#D8DDE6")
        self._tick_col = QColor("#64748B")
        self._top_margin_px = 32

    def set_metrics(self, top_margin_px: int) -> None:
        self._top_margin_px = max(12, min(120, int(top_margin_px)))
        self.update()

    def set_palette_colors(self, bg_hex: str, subtle_hex: str) -> None:
        self._bg_col = QColor(bg_hex)
        self._margin_col = QColor(bg_hex).darker(108)
        self._tick_col = QColor(subtle_hex)
        self.update()

    def paintEvent(self, _event: object) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), self._bg_col)
        track = QRectF(3.0, 18.0, 16.0, max(100.0, float(self.height() - 36)))
        p.fillRect(track, QColor("#FFFFFF"))
        p.fillRect(QRectF(3.0, 18.0, 16.0, float(self._top_margin_px)), self._margin_col)
        p.setPen(QColor("#CBD5E1"))
        p.drawRect(track)
        p.setFont(QFont("Segoe UI", 7))
        p.setPen(self._tick_col)
        px_per_cm = 37.8
        cm = 1
        while True:
            ry = 18.0 + cm * px_per_cm
            if ry >= track.bottom() - 8:
                break
            p.drawLine(QPointF(12.0, ry), QPointF(18.0, ry))
            p.drawText(QRectF(2.0, ry - 12.0, 14.0, 12.0), Qt.AlignmentFlag.AlignCenter, str(cm))
            cm += 1
        p.end()
