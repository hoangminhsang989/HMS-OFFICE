"""Commands of the "Shape Format" tab: fill, outline, effects, picture corrections, crop and turning."""

from __future__ import annotations

from collections.abc import Callable
from typing import TYPE_CHECKING, Any

from PySide6.QtWidgets import QColorDialog, QMenu, QToolButton

from hms_excel.i18n import tr
from hms_excel.ui import connectors, dml_edit

if TYPE_CHECKING:
    from hms_excel.app import ExcelMainWindow

_PT = 12700  # EMU in a point

#: Shadows as Excel's gallery gives them: name in three languages, effect, its numbers, darkness.
_SHADOWS: tuple[tuple[tuple[str, str, str], str, dict[str, int | str], float], ...] = (
    (("Đổ xuống bên phải", "Offset: Bottom Right", "오프셋: 오른쪽 아래"), "outerShdw", {"blurRad": 50800, "dist": 38100, "dir": 2700000, "algn": "tl", "rotWithShape": 0}, 0.4),
    (("Đổ xuống dưới", "Offset: Bottom", "오프셋: 아래쪽"), "outerShdw", {"blurRad": 50800, "dist": 38100, "dir": 5400000, "algn": "t", "rotWithShape": 0}, 0.4),
    (("Đổ xuống bên trái", "Offset: Bottom Left", "오프셋: 왼쪽 아래"), "outerShdw", {"blurRad": 50800, "dist": 38100, "dir": 8100000, "algn": "tr", "rotWithShape": 0}, 0.4),
    (("Đều quanh hình", "Offset: Center", "오프셋: 가운데"), "outerShdw", {"blurRad": 63500, "sx": 102000, "sy": 102000, "algn": "ctr", "rotWithShape": 0}, 0.4),
    (("Đổ lên trên", "Offset: Top", "오프셋: 위쪽"), "outerShdw", {"blurRad": 50800, "dist": 38100, "dir": 16200000, "rotWithShape": 0}, 0.4),
    (("Bóng xa, rộng", "Large Soft Shadow", "넓은 그림자"), "outerShdw", {"blurRad": 190500, "dist": 114300, "dir": 2700000, "algn": "tl", "rotWithShape": 0}, 0.5),
    (("Bóng vào trong", "Inside: Top Left", "안쪽: 왼쪽 위"), "innerShdw", {"blurRad": 63500, "dist": 50800, "dir": 2700000}, 0.5),
)
_GLOW_COLORS: tuple[tuple[tuple[str, str, str], int], ...] = (
    (("Xanh dương", "Blue", "파랑"), 0x4472C4), (("Cam", "Orange", "주황"), 0xED7D31), (("Vàng", "Gold", "금색"), 0xFFC000),
    (("Xanh lá", "Green", "녹색"), 0x70AD47), (("Đỏ", "Red", "빨강"), 0xFF0000),
)
_REFLECTIONS: tuple[tuple[tuple[str, str, str], dict[str, int | str]], ...] = (
    (("Ngắn, sát hình", "Tight Reflection, touching", "근접 반사, 터치"), {"blurRad": 6350, "stA": 52000, "endA": 300, "endPos": 35000, "dir": 5400000, "sy": -100000, "algn": "bl", "rotWithShape": 0}),
    (("Nửa hình", "Half Reflection, touching", "1/2 반사, 터치"), {"blurRad": 6350, "stA": 50000, "endA": 300, "endPos": 55500, "dir": 5400000, "sy": -100000, "algn": "bl", "rotWithShape": 0}),
    (("Cả hình", "Full Reflection, touching", "전체 반사, 터치"), {"blurRad": 6350, "stA": 50000, "endA": 300, "endPos": 90000, "dir": 5400000, "sy": -100000, "algn": "bl", "rotWithShape": 0}),
    (("Nửa hình, cách 4 pt", "Half Reflection, 4 pt offset", "1/2 반사, 4pt 오프셋"), {"blurRad": 6350, "stA": 50000, "endA": 300, "endPos": 55000, "dist": 50800, "dir": 5400000, "sy": -100000, "algn": "bl", "rotWithShape": 0}),
)
_DASHES = (
    (("Liền", "Solid", "실선"), "solid"), (("Chấm tròn", "Round Dot", "둥근 점선"), "sysDot"), (("Chấm vuông", "Square Dot", "사각 점선"), "sysDash"),
    (("Gạch", "Dash", "파선"), "dash"), (("Gạch chấm", "Dash Dot", "일점쇄선"), "dashDot"), (("Gạch dài", "Long Dash", "긴 파선"), "lgDash"),
    (("Gạch dài chấm", "Long Dash Dot", "긴 일점쇄선"), "lgDashDot"), (("Gạch dài hai chấm", "Long Dash Dot Dot", "긴 이점쇄선"), "lgDashDotDot"),
)
_ARROWS = (
    (("Không mũi tên", "No Arrow", "화살표 없음"), "none", "none"), (("Mũi tên cuối", "Arrow at End", "끝 화살표"), "none", "triangle"),
    (("Mũi tên đầu", "Arrow at Start", "시작 화살표"), "triangle", "none"), (("Hai đầu", "Arrows at Both Ends", "양쪽 화살표"), "triangle", "triangle"),
    (("Mũi tên mảnh", "Open Arrow", "열린 화살표"), "none", "arrow"), (("Mũi tên nhọn", "Stealth Arrow", "날카로운 화살표"), "none", "stealth"),
    (("Hình thoi", "Diamond", "다이아몬드"), "diamond", "diamond"), (("Chấm tròn hai đầu", "Oval", "타원"), "oval", "oval"),
)
_RECOLORS: tuple[tuple[tuple[str, str, str], str | tuple[int, int]], ...] = (
    (("Màu gốc", "No Recolor", "다시 칠하지 않음"), "none"), (("Thang xám", "Grayscale", "회색조"), "gray"),
    (("Đen trắng", "Black and White: 50%", "흑백: 50%"), "black_white"), (("Nâu cổ điển", "Sepia", "세피아"), (0x382E1C, 0xF7EFDD)),
    (("Xanh dương", "Blue", "파랑"), (0x1F3864, 0xDAE3F3)), (("Cam", "Orange", "주황"), (0x833C0B, 0xFBE5D6)),
    (("Xanh lá", "Green", "녹색"), (0x385723, 0xE2F0D9)), (("Vàng", "Gold", "금색"), (0x7F6000, 0xFFF2CC)),
)

COMMANDS = (
    "object.fill", "object.outline", "object.effects", "object.corrections", "object.recolor", "object.transparency",
    "object.crop", "object.change_shape", "object.reset", "object.front", "object.back", "object.rotate", "object.snap",
    "object.format", "object.delete",
)


class ObjectFormat:
    """Works on the object selected on the sheet."""

    def __init__(self, window: ExcelMainWindow) -> None:
        self.window = window
        self.fill_rgb: int | None = 0x4472C4
        self.line_rgb: int | None = 0xFF0000

    def handlers(self) -> dict[str, Callable[[], Any]]:
        win = self.window
        return {
            "object.fill": lambda: self.fill(self.fill_rgb),
            "object.outline": lambda: self.outline(rgb=self.line_rgb),
            "object.crop": self.toggle_crop,
            "object.reset": self.reset,
            "object.front": lambda: win._cmd_reorder_drawing("bring_to_front"),
            "object.back": lambda: win._cmd_reorder_drawing("send_to_back"),
            "object.rotate": lambda: self.turn(90.0),
            "object.format": self.open_dialog,
            "object.delete": win._cmd_delete_selected_float,
            **{c: (lambda: None) for c in ("object.effects", "object.corrections", "object.recolor", "object.transparency", "object.change_shape", "object.snap")},
        }

    def register_menus(self) -> None:
        ribbon = self.window.ribbon
        for cmd, build in (("object.fill", self._fill_menu), ("object.outline", self._outline_menu), ("object.rotate", self._rotate_menu)):
            ribbon.register_command_menu(cmd, build)
        for cmd, build in (
            ("object.effects", self._effects_menu), ("object.corrections", self._corrections_menu), ("object.recolor", self._recolor_menu),
            ("object.transparency", self._transparency_menu), ("object.change_shape", self._shape_menu), ("object.snap", self._snap_menu),
        ):
            ribbon.register_command_menu(cmd, build, popup_mode=QToolButton.ToolButtonPopupMode.InstantPopup)

    # --- the selected object -------------------------------------------------------------------

    def _tr(self, texts: tuple[str, str, str]) -> str:
        return tr(*texts, lang=self.window._lang)

    def current(self) -> dict[str, Any] | None:
        drw = self.window.grid_canvas.selected_drawing()
        return drw if drw is not None and drw.get("kind") in ("shape", "picture", "textbox") else None

    def change(self, work: Callable[[Any], None], *, only: str | None = None, follow: bool = False) -> bool:
        """Runs ``work`` on the XML of the selected object, as one step to undo."""
        win = self.window
        drw = self.current()
        xml = dml_edit.xml_of(drw) if drw is not None else None
        if drw is None or xml is None or (only is not None and drw.get("kind") != only):
            win.status_bar.set_notice(
                self._tr(("Chọn một ảnh trước", "Select a picture first", "먼저 그림을 선택하세요"))
                if only == "picture"
                else self._tr(("Chọn một hình hoặc ảnh trước", "Select a shape or picture first", "먼저 도형이나 그림을 선택하세요"))
            )
            return False

        def write() -> None:
            did = int(drw["id"])
            with win.bridge.undo_group("Object"):
                win.bridge.update_drawing(did, source_xml=dml_edit.edit(xml, lambda root: _in_each(root, work)))
                if follow:
                    connectors.follow(win.bridge, [did])

        return win._guard_bridge_edit(write)[0]

    # --- shapes --------------------------------------------------------------------------------

    def fill(self, rgb: int | None) -> bool:
        if rgb is not None:
            self.fill_rgb = rgb
            self.window.ribbon.set_command_color_indicator("object.fill", rgb)
        return self.change(lambda root: dml_edit.set_fill(root, rgb))

    def outline(self, **what: Any) -> bool:
        if what.get("rgb") is not None:
            self.line_rgb = what["rgb"]
        return self.change(lambda root: dml_edit.set_line(root, **what))

    def _fill_menu(self, menu: QMenu) -> None:
        self._colors(menu, self.fill_rgb, ("Không tô", "No Fill", "채우기 없음"), self.fill)

    def _colors(self, menu: QMenu, now: int | None, none: tuple[str, str, str], pick: Callable[[int | None], Any]) -> None:
        from hms_excel.ui.color_gallery import populate_excel_color_menu

        populate_excel_color_menu(
            menu, active_rgb=now, none_label=self._tr(none), on_pick=pick, dialog_parent=self.window, lang=self.window._lang
        )

    def _items(self, menu: QMenu, items: list[tuple[str, Callable[[], Any]]]) -> None:
        self.window._populate_menu_items(menu, tuple(items))  # type: ignore[arg-type]

    def _outline_menu(self, menu: QMenu) -> None:
        self._colors(menu, self.line_rgb, ("Không viền", "No Outline", "윤곽선 없음"), lambda rgb: self.outline(rgb=rgb))
        menu.addSeparator()
        weight = menu.addMenu(self._tr(("Độ dày", "Weight", "두께")))
        self._items(weight, [(f"{w:g} pt", lambda w=w: self.outline(width_pt=w)) for w in (0.25, 0.5, 0.75, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0)])
        dashes = menu.addMenu(self._tr(("Nét đứt", "Dashes", "대시")))
        self._items(dashes, [(self._tr(n), lambda k=k: self.outline(dash=k)) for n, k in _DASHES])
        arrows = menu.addMenu(self._tr(("Mũi tên", "Arrows", "화살표")))
        self._items(arrows, [(self._tr(n), lambda h=h, t=t: self.outline(head=h, tail=t)) for n, h, t in _ARROWS])

    def _effects_menu(self, menu: QMenu) -> None:
        none = self._tr(("Không", "None", "없음"))
        shadow = menu.addMenu(self._tr(("Bóng đổ", "Shadow", "그림자")))
        self._items(
            shadow,
            [(none, lambda: self.effect("outerShdw", None))]
            + [(self._tr(n), lambda k=k, a=a, d=d: self.effect(k, a, 0, d)) for n, k, a, d in _SHADOWS],
        )
        reflection = menu.addMenu(self._tr(("Phản chiếu", "Reflection", "반사")))
        self._items(
            reflection,
            [(none, lambda: self.effect("reflection", None))] + [(self._tr(n), lambda a=a: self.effect("reflection", a)) for n, a in _REFLECTIONS],
        )
        glow = menu.addMenu(self._tr(("Phát sáng", "Glow", "네온")))
        self._items(
            glow,
            [(none, lambda: self.effect("glow", None))]
            + [
                (f"{self._tr(n)}, {pt} pt", lambda pt=pt, c=c: self.effect("glow", {"rad": pt * _PT}, c, 0.4))
                for n, c in _GLOW_COLORS
                for pt in (5, 11, 18)
            ]
            + [(self._tr(("Màu khác...", "More Glow Colors...", "다른 네온 색...")), self._more_glow)],
        )
        edges = menu.addMenu(self._tr(("Mép mềm", "Soft Edges", "부드러운 가장자리")))
        self._items(
            edges,
            [(none, lambda: self.effect("softEdge", None))]
            + [(f"{pt:g} pt", lambda pt=pt: self.effect("softEdge", {"rad": round(pt * _PT)})) for pt in (1, 2.5, 5, 10, 25, 50)],
        )
        menu.addSeparator()
        self._items(menu, [(self._tr(("Bỏ mọi hiệu ứng", "Clear All Effects", "모든 효과 지우기")), lambda: self.change(dml_edit.clear_effects))])

    def effect(self, name: str, attrs: dict[str, int | str] | None, rgb: int | None = None, alpha: float = 1.0) -> bool:
        return self.change(lambda root: dml_edit.set_effect(root, name, attrs, rgb, alpha))

    def _more_glow(self) -> None:
        picked = QColorDialog.getColor(parent=self.window)
        if picked.isValid():
            self.effect("glow", {"rad": 11 * _PT}, picked.rgb() & 0xFFFFFF, 0.4)

    # --- pictures ------------------------------------------------------------------------------

    def picture(self, **what: Any) -> bool:
        return self.change(lambda root: dml_edit.set_picture_color(root, **what), only="picture")

    def _corrections_menu(self, menu: QMenu) -> None:
        light = self._tr(("Độ sáng", "Brightness", "밝기"))
        contrast = self._tr(("tương phản", "Contrast", "대비"))
        for b in (-40, -20, 0, 20, 40):
            sub = menu.addMenu(f"{light}: {b:+d}%" if b else f"{light}: 0%")
            self._items(sub, [(f"{contrast}: {c:+d}%" if c else f"{contrast}: 0%", lambda b=b, c=c: self.picture(light=(b / 100, c / 100))) for c in (-40, -20, 0, 20, 40)])

    def _recolor_menu(self, menu: QMenu) -> None:
        self._items(menu, [(self._tr(n), lambda r=r: self.picture(recolor=r)) for n, r in _RECOLORS])
        menu.addSeparator()
        self._items(
            menu,
            [
                (self._tr(("Làm trong suốt một màu...", "Set Transparent Color...", "투명한 색 설정...")), self._see_through),
            ],
        )

    def _see_through(self) -> None:
        picked = QColorDialog.getColor(parent=self.window)
        if picked.isValid():
            self.picture(clear_color=picked.rgb() & 0xFFFFFF)

    def _transparency_menu(self, menu: QMenu) -> None:
        self._items(menu, [(f"{t}%", lambda t=t: self.picture(opacity=1.0 - t / 100)) for t in (0, 15, 30, 50, 65, 80, 95)])

    def reset(self) -> bool:
        """The picture as it was put in, at the size it had before it was cropped."""
        drw = self.current()
        if drw is None or drw.get("kind") != "picture":
            return self.change(lambda root: None, only="picture")
        xml = str(dml_edit.xml_of(drw))
        deg = float(drw.get("rotation_deg") or 0.0)
        left, top, right, bottom = dml_edit.crop_of(xml)
        x, y, w, h = connectors.upright(tuple(drw["rect"]), deg)
        full = (w / max(0.01, 1.0 - left - right), h / max(0.01, 1.0 - top - bottom))
        box = connectors.upright((x - left * full[0], y - top * full[1], *full), deg)
        bridge = self.window.bridge
        return self.window._guard_bridge_edit(
            lambda: bridge.update_drawing(
                int(drw["id"]), x=max(0.0, box[0]), y=max(0.0, box[1]), width=box[2], height=box[3], source_xml=dml_edit.edit(xml, dml_edit.reset_picture)
            )
        )[0]

    def toggle_crop(self) -> None:
        """Black handles that cut the picture; the same button or another selection ends it."""
        canvas = self.window.grid_canvas
        drw = self.current()
        if drw is None or drw.get("kind") != "picture":
            canvas.object_drag.crop_id = None
            self.change(lambda root: None, only="picture")
        else:
            did = int(drw["id"])
            canvas.object_drag.crop_id = None if canvas.object_drag.crop_id == did else did
            if canvas.object_drag.crop_id is not None:
                self.window.status_bar.set_notice(
                    self._tr(("Kéo các vạch đen để cắt ảnh; bấm Cắt ảnh lần nữa để xong", "Drag the black handles to crop; press Crop again to finish", "검은 핸들을 끌어 자르세요. 끝내려면 자르기를 다시 누르세요"))
                )
        canvas.update()

    # --- arranging -----------------------------------------------------------------------------

    def _shape_menu(self, menu: QMenu) -> None:
        from hms_excel.ui.dialogs.drawing_tools import populate_shapes_gallery_menu

        populate_shapes_gallery_menu(menu, on_pick=lambda preset, _label: self.change_shape(preset), lines=False)

    def change_shape(self, preset: str) -> bool:
        name = dml_edit.preset_name(preset)
        drw = self.current()
        if drw is not None and connectors.is_line(drw) != name.startswith(("line", "straight", "bentC", "curvedC")):
            self.window.status_bar.set_notice(self._tr(("Không đổi được giữa đường kẻ và hình kín", "A line cannot become a closed shape", "선은 닫힌 도형으로 바꿀 수 없습니다")))
            return False
        return self.change(lambda root: dml_edit.set_preset(root, name), follow=True)

    def turn(self, by: float) -> bool:
        drw = self.current()
        if drw is None:
            return self.change(lambda root: None)
        bridge, did = self.window.bridge, int(drw["id"])

        def write() -> None:
            with bridge.undo_group("Rotate"):
                bridge.update_drawing(did, rotation_deg=(float(drw.get("rotation_deg") or 0.0) + by) % 360.0)
                connectors.follow(bridge, [did])

        return self.window._guard_bridge_edit(write)[0]

    def _rotate_menu(self, menu: QMenu) -> None:
        self._items(
            menu,
            [
                (self._tr(("Xoay phải 90°", "Rotate Right 90°", "오른쪽으로 90° 회전")), lambda: self.turn(90.0)),
                (self._tr(("Xoay trái 90°", "Rotate Left 90°", "왼쪽으로 90° 회전")), lambda: self.turn(-90.0)),
                (self._tr(("Lật trên dưới", "Flip Vertical", "상하 대칭")), lambda: self.flip(across=False)),
                (self._tr(("Lật trái phải", "Flip Horizontal", "좌우 대칭")), lambda: self.flip(across=True)),
            ],
        )

    def flip(self, *, across: bool) -> bool:
        return self.change(lambda root: dml_edit.flip(root, across=across), follow=True)

    def _snap_menu(self, menu: QMenu) -> None:
        drag = self.window.grid_canvas.object_drag
        for texts, name in (
            (("Bắt vào ô lưới", "Snap to Grid", "눈금에 맞춤"), "catch_cells"),
            (("Bắt vào hình khác (đường gióng, điểm nối)", "Snap to Shape", "도형에 맞춤"), "catch"),
        ):
            act = menu.addAction(self._tr(texts))
            act.setCheckable(True)
            act.setChecked(bool(getattr(drag, name)))
            act.toggled.connect(lambda on, name=name: setattr(drag, name, bool(on)))

    def open_dialog(self) -> None:
        drw = self.current()
        if drw is None:
            self.change(lambda root: None)
        else:
            self.window.open_shape_edit_dialog(int(drw["id"]))


def _in_each(root, work: Callable[[Any], None]) -> None:
    """Runs ``work`` on an object, or on every object of a group that has a look of its own."""
    if root.tag.rsplit("}", 1)[-1] != "grpSp" or work is dml_edit.clear_effects:
        work(root)
        return
    for node in root.iter():
        if node.tag.rsplit("}", 1)[-1] in ("sp", "pic", "cxnSp"):
            work(node)
