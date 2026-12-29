"""COM-style automation sub-objects and collections for HMS-ECELL."""

from __future__ import annotations

import datetime as dt
import re
from typing import TYPE_CHECKING, Any

import hms_excel_core

from hms_excel.spec_loader import SpecLoader

from ._helpers import (
    bgr_to_rgb,
    coerce_color_to_rgb,
    col_to_letters,
    format_range_a1,
    parse_a1_ref,
    parse_print_col_range,
    parse_print_row_range,
    rgb_to_bgr,
)
from .enums import (
    XlAxisGroup,
    XlBorderWeight,
    XlBordersIndex,
    XlChartType,
    XlConstants,
    XlHAlign,
    XlLineStyle,
    XlPageOrientation,
    XlPaperSize,
    XlPattern,
    XlPivotFieldOrientation,
    XlUnderlineStyle,
    XlVAlign,
)

if TYPE_CHECKING:
    from hms_excel.bridge import WorkbookBridge

_UNDERLINE_NAME_TO_CODE: dict[str, int] = {
    "none": int(XlUnderlineStyle.xlUnderlineStyleNone),
    "single": int(XlUnderlineStyle.xlUnderlineStyleSingle),
    "double": int(XlUnderlineStyle.xlUnderlineStyleDouble),
    "single_accounting": int(XlUnderlineStyle.xlUnderlineStyleSingleAccounting),
    "double_accounting": int(XlUnderlineStyle.xlUnderlineStyleDoubleAccounting),
}

_PATTERN_NAME_TO_CODE: dict[str, int] = {
    "none": int(XlPattern.xlPatternNone),
    "solid": int(XlPattern.xlPatternSolid),
    "gray75": int(XlPattern.xlPatternGray75),
    "gray50": int(XlPattern.xlPatternGray50),
    "gray25": int(XlPattern.xlPatternGray25),
    "gray16": int(XlPattern.xlPatternGray16),
    "gray8": int(XlPattern.xlPatternGray8),
    "horizontal": int(XlPattern.xlPatternHorizontal),
    "vertical": int(XlPattern.xlPatternVertical),
    "down": int(XlPattern.xlPatternDown),
    "up": int(XlPattern.xlPatternUp),
    "checker": int(XlPattern.xlPatternChecker),
    "semi_gray75": int(XlPattern.xlPatternSemiGray75),
    "light_horizontal": int(XlPattern.xlPatternLightHorizontal),
    "light_vertical": int(XlPattern.xlPatternLightVertical),
    "light_down": int(XlPattern.xlPatternLightDown),
    "light_up": int(XlPattern.xlPatternLightUp),
    "grid": int(XlPattern.xlPatternGrid),
    "criss_cross": int(XlPattern.xlPatternCrissCross),
    "automatic": int(XlPattern.xlPatternAutomatic),
}

_BORDER_INDEX_MAP: dict[int, str] = {
    5: "diagonal_down",
    6: "diagonal_up",
    7: "left",
    8: "top",
    9: "bottom",
    10: "right",
}

_LINE_STYLE_NAME_TO_CODE: dict[str, int] = {
    "none": int(XlLineStyle.xlLineStyleNone),
    "continuous": int(XlLineStyle.xlContinuous),
    "dash": int(XlLineStyle.xlDash),
    "dot": int(XlLineStyle.xlDot),
    "double": int(XlLineStyle.xlDouble),
    "dash_dot": int(XlLineStyle.xlDashDot),
    "dash_dot_dot": int(XlLineStyle.xlDashDotDot),
    "slant_dash_dot": int(XlLineStyle.xlSlantDashDot),
}

_BORDER_WEIGHT_NAME_TO_CODE: dict[str, int] = {
    "hairline": int(XlBorderWeight.xlHairline),
    "thin": int(XlBorderWeight.xlThin),
    "medium": int(XlBorderWeight.xlMedium),
    "thick": int(XlBorderWeight.xlThick),
}

_HALIGN_NAME_TO_CODE: dict[str, int] = {
    "general": int(XlHAlign.xlHAlignGeneral),
    "left": int(XlHAlign.xlHAlignLeft),
    "center": int(XlHAlign.xlHAlignCenter),
    "right": int(XlHAlign.xlHAlignRight),
    "fill": int(XlHAlign.xlHAlignFill),
    "justify": int(XlHAlign.xlHAlignJustify),
    "center_across_selection": int(XlHAlign.xlHAlignCenterAcrossSelection),
    "distributed": int(XlHAlign.xlHAlignDistributed),
}

_VALIGN_NAME_TO_CODE: dict[str, int] = {
    "top": int(XlVAlign.xlVAlignTop),
    "center": int(XlVAlign.xlVAlignCenter),
    "bottom": int(XlVAlign.xlVAlignBottom),
    "justify": int(XlVAlign.xlVAlignJustify),
    "distributed": int(XlVAlign.xlVAlignDistributed),
}

_LIST_TOTALS_NAME_MAP: dict[int, str] = {
    0: "none",
    1: "sum",
    2: "average",
    3: "count",
    4: "count_nums",
    5: "min",
    6: "max",
    7: "std_dev",
    8: "var",
    9: "custom",
}


class _StyleTargetMixin:
    def __init__(
        self,
        bridge: WorkbookBridge,
        sheet: str,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        areas: tuple[tuple[int, int, int, int], ...] | list[tuple[int, int, int, int]] | None = None,
    ) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._r0 = min(r0, r1)
        self._c0 = min(c0, c1)
        self._r1 = max(r0, r1)
        self._c1 = max(c0, c1)
        if areas:
            self._areas: tuple[tuple[int, int, int, int], ...] = tuple(
                (min(ar0, ar1), min(ac0, ac1), max(ar0, ar1), max(ac0, ac1))
                for ar0, ac0, ar1, ac1 in areas
            )
        else:
            self._areas = ((self._r0, self._c0, self._r1, self._c1),)

    def _tl_style(self) -> dict[str, Any]:
        return self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet)

    def _apply_patch(self, patch: dict[str, Any]) -> None:
        if len(self._areas) == 1:
            self._bridge.apply_style_range(
                self._r0, self._c0, self._r1, self._c1, patch, sheet=self._sheet
            )
            return
        with self._bridge.undo_group("Format Range Areas"):
            for ar0, ac0, ar1, ac1 in self._areas:
                self._bridge.apply_style_range(
                    ar0, ac0, ar1, ac1, patch, sheet=self._sheet
                )


class Font(_StyleTargetMixin):
    """COM-style ``Range.Font`` formatting proxy."""

    @property
    def Name(self) -> str:
        return str(self._tl_style()["font"]["name"])

    @Name.setter
    def Name(self, value: str) -> None:
        self._apply_patch({"font": {"name": str(value)}})

    @property
    def Size(self) -> float:
        return float(self._tl_style()["font"]["size"])

    @Size.setter
    def Size(self, value: float | int) -> None:
        self._apply_patch({"font": {"size": float(value)}})

    @property
    def Bold(self) -> bool:
        return bool(self._tl_style()["font"]["bold"])

    @Bold.setter
    def Bold(self, value: bool) -> None:
        self._apply_patch({"font": {"bold": bool(value)}})

    @property
    def Italic(self) -> bool:
        return bool(self._tl_style()["font"]["italic"])

    @Italic.setter
    def Italic(self, value: bool) -> None:
        self._apply_patch({"font": {"italic": bool(value)}})

    @property
    def Underline(self) -> int:
        raw = str(self._tl_style()["font"].get("underline", "none")).lower()
        code = _UNDERLINE_NAME_TO_CODE.get(raw, int(XlUnderlineStyle.xlUnderlineStyleNone))
        return int(XlUnderlineStyle(code))

    @Underline.setter
    def Underline(self, value: Any) -> None:
        if isinstance(value, bool):
            uval: Any = "single" if value else "none"
        elif isinstance(value, int) and int(value) == 1:
            # Excel users often pass xlContinuous (1) or True to enable single underline.
            uval = "single"
        elif isinstance(value, int):
            uval = int(value)
        else:
            uval = str(value)
        self._apply_patch({"font": {"underline": uval}})

    @property
    def Strikethrough(self) -> bool:
        return bool(self._tl_style()["font"]["strikethrough"])

    @Strikethrough.setter
    def Strikethrough(self, value: bool) -> None:
        self._apply_patch({"font": {"strikethrough": bool(value)}})

    @property
    def Superscript(self) -> bool:
        return str(self._tl_style()["font"].get("vert_align", "none")).lower() == "superscript"

    @Superscript.setter
    def Superscript(self, value: bool) -> None:
        self._apply_patch({"font": {"superscript": bool(value)}})

    @property
    def Subscript(self) -> bool:
        return str(self._tl_style()["font"].get("vert_align", "none")).lower() == "subscript"

    @Subscript.setter
    def Subscript(self, value: bool) -> None:
        self._apply_patch({"font": {"subscript": bool(value)}})

    @property
    def Color(self) -> int:
        rgb = self._tl_style()["font"].get("color_rgb")
        return 0 if rgb is None else rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        self._apply_patch({"font": {"color_rgb": rgb}})

    @property
    def ColorIndex(self) -> int:
        rgb = self._tl_style()["font"].get("color_rgb")
        return -4105 if rgb is None else 1

    @ColorIndex.setter
    def ColorIndex(self, value: int) -> None:
        if int(value) in (-4105, -4142):
            self._apply_patch({"font": {"color_rgb": None}})


class Interior(_StyleTargetMixin):
    """COM-style ``Range.Interior`` fill proxy."""

    @property
    def Color(self) -> int:
        fill = self._tl_style()["fill"]
        if str(fill.get("pattern", "none")).lower() == "none" or fill.get("fg_rgb") is None:
            return 0xFFFFFF
        return rgb_to_bgr(int(fill["fg_rgb"]))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        if rgb is None:
            self._apply_patch({"fill": {"pattern": "none", "fg_rgb": None}})
        else:
            cur_pat = str(self._tl_style()["fill"].get("pattern", "none")).lower()
            patch_fill: dict[str, Any] = {"fg_rgb": rgb}
            if cur_pat == "none":
                patch_fill["pattern"] = "solid"
            self._apply_patch({"fill": patch_fill})

    @property
    def ColorIndex(self) -> int:
        fill = self._tl_style()["fill"]
        if str(fill.get("pattern", "none")).lower() == "none" or fill.get("fg_rgb") is None:
            return -4142
        return 1

    @ColorIndex.setter
    def ColorIndex(self, value: int) -> None:
        if int(value) in (-4142, -4105):
            self._apply_patch({"fill": {"pattern": "none", "fg_rgb": None}})

    @property
    def Pattern(self) -> int:
        pat = str(self._tl_style()["fill"].get("pattern", "none")).lower()
        code = _PATTERN_NAME_TO_CODE.get(pat, int(XlPattern.xlPatternNone))
        return int(XlPattern(code))

    @Pattern.setter
    def Pattern(self, value: Any) -> None:
        self._apply_patch({"fill": {"pattern": value}})


class Border(_StyleTargetMixin):
    """Single border edge proxy for ``Range.Borders(index)``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        sheet: str,
        r0: int,
        c0: int,
        r1: int,
        c1: int,
        edge_key: str,
    ) -> None:
        super().__init__(bridge, sheet, r0, c0, r1, c1)
        self._edge_key = edge_key

    def _edge_dict(self) -> dict[str, Any]:
        return dict(self._tl_style()["borders"][self._edge_key])

    @property
    def LineStyle(self) -> int:
        raw = str(self._edge_dict().get("line_style", "none")).lower()
        code = _LINE_STYLE_NAME_TO_CODE.get(raw, int(XlLineStyle.xlLineStyleNone))
        return int(XlLineStyle(code))

    @LineStyle.setter
    def LineStyle(self, value: Any) -> None:
        if value is None or (isinstance(value, int) and int(value) == -4142):
            self._apply_patch({"borders": {self._edge_key: None}})
            return
        self._apply_patch({"borders": {self._edge_key: {"line_style": value}}})

    @property
    def Weight(self) -> int:
        raw = str(self._edge_dict().get("weight", "thin")).lower()
        code = _BORDER_WEIGHT_NAME_TO_CODE.get(raw, int(XlBorderWeight.xlThin))
        return int(XlBorderWeight(code))

    @Weight.setter
    def Weight(self, value: Any) -> None:
        edge = self._edge_dict()
        patch: dict[str, Any] = {"weight": value}
        if str(edge.get("line_style", "none")).lower() == "none":
            patch["line_style"] = "continuous"
        self._apply_patch({"borders": {self._edge_key: patch}})

    @property
    def Color(self) -> int:
        rgb = self._edge_dict().get("color_rgb")
        return 0 if rgb is None else rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        edge = self._edge_dict()
        patch: dict[str, Any] = {"color_rgb": rgb}
        if rgb is not None and str(edge.get("line_style", "none")).lower() == "none":
            patch["line_style"] = "continuous"
        self._apply_patch({"borders": {self._edge_key: patch}})

    @property
    def ColorIndex(self) -> int:
        rgb = self._edge_dict().get("color_rgb")
        return -4105 if rgb is None else 1

    @ColorIndex.setter
    def ColorIndex(self, value: int) -> None:
        if int(value) in (-4105, -4142):
            self._apply_patch({"borders": {self._edge_key: {"color_rgb": None}}})


class Borders(_StyleTargetMixin):
    """COM-style ``Range.Borders`` collection supporting ``Borders(idx)`` and ``Borders[idx]``."""

    _EDGE_KEYS: tuple[str, ...] = ("left", "right", "top", "bottom")

    @staticmethod
    def _resolve_key(index: int | str | XlBordersIndex) -> str:
        if isinstance(index, str):
            norm = index.strip().lower()
            aliases = {
                "left": "left",
                "xledgeleft": "left",
                "right": "right",
                "xledgeright": "right",
                "top": "top",
                "xledgetop": "top",
                "bottom": "bottom",
                "xledgebottom": "bottom",
                "diagonal_down": "diagonal_down",
                "xldiagonaldown": "diagonal_down",
                "diagonal_up": "diagonal_up",
                "xldiagonalup": "diagonal_up",
            }
            if norm in aliases:
                return aliases[norm]
            raise KeyError(f"Unsupported border index: {index!r}")
        code = int(index)
        if code in _BORDER_INDEX_MAP:
            return _BORDER_INDEX_MAP[code]
        raise KeyError(f"Unsupported border index code: {index!r}")

    def __call__(self, index: int | str | XlBordersIndex) -> Border:
        return self[index]

    def Item(self, index: int | str | XlBordersIndex) -> Border:
        return self[index]

    def __getitem__(self, index: int | str | XlBordersIndex) -> Border:
        key = self._resolve_key(index)
        return Border(self._bridge, self._sheet, self._r0, self._c0, self._r1, self._c1, key)

    @property
    def Count(self) -> int:
        return 6

    @property
    def LineStyle(self) -> int:
        return self[XlBordersIndex.xlEdgeBottom].LineStyle

    @LineStyle.setter
    def LineStyle(self, value: Any) -> None:
        if value is None or (isinstance(value, int) and int(value) == -4142):
            self._apply_patch({"borders": {k: None for k in self._EDGE_KEYS}})
        else:
            self._apply_patch({"borders": {k: {"line_style": value} for k in self._EDGE_KEYS}})

    @property
    def Weight(self) -> int:
        return self[XlBordersIndex.xlEdgeBottom].Weight

    @Weight.setter
    def Weight(self, value: Any) -> None:
        self._apply_patch(
            {"borders": {k: {"line_style": "continuous", "weight": value} for k in self._EDGE_KEYS}}
        )

    @property
    def Color(self) -> int:
        return self[XlBordersIndex.xlEdgeBottom].Color

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        if rgb is None:
            self._apply_patch({"borders": {k: {"color_rgb": None} for k in self._EDGE_KEYS}})
        else:
            self._apply_patch(
                {"borders": {k: {"line_style": "continuous", "color_rgb": rgb} for k in self._EDGE_KEYS}}
            )


def _compose_hf_sections(left: str, center: str, right: str) -> str:
    parts: list[str] = []
    if left:
        parts.append(f"&L{left}")
    if center:
        parts.append(f"&C{center}")
    if right:
        parts.append(f"&R{right}")
    return "".join(parts)


class PageSetup:
    """COM-style ``Worksheet.PageSetup`` with points margins and OOXML print titles/area."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    def _spec(self) -> dict[str, Any]:
        return self._bridge.get_page_setup(self._sheet)

    def _patch(self, patch: dict[str, Any]) -> None:
        self._bridge.set_page_setup(patch, sheet=self._sheet)

    @property
    def Orientation(self) -> int:
        return int(XlPageOrientation(int(self._spec()["orientation_code"])))

    @Orientation.setter
    def Orientation(self, value: Any) -> None:
        self._patch({"orientation": int(value) if not isinstance(value, str) else value})

    @property
    def PaperSize(self) -> int:
        return int(XlPaperSize(int(self._spec()["paper_size_code"])))

    @PaperSize.setter
    def PaperSize(self, value: Any) -> None:
        self._patch({"paper_size": int(value) if not isinstance(value, str) else value})

    @property
    def Zoom(self) -> bool | int:
        sp = self._spec()
        if sp["fit_to_page"]:
            return False
        return int(sp["scale"])

    @Zoom.setter
    def Zoom(self, value: bool | int | float) -> None:
        if isinstance(value, bool):
            self._patch({"fit_to_page": not value})
        else:
            self._patch({"fit_to_page": False, "scale": int(value)})

    @property
    def FitToPagesWide(self) -> int:
        return int(self._spec()["fit_to_width"])

    @FitToPagesWide.setter
    def FitToPagesWide(self, value: int | bool | None) -> None:
        val = 0 if (value is False or value is None) else int(value)
        self._patch({"fit_to_width": val})

    @property
    def FitToPagesTall(self) -> int:
        return int(self._spec()["fit_to_height"])

    @FitToPagesTall.setter
    def FitToPagesTall(self, value: int | bool | None) -> None:
        val = 0 if (value is False or value is None) else int(value)
        self._patch({"fit_to_height": val})

    @property
    def LeftMargin(self) -> float:
        return float(self._spec()["margins"]["left"]) * 72.0

    @LeftMargin.setter
    def LeftMargin(self, value: float | int) -> None:
        self._patch({"margins": {"left": float(value) / 72.0}})

    @property
    def RightMargin(self) -> float:
        return float(self._spec()["margins"]["right"]) * 72.0

    @RightMargin.setter
    def RightMargin(self, value: float | int) -> None:
        self._patch({"margins": {"right": float(value) / 72.0}})

    @property
    def TopMargin(self) -> float:
        return float(self._spec()["margins"]["top"]) * 72.0

    @TopMargin.setter
    def TopMargin(self, value: float | int) -> None:
        self._patch({"margins": {"top": float(value) / 72.0}})

    @property
    def BottomMargin(self) -> float:
        return float(self._spec()["margins"]["bottom"]) * 72.0

    @BottomMargin.setter
    def BottomMargin(self, value: float | int) -> None:
        self._patch({"margins": {"bottom": float(value) / 72.0}})

    @property
    def HeaderMargin(self) -> float:
        return float(self._spec()["margins"]["header"]) * 72.0

    @HeaderMargin.setter
    def HeaderMargin(self, value: float | int) -> None:
        self._patch({"margins": {"header": float(value) / 72.0}})

    @property
    def FooterMargin(self) -> float:
        return float(self._spec()["margins"]["footer"]) * 72.0

    @FooterMargin.setter
    def FooterMargin(self, value: float | int) -> None:
        self._patch({"margins": {"footer": float(value) / 72.0}})

    @property
    def PrintGridlines(self) -> bool:
        return bool(self._spec()["options"]["gridlines"])

    @PrintGridlines.setter
    def PrintGridlines(self, value: bool) -> None:
        self._patch({"options": {"gridlines": bool(value)}})

    @property
    def PrintHeadings(self) -> bool:
        return bool(self._spec()["options"]["headings"])

    @PrintHeadings.setter
    def PrintHeadings(self, value: bool) -> None:
        self._patch({"options": {"headings": bool(value)}})

    @property
    def CenterHorizontally(self) -> bool:
        return bool(self._spec()["options"]["horizontal_centered"])

    @CenterHorizontally.setter
    def CenterHorizontally(self, value: bool) -> None:
        self._patch({"options": {"horizontal_centered": bool(value)}})

    @property
    def CenterVertically(self) -> bool:
        return bool(self._spec()["options"]["vertical_centered"])

    @CenterVertically.setter
    def CenterVertically(self, value: bool) -> None:
        self._patch({"options": {"vertical_centered": bool(value)}})

    @property
    def BlackAndWhite(self) -> bool:
        return bool(self._spec()["black_and_white"])

    @BlackAndWhite.setter
    def BlackAndWhite(self, value: bool) -> None:
        self._patch({"black_and_white": bool(value)})

    @property
    def Draft(self) -> bool:
        return bool(self._spec()["draft"])

    @Draft.setter
    def Draft(self, value: bool) -> None:
        self._patch({"draft": bool(value)})

    @property
    def Order(self) -> int:
        return int(self._spec()["page_order_code"])

    @Order.setter
    def Order(self, value: Any) -> None:
        self._patch({"page_order": int(value) if not isinstance(value, str) else value})

    @property
    def FirstPageNumber(self) -> int:
        v = self._spec().get("first_page_number")
        return -4105 if v is None else int(v)

    @FirstPageNumber.setter
    def FirstPageNumber(self, value: int | None) -> None:
        if value is None or int(value) == -4105:
            self._patch({"first_page_number": None, "use_first_page_number": False})
        else:
            self._patch({"first_page_number": int(value), "use_first_page_number": True})

    def _hf_parts(self, is_footer: bool) -> tuple[str, str, str]:
        key = "odd_footer" if is_footer else "odd_header"
        raw = str(self._spec()["header_footer"].get(key, ""))
        return hms_excel_core.parse_header_footer_sections_py(raw)

    def _set_hf_part(self, is_footer: bool, slot: int, value: str) -> None:
        left, center, right = self._hf_parts(is_footer)
        parts = [left, center, right]
        parts[slot] = "" if value is None else str(value)
        combined = _compose_hf_sections(parts[0], parts[1], parts[2])
        key = "odd_footer" if is_footer else "odd_header"
        self._patch({"header_footer": {key: combined}})

    @property
    def LeftHeader(self) -> str:
        return self._hf_parts(False)[0]

    @LeftHeader.setter
    def LeftHeader(self, value: str) -> None:
        self._set_hf_part(False, 0, value)

    @property
    def CenterHeader(self) -> str:
        return self._hf_parts(False)[1]

    @CenterHeader.setter
    def CenterHeader(self, value: str) -> None:
        self._set_hf_part(False, 1, value)

    @property
    def RightHeader(self) -> str:
        return self._hf_parts(False)[2]

    @RightHeader.setter
    def RightHeader(self, value: str) -> None:
        self._set_hf_part(False, 2, value)

    @property
    def LeftFooter(self) -> str:
        return self._hf_parts(True)[0]

    @LeftFooter.setter
    def LeftFooter(self, value: str) -> None:
        self._set_hf_part(True, 0, value)

    @property
    def CenterFooter(self) -> str:
        return self._hf_parts(True)[1]

    @CenterFooter.setter
    def CenterFooter(self, value: str) -> None:
        self._set_hf_part(True, 1, value)

    @property
    def RightFooter(self) -> str:
        return self._hf_parts(True)[2]

    @RightFooter.setter
    def RightFooter(self, value: str) -> None:
        self._set_hf_part(True, 2, value)

    @property
    def PrintArea(self) -> str:
        areas = self._bridge.get_print_area(self._sheet)
        if not areas:
            return ""
        return ",".join(format_range_a1(r0, c0, r1, c1) for r0, c0, r1, c1 in areas)

    @PrintArea.setter
    def PrintArea(self, value: str | None) -> None:
        if value is None or not str(value).strip():
            self._bridge.set_print_area(None, sheet=self._sheet)
        else:
            self._bridge.set_print_area(str(value), sheet=self._sheet)

    @property
    def PrintTitleRows(self) -> str:
        titles = self._bridge.get_print_titles(self._sheet)
        rr = titles.get("row_range")
        if rr is None:
            return ""
        return f"${rr[0] + 1}:${rr[1] + 1}"

    @PrintTitleRows.setter
    def PrintTitleRows(self, value: str | None) -> None:
        titles = self._bridge.get_print_titles(self._sheet)
        col_range = titles.get("col_range")
        row_range = parse_print_row_range(value)
        self._bridge.set_print_titles(row_range=row_range, col_range=col_range, sheet=self._sheet)

    @property
    def PrintTitleColumns(self) -> str:
        titles = self._bridge.get_print_titles(self._sheet)
        cr = titles.get("col_range")
        if cr is None:
            return ""
        return f"${col_to_letters(cr[0])}:${col_to_letters(cr[1])}"

    @PrintTitleColumns.setter
    def PrintTitleColumns(self, value: str | None) -> None:
        titles = self._bridge.get_print_titles(self._sheet)
        row_range = titles.get("row_range")
        col_range = parse_print_col_range(value)
        self._bridge.set_print_titles(row_range=row_range, col_range=col_range, sheet=self._sheet)


class Name:
    """COM-style ``Name`` entry representing a workbook or worksheet DefinedName."""

    def __init__(self, bridge: WorkbookBridge, name: str, scope: str | None = None) -> None:
        self._bridge = bridge
        self._name = name
        self._scope = scope

    def _entry(self) -> dict[str, Any]:
        target_scope = self._scope.lower() if self._scope else None
        for d in self._bridge.list_defined_names_detailed():
            if str(d["name"]).lower() == self._name.lower():
                d_scope = d.get("scope")
                d_scope_low = str(d_scope).lower() if d_scope else None
                if target_scope is None or d_scope_low == target_scope:
                    return d
        raise KeyError(f"Defined name not found: {self._name!r}")

    @property
    def Name(self) -> str:
        return str(self._entry()["name"])

    @property
    def RefersTo(self) -> str:
        val = str(self._entry()["formula_or_ref"])
        return val if val.startswith("=") else f"={val}"

    @RefersTo.setter
    def RefersTo(self, value: str) -> None:
        cur = self._entry()
        self._bridge.set_defined_name(
            str(cur["name"]),
            str(value),
            scope=cur.get("scope"),
            comment=str(cur.get("comment", "")),
            hidden=bool(cur.get("hidden", False)),
        )

    @property
    def RefersToRange(self) -> Any:
        from .range_obj import Range

        cur = self._entry()
        ref_str = str(cur["formula_or_ref"])
        default_sh = str(cur.get("scope") or self._bridge.active_sheet())
        target_sheet, r0, c0, r1, c1 = parse_a1_ref(default_sh, ref_str)
        return Range(self._bridge, target_sheet, r0, c0, r1, c1)

    @property
    def Visible(self) -> bool:
        return not bool(self._entry().get("hidden", False))

    @Visible.setter
    def Visible(self, value: bool) -> None:
        cur = self._entry()
        self._bridge.set_defined_name(
            str(cur["name"]),
            str(cur["formula_or_ref"]),
            scope=cur.get("scope"),
            comment=str(cur.get("comment", "")),
            hidden=not bool(value),
        )

    @property
    def Comment(self) -> str:
        return str(self._entry().get("comment", ""))

    @Comment.setter
    def Comment(self, value: str) -> None:
        cur = self._entry()
        self._bridge.set_defined_name(
            str(cur["name"]),
            str(cur["formula_or_ref"]),
            scope=cur.get("scope"),
            comment=str(value),
            hidden=bool(cur.get("hidden", False)),
        )

    @property
    def Value(self) -> str:
        return self.RefersTo

    def Delete(self) -> None:
        cur = self._entry()
        self._bridge.delete_defined_name(str(cur["name"]), scope=cur.get("scope"))


class Names:
    """COM-style ``Names`` collection scoped to Workbook (``scope=None``) or Worksheet."""

    def __init__(self, bridge: WorkbookBridge, scope: str | None = None) -> None:
        self._bridge = bridge
        self._scope = scope

    def _entries(self) -> list[dict[str, Any]]:
        all_entries = self._bridge.list_defined_names_detailed()
        if self._scope is None:
            return all_entries
        low = self._scope.lower()
        return [d for d in all_entries if str(d.get("scope") or "").lower() == low]

    @property
    def Count(self) -> int:
        return len(self._entries())

    def Add(
        self,
        Name: str,  # noqa: N803
        RefersTo: Any = None,  # noqa: N803
        Visible: bool = True,  # noqa: N803
        MacroType: Any = None,  # noqa: N803
        ShortcutKey: Any = None,  # noqa: N803
        Category: Any = None,  # noqa: N803
        NameLocal: Any = None,  # noqa: N803
        RefersToLocal: Any = None,  # noqa: N803
        CategoryLocal: Any = None,  # noqa: N803
        RefersToR1C1: Any = None,  # noqa: N803
        RefersToR1C1Local: Any = None,  # noqa: N803
        *,
        Comment: str = "",  # noqa: N803
    ) -> Name:
        del MacroType, ShortcutKey, Category, NameLocal, RefersToLocal, CategoryLocal
        del RefersToR1C1, RefersToR1C1Local
        ref_expr = RefersTo
        if hasattr(ref_expr, "Address") and hasattr(ref_expr, "_sheet"):
            ref_expr = "=" + ref_expr.Address(True, True, External=True)
        self._bridge.set_defined_name(
            str(Name),
            "" if ref_expr is None else str(ref_expr),
            scope=self._scope,
            comment=str(Comment),
            hidden=not bool(Visible),
        )
        return self(str(Name))

    def Item(self, key: int | str) -> Name:
        entries = self._entries()
        if isinstance(key, int):
            if key < 1 or key > len(entries):
                raise IndexError(f"Name index out of range (1-based): {key}")
            d = entries[key - 1]
            return Name(self._bridge, str(d["name"]), d.get("scope"))
        low = str(key).lower()
        for d in entries:
            if str(d["name"]).lower() == low:
                return Name(self._bridge, str(d["name"]), d.get("scope"))
        raise KeyError(f"Defined name not found: {key!r}")

    def __call__(self, key: int | str) -> Name:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Name:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for d in self._entries():
            yield Name(self._bridge, str(d["name"]), d.get("scope"))


class AutoFilterObj:
    """COM-style ``Worksheet.AutoFilter`` or ``ListObject.AutoFilter`` handle."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        sheet: str,
        *,
        table_name: str | None = None,
    ) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._table_name = table_name

    @property
    def Range(self) -> Any:
        from .range_obj import Range

        info = self._bridge.get_auto_filter_info(table_name=self._table_name, sheet=self._sheet)
        if not info or "range" not in info:
            return None
        r0, c0, r1, c1 = info["range"]
        return Range(self._bridge, self._sheet, r0, c0, r1, c1)

    @property
    def FilterMode(self) -> bool:
        info = self._bridge.get_auto_filter_info(table_name=self._table_name, sheet=self._sheet)
        return bool(info and info.get("columns"))

    def ShowAllData(self) -> None:
        self._bridge.clear_auto_filter(table_name=self._table_name, sheet=self._sheet)

    def ApplyFilter(self) -> None:
        self._bridge.reapply_auto_filter(table_name=self._table_name, sheet=self._sheet)


class ListColumn:
    """COM-style ``ListColumn`` representing one column in a ``ListObject``."""

    def __init__(self, table: ListObject, index1: int) -> None:
        self._table = table
        self._index1 = index1

    def _col_meta(self) -> dict[str, Any]:
        cols = self._table._meta()["columns"]
        if self._index1 < 1 or self._index1 > len(cols):
            raise IndexError(f"ListColumn index out of range: {self._index1}")
        return cols[self._index1 - 1]

    @property
    def Index(self) -> int:
        return self._index1

    @property
    def Name(self) -> str:
        return str(self._col_meta()["name"])

    @property
    def Range(self) -> Any:
        from .range_obj import Range

        meta = self._table._meta()
        r0, c0, r1, _c1 = meta["range"]
        col0 = c0 + (self._index1 - 1)
        return Range(self._table._bridge, self._table._sheet, r0, col0, r1, col0)

    @property
    def DataBodyRange(self) -> Any:
        from .range_obj import Range

        meta = self._table._meta()
        r0, c0, r1, _c1 = meta["range"]
        top = r0 + (1 if meta["show_headers"] else 0)
        bot = r1 - (1 if meta["show_totals"] else 0)
        if top > bot:
            return None
        col0 = c0 + (self._index1 - 1)
        return Range(self._table._bridge, self._table._sheet, top, col0, bot, col0)

    @property
    def TotalsCalculation(self) -> int:
        return int(self._col_meta()["totals_calculation_code"])

    @property
    def Total(self) -> Any:
        from .range_obj import Range

        meta = self._table._meta()
        if not meta["show_totals"]:
            return None
        r0, c0, r1, _c1 = meta["range"]
        col0 = c0 + (self._index1 - 1)
        return Range(self._table._bridge, self._table._sheet, r1, col0, r1, col0)

    @TotalsCalculation.setter
    def TotalsCalculation(self, value: int | str) -> None:
        calc = (
            _LIST_TOTALS_NAME_MAP.get(int(value), "none")
            if isinstance(value, int)
            else str(value)
        )
        self._table._bridge.set_table_column_total(
            self._table.Name, self.Name, calc, sheet=self._table._sheet
        )


class ListColumns:
    """1-based COM-style ``ListObject.ListColumns`` collection."""

    def __init__(self, table: ListObject) -> None:
        self._table = table

    @property
    def Count(self) -> int:
        return len(self._table._meta()["columns"])

    def Item(self, key: int | str) -> ListColumn:
        cols = self._table._meta()["columns"]
        if isinstance(key, int):
            if key < 1 or key > len(cols):
                raise IndexError(f"ListColumn index out of range: {key}")
            return ListColumn(self._table, key)
        low = str(key).lower()
        for i, col in enumerate(cols, start=1):
            if str(col["name"]).lower() == low:
                return ListColumn(self._table, i)
        raise KeyError(f"ListColumn not found: {key!r}")

    def __call__(self, key: int | str) -> ListColumn:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> ListColumn:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class ListRow:
    """COM-style ``ListRow`` within a ``ListObject`` body."""

    def __init__(self, table: ListObject, index1: int) -> None:
        self._table = table
        self._index1 = index1

    @property
    def Index(self) -> int:
        return self._index1

    @property
    def Range(self) -> Any:
        from .range_obj import Range

        meta = self._table._meta()
        r0, c0, r1, c1 = meta["range"]
        top = r0 + (1 if meta["show_headers"] else 0)
        bot = r1 - (1 if meta["show_totals"] else 0)
        target_r = top + (self._index1 - 1)
        if target_r < top or target_r > bot:
            raise IndexError(f"ListRow index out of range: {self._index1}")
        return Range(self._table._bridge, self._table._sheet, target_r, c0, target_r, c1)


class ListRows:
    """1-based COM-style ``ListObject.ListRows`` collection."""

    def __init__(self, table: ListObject) -> None:
        self._table = table

    @property
    def Count(self) -> int:
        meta = self._table._meta()
        r0, _c0, r1, _c1 = meta["range"]
        top = r0 + (1 if meta["show_headers"] else 0)
        bot = r1 - (1 if meta["show_totals"] else 0)
        return max(0, bot - top + 1)

    def Item(self, index1: int) -> ListRow:
        if index1 < 1 or index1 > self.Count:
            raise IndexError(f"ListRow index out of range: {index1}")
        return ListRow(self._table, index1)

    def __call__(self, index1: int) -> ListRow:
        return self.Item(index1)

    def __getitem__(self, index1: int) -> ListRow:
        return self.Item(index1)

    def __len__(self) -> int:
        return self.Count


class ListObject:
    """COM-style ``ListObject`` wrapping an Excel Table."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, name: str) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._name = name

    def _meta(self) -> dict[str, Any]:
        low = self._name.lower()
        for tbl in self._bridge.list_tables(self._sheet):
            if str(tbl["name"]).lower() == low:
                return tbl
        raise KeyError(f"ListObject not found: {self._name!r}")

    @property
    def Name(self) -> str:
        return str(self._meta()["name"])

    @Name.setter
    def Name(self, value: str) -> None:
        new_name = str(value)
        self._bridge.update_table(self.Name, new_name=new_name, sheet=self._sheet)
        self._name = new_name

    @property
    def DisplayName(self) -> str:
        return str(self._meta()["display_name"])

    @property
    def Range(self) -> Any:
        from .range_obj import Range

        r0, c0, r1, c1 = self._meta()["range"]
        return Range(self._bridge, self._sheet, r0, c0, r1, c1)

    @property
    def HeaderRowRange(self) -> Any:
        from .range_obj import Range

        meta = self._meta()
        if not meta["show_headers"]:
            return None
        r0, c0, _r1, c1 = meta["range"]
        return Range(self._bridge, self._sheet, r0, c0, r0, c1)

    @property
    def DataBodyRange(self) -> Any:
        from .range_obj import Range

        meta = self._meta()
        r0, c0, r1, c1 = meta["range"]
        top = r0 + (1 if meta["show_headers"] else 0)
        bot = r1 - (1 if meta["show_totals"] else 0)
        if top > bot:
            return None
        return Range(self._bridge, self._sheet, top, c0, bot, c1)

    @property
    def TotalsRowRange(self) -> Any:
        from .range_obj import Range

        meta = self._meta()
        if not meta["show_totals"]:
            return None
        _r0, c0, r1, c1 = meta["range"]
        return Range(self._bridge, self._sheet, r1, c0, r1, c1)

    @property
    def ShowHeaders(self) -> bool:
        return bool(self._meta()["show_headers"])

    @ShowHeaders.setter
    def ShowHeaders(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_headers=bool(value), sheet=self._sheet)

    @property
    def ShowTotals(self) -> bool:
        return bool(self._meta()["show_totals"])

    @ShowTotals.setter
    def ShowTotals(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_totals=bool(value), sheet=self._sheet)

    @property
    def ShowTableStyleFirstColumn(self) -> bool:
        return bool(self._meta()["show_first_column"])

    @ShowTableStyleFirstColumn.setter
    def ShowTableStyleFirstColumn(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_first_column=bool(value), sheet=self._sheet)

    @property
    def ShowTableStyleLastColumn(self) -> bool:
        return bool(self._meta()["show_last_column"])

    @ShowTableStyleLastColumn.setter
    def ShowTableStyleLastColumn(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_last_column=bool(value), sheet=self._sheet)

    @property
    def ShowTableStyleRowStripes(self) -> bool:
        return bool(self._meta()["show_row_stripes"])

    @ShowTableStyleRowStripes.setter
    def ShowTableStyleRowStripes(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_row_stripes=bool(value), sheet=self._sheet)

    @property
    def ShowTableStyleColumnStripes(self) -> bool:
        return bool(self._meta()["show_column_stripes"])

    @ShowTableStyleColumnStripes.setter
    def ShowTableStyleColumnStripes(self, value: bool) -> None:
        self._bridge.update_table(self.Name, show_column_stripes=bool(value), sheet=self._sheet)

    @property
    def TableStyle(self) -> str:
        return str(self._meta()["style_name"])

    @TableStyle.setter
    def TableStyle(self, value: str) -> None:
        self._bridge.update_table(self.Name, style_name=str(value), sheet=self._sheet)

    @property
    def ListColumns(self) -> ListColumns:
        return ListColumns(self)

    @property
    def ListRows(self) -> ListRows:
        return ListRows(self)

    @property
    def AutoFilter(self) -> AutoFilterObj:
        return AutoFilterObj(self._bridge, self._sheet, table_name=self.Name)

    @property
    def ShowAutoFilter(self) -> bool:
        return (
            self._bridge.get_auto_filter_info(table_name=self.Name, sheet=self._sheet)
            is not None
        )

    @ShowAutoFilter.setter
    def ShowAutoFilter(self, value: bool) -> None:
        r0, c0, r1, c1 = self._meta()["range"]
        self._bridge.toggle_auto_filter(
            r0,
            c0,
            r1,
            c1,
            enable=bool(value),
            table_name=self.Name,
            sheet=self._sheet,
        )

    def Resize(self, Range_arg: Any) -> None:  # noqa: N803
        if hasattr(Range_arg, "_r0"):
            r0, c0, r1, c1 = Range_arg._r0, Range_arg._c0, Range_arg._r1, Range_arg._c1
        else:
            _, r0, c0, r1, c1 = parse_a1_ref(self._sheet, str(Range_arg))
        self._bridge.resize_table(self.Name, r0, c0, r1, c1, sheet=self._sheet)

    def Unlist(self) -> None:
        self._bridge.delete_table(self.Name, sheet=self._sheet)

    def Delete(self) -> None:
        self.Unlist()


class ListObjects:
    """COM-style ``Worksheet.ListObjects`` collection."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    @property
    def Count(self) -> int:
        return len(self._bridge.list_tables(self._sheet))

    def Add(
        self,
        SourceType: int = 1,  # noqa: N803
        Source: Any = None,  # noqa: N803
        LinkSource: Any = None,  # noqa: N803
        XlListObjectHasHeaders: int = 1,  # noqa: N803
        Destination: Any = None,  # noqa: N803
        TableStyleName: str | None = None,  # noqa: N803
        *,
        Name: str | None = None,  # noqa: N803
    ) -> ListObject:
        del SourceType, LinkSource, Destination
        if Source is None:
            r0, c0 = self._bridge.active_cell()
            region = self._bridge.detect_current_region(r0, c0, sheet=self._sheet)
            r0, c0, r1, c1 = region if region is not None else (r0, c0, r0, c0)
        elif hasattr(Source, "_r0"):
            r0, c0, r1, c1 = Source._r0, Source._c0, Source._r1, Source._c1
        else:
            _, r0, c0, r1, c1 = parse_a1_ref(self._sheet, str(Source))
        has_hdr = int(XlListObjectHasHeaders) != 2
        created = self._bridge.create_table(
            r0,
            c0,
            r1,
            c1,
            name=Name,
            has_headers=has_hdr,
            style_name=TableStyleName,
            sheet=self._sheet,
        )
        return ListObject(self._bridge, self._sheet, str(created["name"]))

    def Item(self, key: int | str) -> ListObject:
        tables = self._bridge.list_tables(self._sheet)
        if isinstance(key, int):
            if key < 1 or key > len(tables):
                raise IndexError(f"ListObject index out of range: {key}")
            return ListObject(self._bridge, self._sheet, str(tables[key - 1]["name"]))
        low = str(key).lower()
        for t in tables:
            if str(t["name"]).lower() == low:
                return ListObject(self._bridge, self._sheet, str(t["name"]))
        raise KeyError(f"ListObject not found: {key!r}")

    def __call__(self, key: int | str) -> ListObject:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> ListObject:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for t in self._bridge.list_tables(self._sheet):
            yield ListObject(self._bridge, self._sheet, str(t["name"]))


class ChartSeriesObj:
    """COM-style ``Chart.SeriesCollection(i)`` series wrapper."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, chart_id: int, index: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._chart_id = int(chart_id)
        self._index = int(index)  # 0-based series index

    def _spec(self) -> dict[str, Any]:
        return self._bridge.get_chart(self._chart_id)

    def _series_entry(self) -> dict[str, Any]:
        series = self._spec().get("series") or []
        if self._index < 0 or self._index >= len(series):
            raise IndexError(f"Series index out of range: {self._index + 1}")
        return dict(series[self._index])

    def _update_series_entry(self, **patch: Any) -> None:
        spec = self._spec()
        series = [dict(s) for s in (spec.get("series") or [])]
        if self._index < 0 or self._index >= len(series):
            raise IndexError(f"Series index out of range: {self._index + 1}")
        series[self._index].update(patch)
        self._bridge.update_chart(self._chart_id, series=series)

    @property
    def Name(self) -> str:
        s = self._series_entry()
        if s.get("name"):
            return str(s["name"])
        snap = self._bridge.evaluate_chart_snapshot(self._chart_id)
        slist = snap.get("series") or []
        if self._index < len(slist):
            return str(slist[self._index].get("name") or f"Series {self._index + 1}")
        return f"Series {self._index + 1}"

    @Name.setter
    def Name(self, value: str) -> None:
        self._update_series_entry(name=str(value))

    @property
    def ChartType(self) -> int:
        spec = self._spec()
        s = self._series_entry()
        code = s.get("chart_type_code")
        if code is None:
            code = spec["chart_type_code"]
        return int(XlChartType(int(code)))

    @ChartType.setter
    def ChartType(self, value: int | str) -> None:
        self._update_series_entry(chart_type=value)

    @property
    def AxisGroup(self) -> int:
        s = self._series_entry()
        code = s.get("axis_group_code")
        if code is not None:
            return int(XlAxisGroup(int(code)))
        is_sec = str(s.get("axis_group") or "primary").lower() == "secondary"
        return int(XlAxisGroup.xlSecondary if is_sec else XlAxisGroup.xlPrimary)

    @AxisGroup.setter
    def AxisGroup(self, value: int | str) -> None:
        if isinstance(value, str):
            norm = value.strip().lower()
            if norm in ("2", "secondary", "xlsecondary"):
                grp = "secondary"
            elif norm in ("1", "primary", "xlprimary"):
                grp = "primary"
            else:
                raise ValueError(f"Unsupported AxisGroup: {value!r}")
        else:
            code = int(value)
            if code == int(XlAxisGroup.xlSecondary):
                grp = "secondary"
            elif code == int(XlAxisGroup.xlPrimary):
                grp = "primary"
            else:
                raise ValueError(f"Unsupported AxisGroup code: {value!r}")
        self._update_series_entry(axis_group=grp)

    @property
    def Values(self) -> tuple[Any, ...]:
        snap = self._bridge.evaluate_chart_snapshot(self._chart_id)
        slist = snap.get("series") or []
        if self._index < len(slist):
            return tuple(slist[self._index].get("values") or ())
        return ()

    @property
    def HasDataLabels(self) -> bool:
        dl = self._series_entry().get("data_labels")
        return bool(isinstance(dl, dict) and any(dl.get(k) for k in ("show_value", "show_percent", "show_series_name", "show_category")))

    @HasDataLabels.setter
    def HasDataLabels(self, value: bool) -> None:
        if value:
            cur = dict(self._series_entry().get("data_labels") or {})
            cur.setdefault("show_value", True)
            self._update_series_entry(data_labels=cur)
        else:
            self._update_series_entry(data_labels=None)


class ChartSeriesCollection:
    """COM-style ``Chart.SeriesCollection`` 1-based collection."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, chart_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._chart_id = int(chart_id)

    def _series_list(self) -> list[dict[str, Any]]:
        return list(self._bridge.get_chart(self._chart_id).get("series") or [])

    @property
    def Count(self) -> int:
        return len(self._series_list())

    def Item(self, Index: int | str | None = None) -> ChartSeriesCollection | ChartSeriesObj:  # noqa: N803
        if Index is None:
            return self
        sers = self._series_list()
        if isinstance(Index, int):
            if Index < 1 or Index > len(sers):
                raise IndexError(f"Series index out of range (1-based): {Index}")
            return ChartSeriesObj(self._bridge, self._sheet, self._chart_id, Index - 1)
        low = str(Index).strip().lower()
        for idx, s in enumerate(sers):
            nm = str(s.get("name") or f"Series {idx + 1}").strip().lower()
            if nm == low:
                return ChartSeriesObj(self._bridge, self._sheet, self._chart_id, idx)
        raise KeyError(f"Chart series not found: {Index!r}")

    def __call__(self, Index: int | str | None = None) -> ChartSeriesCollection | ChartSeriesObj:
        return self.Item(Index)

    def __getitem__(self, Index: int | str) -> ChartSeriesObj:
        return self.Item(Index)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for idx in range(self.Count):
            yield ChartSeriesObj(self._bridge, self._sheet, self._chart_id, idx)


def _update_chart_axis(
    bridge: WorkbookBridge, chart_id: int, axis_key: str, patch: dict[str, Any]
) -> None:
    spec = bridge.get_chart(chart_id)
    ax = dict(spec.get(axis_key) or {})
    ax.update(patch)
    if axis_key == "secondary_y_axis":
        ax.setdefault("axis_type", "value")
        ax.setdefault("axis_group", "secondary")
    elif axis_key == "secondary_x_axis":
        ax.setdefault("axis_type", "category")
        ax.setdefault("axis_group", "secondary")
    bridge.update_chart(chart_id, **{axis_key: ax})


class ChartTitleObj:
    """COM-style ``Chart.ChartTitle`` wrapper exposing ``.Text`` with ``str`` compatibility."""

    def __init__(self, bridge: WorkbookBridge, chart_id: int) -> None:
        self._bridge = bridge
        self._chart_id = int(chart_id)

    @property
    def Text(self) -> str:
        spec = self._bridge.get_chart(self._chart_id)
        return str(spec.get("title") or "")

    @Text.setter
    def Text(self, value: str | None) -> None:
        if value is None or str(value) == "":
            self._bridge.update_chart(self._chart_id, clear_title=True)
        else:
            self._bridge.update_chart(self._chart_id, title=str(value))

    @property
    def Caption(self) -> str:
        return self.Text

    @Caption.setter
    def Caption(self, value: str | None) -> None:
        self.Text = value

    def Delete(self) -> None:
        self._bridge.update_chart(self._chart_id, clear_title=True)

    def __str__(self) -> str:
        return self.Text

    def __bool__(self) -> bool:
        return self._bridge.get_chart(self._chart_id).get("title") is not None

    def __eq__(self, other: object) -> bool:
        if other is None:
            return self._bridge.get_chart(self._chart_id).get("title") is None
        if isinstance(other, str):
            return self.Text == other
        if isinstance(other, ChartTitleObj):
            return self._bridge is other._bridge and self._chart_id == other._chart_id
        return NotImplemented


class ChartAxisTitle:
    """COM-style ``Axis.AxisTitle`` wrapper exposing ``.Text``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        chart_id: int,
        axis_key: str,
    ) -> None:
        self._bridge = bridge
        self._chart_id = int(chart_id)
        self._axis_key = axis_key

    @property
    def Text(self) -> str:
        spec = self._bridge.get_chart(self._chart_id)
        ax = spec.get(self._axis_key) or {}
        return str(ax.get("title") or "")

    @Text.setter
    def Text(self, value: str | None) -> None:
        title = None if value is None or str(value) == "" else str(value)
        _update_chart_axis(self._bridge, self._chart_id, self._axis_key, {"title": title})


class ChartTickLabels:
    """COM-style ``Axis.TickLabels`` wrapper exposing ``.NumberFormat``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        chart_id: int,
        axis_key: str,
    ) -> None:
        self._bridge = bridge
        self._chart_id = int(chart_id)
        self._axis_key = axis_key

    @property
    def NumberFormat(self) -> str:
        ax = self._bridge.get_chart(self._chart_id).get(self._axis_key) or {}
        return str(ax.get("num_format") or "General")

    @NumberFormat.setter
    def NumberFormat(self, value: str | None) -> None:
        nf = None if value is None or str(value).strip() in ("", "General") else str(value)
        _update_chart_axis(self._bridge, self._chart_id, self._axis_key, {"num_format": nf})


class ChartAxisObj:
    """COM-style ``Chart.Axes(Type, AxisGroup)`` axis object."""

    def __init__(self, bridge: WorkbookBridge, chart_id: int, axis_key: str) -> None:
        self._bridge = bridge
        self._chart_id = int(chart_id)
        self._axis_key = axis_key

    def _ax(self) -> dict[str, Any]:
        return dict(self._bridge.get_chart(self._chart_id).get(self._axis_key) or {})

    def _save_ax(self, patch: dict[str, Any]) -> None:
        _update_chart_axis(self._bridge, self._chart_id, self._axis_key, patch)

    @property
    def HasTitle(self) -> bool:
        return self._ax().get("title") is not None

    @HasTitle.setter
    def HasTitle(self, value: bool) -> None:
        if value:
            if not self._ax().get("title"):
                self._save_ax({"title": "Axis Title"})
        else:
            self._save_ax({"title": None})

    @property
    def AxisTitle(self) -> ChartAxisTitle:
        return ChartAxisTitle(self._bridge, self._chart_id, self._axis_key)

    @property
    def TickLabels(self) -> ChartTickLabels:
        return ChartTickLabels(self._bridge, self._chart_id, self._axis_key)

    @property
    def MinimumScale(self) -> float | None:
        return self._ax().get("min")

    @MinimumScale.setter
    def MinimumScale(self, value: float | None) -> None:
        self._save_ax({"min": None if value is None else float(value)})

    @property
    def MaximumScale(self) -> float | None:
        return self._ax().get("max")

    @MaximumScale.setter
    def MaximumScale(self, value: float | None) -> None:
        self._save_ax({"max": None if value is None else float(value)})

    @property
    def HasMajorGridlines(self) -> bool:
        return bool(self._ax().get("major_gridlines", False))

    @HasMajorGridlines.setter
    def HasMajorGridlines(self, value: bool) -> None:
        self._save_ax({"major_gridlines": bool(value)})


class ChartAxes:
    """COM-style ``Chart.Axes`` helper supporting 1/2 axis type & Primary/Secondary groups."""

    def __init__(self, bridge: WorkbookBridge, chart_id: int) -> None:
        self._bridge = bridge
        self._chart_id = int(chart_id)

    @staticmethod
    def _coerce_axis_type(val: Any) -> int:
        if isinstance(val, str):
            norm = val.strip().lower()
            if norm in ("2", "value", "xlvalue"):
                return 2
            if norm in ("1", "category", "xlcategory"):
                return 1
            if norm in ("3", "series", "xlseriesaxis"):
                return 3
        return int(val)

    @staticmethod
    def _coerce_axis_group(val: Any) -> int:
        if val is None:
            return int(XlAxisGroup.xlPrimary)
        if isinstance(val, str):
            norm = val.strip().lower()
            if norm in ("2", "secondary", "xlsecondary"):
                return int(XlAxisGroup.xlSecondary)
            if norm in ("1", "primary", "xlprimary"):
                return int(XlAxisGroup.xlPrimary)
        return int(val)

    def Item(self, Type: int | str | None = None, AxisGroup: int | str = 1) -> ChartAxes | ChartAxisObj:  # noqa: N803
        if Type is None:
            return self
        t_code = self._coerce_axis_type(Type)
        g_code = self._coerce_axis_group(AxisGroup)
        is_val = t_code == 2
        is_sec = g_code == int(XlAxisGroup.xlSecondary)
        if is_sec:
            key = "secondary_y_axis" if is_val else "secondary_x_axis"
        else:
            key = "y_axis" if is_val else "x_axis"
        return ChartAxisObj(self._bridge, self._chart_id, key)

    def __call__(self, Type: int | str | None = None, AxisGroup: int | str = 1) -> ChartAxes | ChartAxisObj:
        return self.Item(Type, AxisGroup)


class Chart:
    """COM-style ``Chart`` controlling type, title, source data, series, axes, and legend."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, chart_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._chart_id = int(chart_id)

    def _spec(self) -> dict[str, Any]:
        return self._bridge.get_chart(self._chart_id)

    @property
    def ChartType(self) -> int:
        spec = self._spec()
        base_code = int(spec["chart_type_code"])
        series = spec.get("series") or []
        eff_types = {
            int(s["chart_type_code"]) if s.get("chart_type_code") is not None else base_code
            for s in series
        }
        has_sec = bool(spec.get("secondary_y_axis") or spec.get("secondary_x_axis")) or any(
            str(s.get("axis_group") or "primary").lower() == "secondary" for s in series
        )
        if len(eff_types) > 1 or has_sec:
            return int(XlConstants.xlCombination)
        return int(XlChartType(base_code))

    @ChartType.setter
    def ChartType(self, value: int | str) -> None:
        if isinstance(value, str):
            norm = value.strip().lower()
            if norm in ("-4111", "xlcombination", "combination"):
                return
        elif isinstance(value, int) and value == int(XlConstants.xlCombination):
            return
        spec = self._spec()
        series = spec.get("series") or []
        kwargs: dict[str, Any] = {"chart_type": value}
        needs_series_reset = any(
            s.get("chart_type") is not None
            or str(s.get("axis_group") or "primary").lower() == "secondary"
            for s in series
        )
        if needs_series_reset:
            cleaned_series: list[dict[str, Any]] = []
            for s in series:
                ns = dict(s)
                ns.pop("chart_type", None)
                ns.pop("chart_type_code", None)
                ns.pop("axis_group_code", None)
                ns["axis_group"] = "primary"
                cleaned_series.append(ns)
            kwargs["series"] = cleaned_series
        if spec.get("secondary_x_axis") is not None:
            kwargs["clear_secondary_x_axis"] = True
        if spec.get("secondary_y_axis") is not None:
            kwargs["clear_secondary_y_axis"] = True
        self._bridge.update_chart(self._chart_id, **kwargs)

    @property
    def SeriesCollection(self) -> ChartSeriesCollection:
        return ChartSeriesCollection(self._bridge, self._sheet, self._chart_id)

    @property
    def Axes(self) -> ChartAxes:
        return ChartAxes(self._bridge, self._chart_id)

    @property
    def HasTitle(self) -> bool:
        return self._spec().get("title") is not None

    @HasTitle.setter
    def HasTitle(self, value: bool) -> None:
        if value:
            if self._spec().get("title") is None:
                self._bridge.update_chart(self._chart_id, title="Chart Title")
        else:
            self._bridge.update_chart(self._chart_id, clear_title=True)

    @property
    def ChartTitle(self) -> ChartTitleObj:
        return ChartTitleObj(self._bridge, self._chart_id)

    @ChartTitle.setter
    def ChartTitle(self, value: str | None) -> None:
        if value is None:
            self._bridge.update_chart(self._chart_id, clear_title=True)
        else:
            self._bridge.update_chart(self._chart_id, title=str(value))

    @property
    def HasLegend(self) -> bool:
        return bool(self._spec()["show_legend"])

    @HasLegend.setter
    def HasLegend(self, value: bool) -> None:
        self._bridge.update_chart(self._chart_id, show_legend=bool(value))

    def SetSourceData(self, Source: Any, PlotBy: Any = None) -> None:  # noqa: N803
        rect: tuple[str, int, int, int, int] | None = None
        if hasattr(Source, "Address") and hasattr(Source, "_sheet"):
            src_str = "=" + Source.Address(True, True, External=True)
            if hasattr(Source, "_r0") and hasattr(Source, "_r1"):
                rect = (
                    str(Source._sheet),
                    int(Source._r0),
                    int(Source._c0),
                    int(Source._r1),
                    int(Source._c1),
                )
        else:
            raw = str(Source).strip()
            src_str = raw if raw.startswith("=") or not raw else f"={raw}"
            try:
                t_sh, (r0, c0), (r1, c1) = self._bridge.resolve_reference_targets(
                    src_str.lstrip("="), _default_sheet=self._sheet
                )
                rect = (t_sh, int(r0), int(c0), int(r1), int(c1))
            except Exception:
                rect = None
        kwargs: dict[str, Any] = {"source_range": src_str}
        rc_arg: str | None = None
        if PlotBy is not None:
            if isinstance(PlotBy, str):
                rc_arg = PlotBy.strip().lower()
                if rc_arg in ("1", "xlrows", "rows"):
                    rc_arg = "rows"
                elif rc_arg in ("2", "xlcolumns", "columns"):
                    rc_arg = "columns"
            else:
                rc_arg = "rows" if int(PlotBy) == 1 else "columns"
            kwargs["row_col"] = rc_arg
        if rect is not None:
            src_sh, r0, c0, r1, c1 = rect
            spec = self._spec()
            preview = self._bridge.preview_chart_from_selection(
                r0,
                c0,
                r1,
                c1,
                sheet=src_sh,
                chart_type=str(spec.get("chart_type") or "column_clustered"),
                row_col=rc_arg,
            )
            kwargs["series"] = list(preview.get("series") or [])
            kwargs["row_col"] = preview.get("row_col", rc_arg or spec.get("row_col", "columns"))
            if preview.get("source_range"):
                kwargs["source_range"] = preview["source_range"]
        self._bridge.update_chart(self._chart_id, **kwargs)

    def Delete(self) -> None:
        self._bridge.delete_chart(self._chart_id)

    @property
    def PivotLayout(self) -> PivotLayout | None:
        psrc = self._spec().get("pivot_source")
        if not psrc:
            return None
        pid = int(psrc.get("pivot_table_id") or 0)
        if pid <= 0:
            return None
        return PivotLayout(self._bridge, self._sheet, pid)


class PivotLayout:
    """COM-style ``Chart.PivotLayout`` exposing the backing ``PivotTable``."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, pivot_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._pivot_id = int(pivot_id)

    @property
    def PivotTable(self) -> PivotTable:
        for pt in self._bridge.list_pivot_tables(all_sheets=True):
            if int(pt["id"]) == self._pivot_id:
                return PivotTable(self._bridge, str(pt.get("sheet", self._sheet)), self._pivot_id)
        return PivotTable(self._bridge, self._sheet, self._pivot_id)


class ChartObject:
    """COM-style ``ChartObject`` container pairing geometry with ``.Chart``."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, chart_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._chart_id = int(chart_id)

    def _spec(self) -> dict[str, Any]:
        return self._bridge.get_chart(self._chart_id)

    @property
    def Name(self) -> str:
        return str(self._spec().get("drawing_name") or f"Chart {self._chart_id}")

    @Name.setter
    def Name(self, value: str) -> None:
        self._bridge.update_chart(self._chart_id, drawing_name=str(value))

    @property
    def Chart(self) -> Chart:
        return Chart(self._bridge, self._sheet, self._chart_id)

    def _rect(self) -> tuple[float, float, float, float]:
        rect = self._spec().get("rect")
        return tuple(float(v) for v in rect) if rect else (0.0, 0.0, 0.0, 0.0)  # type: ignore[return-value]

    @property
    def Left(self) -> float:
        return self._rect()[0]

    @Left.setter
    def Left(self, value: float) -> None:
        _, y, w, h = self._rect()
        self._bridge.update_chart(self._chart_id, x=float(value), y=y, width=w, height=h)

    @property
    def Top(self) -> float:
        return self._rect()[1]

    @Top.setter
    def Top(self, value: float) -> None:
        x, _, w, h = self._rect()
        self._bridge.update_chart(self._chart_id, x=x, y=float(value), width=w, height=h)

    @property
    def Width(self) -> float:
        return self._rect()[2]

    @Width.setter
    def Width(self, value: float) -> None:
        x, y, _, h = self._rect()
        self._bridge.update_chart(self._chart_id, x=x, y=y, width=float(value), height=h)

    @property
    def Height(self) -> float:
        return self._rect()[3]

    @Height.setter
    def Height(self, value: float) -> None:
        x, y, w, _ = self._rect()
        self._bridge.update_chart(self._chart_id, x=x, y=y, width=w, height=float(value))

    def Delete(self) -> None:
        self._bridge.delete_chart(self._chart_id)


class ChartObjects:
    """COM-style ``Worksheet.ChartObjects`` collection."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    def _list(self) -> list[dict[str, Any]]:
        return self._bridge.list_charts(self._sheet)

    @property
    def Count(self) -> int:
        return len(self._list())

    def Add(
        self,
        Left: float,  # noqa: N803
        Top: float,  # noqa: N803
        Width: float,  # noqa: N803
        Height: float,  # noqa: N803
    ) -> ChartObject:
        pivot_src = None
        if str(self._bridge.active_sheet()).lower() == str(self._sheet).lower():
            ar, ac = self._bridge.active_cell()
            for pt in self._bridge.list_pivot_tables(self._sheet):
                fp = pt.get("occupied_bounds") or pt.get("location_bounds") or pt.get("footprint")
                if fp and len(fp) == 4 and fp[0] <= ar <= fp[2] and fp[1] <= ac <= fp[3]:
                    pivot_src = {
                        "pivot_table_id": int(pt["id"]),
                        "pivot_name": str(pt.get("name") or f"PivotTable{pt['id']}"),
                        "fmt_id": 0,
                    }
                    break
        created = self._bridge.create_chart(
            "column_clustered",
            x=float(Left),
            y=float(Top),
            width=float(Width),
            height=float(Height),
            pivot_source=pivot_src,
            sheet=self._sheet,
        )
        return ChartObject(self._bridge, self._sheet, int(created["id"]))

    def Item(self, key: int | str | None = None) -> ChartObjects | ChartObject:
        if key is None:
            return self
        charts = self._list()
        if isinstance(key, int):
            if 1 <= key <= len(charts):
                return ChartObject(self._bridge, self._sheet, int(charts[key - 1]["id"]))
            raise IndexError(f"ChartObject index out of range: {key}")
        low = str(key).lower()
        for c in charts:
            dname = str(c.get("drawing_name") or "").lower()
            if dname == low:
                return ChartObject(self._bridge, self._sheet, int(c["id"]))
        raise KeyError(f"ChartObject not found: {key!r}")

    def __call__(self, key: int | str | None = None) -> ChartObjects | ChartObject:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> ChartObject:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class PivotField:
    """COM-style ``PivotField`` inside ``PivotTable.PivotFields``."""

    def __init__(self, table: PivotTable, name: str) -> None:
        self._table = table
        self._name = name

    def _field_meta(self) -> dict[str, Any]:
        low = self._name.lower()
        for f in self._table._meta().get("fields", []):
            if str(f["name"]).lower() == low:
                return f
        # Fall back to PivotCache database field definition when field has not been placed yet.
        cache = self._table._bridge.get_pivot_cache(int(self._table._meta()["cache_id"]))
        for cf in cache.get("fields", []):
            if str(cf["name"]).lower() == low:
                return {
                    "name": cf["name"],
                    "orientation": "hidden",
                    "orientation_code": int(XlPivotFieldOrientation.xlHidden),
                    "position": 0,
                    "custom_name": None,
                }
        raise KeyError(f"PivotField not found: {self._name!r}")

    @property
    def Name(self) -> str:
        return str(self._field_meta()["name"])

    @property
    def Orientation(self) -> int:
        return int(XlPivotFieldOrientation(int(self._field_meta()["orientation_code"])))

    @Orientation.setter
    def Orientation(self, value: int | str) -> None:
        meta = self._table._meta()
        fields = list(meta.get("fields", []))
        low = self._name.lower()
        target_ori = value
        updated = False
        new_fields: list[dict[str, Any]] = []
        for f in fields:
            item = dict(f)
            if str(f["name"]).lower() == low:
                item["orientation"] = target_ori
                updated = True
            new_fields.append(item)
        if not updated:
            new_fields.append({"name": self.Name, "orientation": target_ori, "position": len(new_fields)})
        self._table._bridge.update_pivot_table(self._table._pivot_id, fields=new_fields)

    @property
    def Position(self) -> int:
        return int(self._field_meta().get("position", 0)) + 1

    @property
    def LayoutBlankLine(self) -> bool:
        return bool(self._field_meta().get("insert_blank_line", False))

    @LayoutBlankLine.setter
    def LayoutBlankLine(self, value: bool) -> None:
        meta = self._table._meta()
        fields = [dict(f) for f in meta.get("fields", [])]
        low = self._name.lower()
        found = False
        for f in fields:
            if str(f["name"]).lower() == low:
                f["insert_blank_line"] = bool(value)
                found = True
        if not found:
            raise KeyError(f"PivotField '{self._name}' is not placed on a PivotTable axis")
        self._table._bridge.update_pivot_table(self._table._pivot_id, fields=fields)

    def PivotItems(self, Index: str | int | None = None) -> Any:  # noqa: N803
        items = PivotItems(self)
        return items if Index is None else items.Item(Index)

    @property
    def PivotFilters(self) -> PivotFilters:
        return PivotFilters(self)

    def CalculatedItems(self, Index: str | int | None = None) -> Any:  # noqa: N803
        items = PivotCalculatedItems(self._table, self.Name)
        return items if Index is None else items.Item(Index)


class PivotItem:
    """COM-style ``PivotItem`` controlling expand/collapse via ``ShowDetail``."""

    def __init__(self, field: PivotField, label: str) -> None:
        self._field = field
        self._label = str(label)

    @property
    def Name(self) -> str:
        return self._label

    @property
    def ShowDetail(self) -> bool:
        collapsed = [str(s).lower() for s in (self._field._field_meta().get("collapsed_items") or [])]
        return self._label.lower() not in collapsed

    @ShowDetail.setter
    def ShowDetail(self, value: bool) -> None:
        self._field._table._bridge.set_pivot_item_detail(
            self._field._table._pivot_id,
            self._field.Name,
            self._label,
            show_detail=bool(value),
        )


class PivotItems:
    """Collection of ``PivotItem`` labels for a ``PivotField``."""

    def __init__(self, field: PivotField) -> None:
        self._field = field

    def _labels(self) -> list[str]:
        meta = self._field._table._meta()
        cache = self._field._table._bridge.get_pivot_cache(int(meta["cache_id"]))
        low = self._field.Name.lower()
        for cf in cache.get("fields", []):
            if str(cf.get("name", "")).lower() == low:
                return [str(v) for v in (cf.get("shared_items") or [])]
        return []

    @property
    def Count(self) -> int:
        return len(self._labels())

    def Item(self, key: int | str) -> PivotItem:
        labels = self._labels()
        if isinstance(key, int):
            if key < 1 or key > len(labels):
                raise IndexError(f"PivotItem index out of range: {key}")
            return PivotItem(self._field, labels[key - 1])
        skey = str(key)
        for lbl in labels:
            if lbl.lower() == skey.lower():
                return PivotItem(self._field, lbl)
        raise KeyError(f"PivotItem not found: {key!r}")

    def __call__(self, key: int | str | None = None) -> Any:
        return self if key is None else self.Item(key)

    def __getitem__(self, key: int | str) -> PivotItem:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class PivotFilters:
    """COM-style ``PivotField.PivotFilters`` manager."""

    def __init__(self, field: PivotField) -> None:
        self._field = field

    @property
    def Count(self) -> int:
        return len(self._field._field_meta().get("filters") or [])

    def Add(
        self,
        Type: int | str,  # noqa: N803
        DataField: Any = None,  # noqa: N803
        Value1: Any = "",  # noqa: N803
        Value2: Any = None,  # noqa: N803
    ) -> None:
        meta = self._field._table._meta()
        fields = [dict(f) for f in meta.get("fields", [])]
        low = self._field.Name.lower()
        df_name = (
            DataField.Name
            if hasattr(DataField, "Name")
            else (None if DataField is None else str(DataField))
        )
        flt = {
            "filter_type": Type,
            "data_field": df_name,
            "value1": "" if Value1 is None else str(Value1),
            "value2": None if Value2 is None else str(Value2),
        }
        for f in fields:
            if str(f["name"]).lower() == low:
                flts = list(f.get("filters") or [])
                flts.append(flt)
                f["filters"] = flts
                break
        self._field._table._bridge.update_pivot_table(self._field._table._pivot_id, fields=fields)

    def ClearAllFilters(self) -> None:
        meta = self._field._table._meta()
        fields = [dict(f) for f in meta.get("fields", [])]
        low = self._field.Name.lower()
        for f in fields:
            if str(f["name"]).lower() == low:
                f["filters"] = []
                break
        self._field._table._bridge.update_pivot_table(self._field._table._pivot_id, fields=fields)


class PivotCalculatedItems:
    """COM-style ``PivotField.CalculatedItems`` manager."""

    def __init__(self, table: PivotTable, field_name: str) -> None:
        self._table = table
        self._field_name = field_name

    def _items(self) -> list[dict[str, Any]]:
        low = self._field_name.lower()
        return [
            ci
            for ci in (self._table._meta().get("calculated_items") or [])
            if str(ci.get("field_name", "")).lower() == low
        ]

    @property
    def Count(self) -> int:
        return len(self._items())

    def Item(self, key: int | str) -> dict[str, Any]:
        items = self._items()
        if isinstance(key, int):
            if key < 1 or key > len(items):
                raise IndexError(f"CalculatedItem index out of range: {key}")
            return dict(items[key - 1])
        skey = str(key).lower()
        for ci in items:
            if str(ci.get("name", "")).lower() == skey:
                return dict(ci)
        raise KeyError(f"CalculatedItem not found: {key!r}")

    def __call__(self, key: int | str | None = None) -> Any:
        return self if key is None else self.Item(key)

    def __getitem__(self, key: int | str) -> dict[str, Any]:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def Add(self, Name: str, Formula: str) -> dict[str, Any]:  # noqa: N803
        meta = self._table._meta()
        f_low = self._field_name.lower()
        n_low = str(Name).lower()
        cis = [
            dict(ci)
            for ci in (meta.get("calculated_items") or [])
            if not (str(ci.get("field_name", "")).lower() == f_low and str(ci.get("name", "")).lower() == n_low)
        ]
        item = {"field_name": self._field_name, "name": str(Name), "formula": str(Formula)}
        cis.append(item)
        self._table._bridge.update_pivot_table(self._table._pivot_id, calculated_items=cis)
        return item


class PivotFields:
    """COM-style ``PivotTable.PivotFields`` collection."""

    def __init__(self, table: PivotTable) -> None:
        self._table = table

    def _field_names(self) -> list[str]:
        meta = self._table._meta()
        cache = self._table._bridge.get_pivot_cache(int(meta["cache_id"]))
        names = [str(f["name"]) for f in cache.get("fields", [])]
        if names:
            return names
        return [str(f["name"]) for f in meta.get("fields", [])]

    @property
    def Count(self) -> int:
        return len(self._field_names())

    def Item(self, key: int | str) -> PivotField:
        names = self._field_names()
        if isinstance(key, int):
            if key < 1 or key > len(names):
                raise IndexError(f"PivotField index out of range: {key}")
            return PivotField(self._table, names[key - 1])
        low = str(key).lower()
        for nm in names:
            if nm.lower() == low:
                return PivotField(self._table, nm)
        raise KeyError(f"PivotField not found: {key!r}")

    def __call__(self, key: int | str) -> PivotField:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> PivotField:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class PivotTable:
    """COM-style ``PivotTable`` wrapper."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, pivot_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._pivot_id = int(pivot_id)

    def _meta(self) -> dict[str, Any]:
        return self._bridge.get_pivot_table(self._pivot_id)

    @property
    def Name(self) -> str:
        return str(self._meta()["name"])

    @Name.setter
    def Name(self, value: str) -> None:
        self._bridge.update_pivot_table(self._pivot_id, name=str(value))

    @property
    def TableRange1(self) -> Any:
        from .range_obj import Range

        b = self._meta().get("location_bounds")
        if b is None:
            return None
        return Range(self._bridge, self._sheet, b[0], b[1], b[2], b[3])

    @property
    def TableRange2(self) -> Any:
        from .range_obj import Range

        b = self._meta().get("occupied_bounds") or self._meta().get("location_bounds")
        if b is None:
            return None
        return Range(self._bridge, self._sheet, b[0], b[1], b[2], b[3])

    @property
    def RowGrand(self) -> bool:
        return bool(self._meta()["row_grand_totals"])

    @RowGrand.setter
    def RowGrand(self, value: bool) -> None:
        self._bridge.update_pivot_table(self._pivot_id, row_grand_totals=bool(value))

    @property
    def ColumnGrand(self) -> bool:
        return bool(self._meta()["col_grand_totals"])

    @ColumnGrand.setter
    def ColumnGrand(self, value: bool) -> None:
        self._bridge.update_pivot_table(self._pivot_id, col_grand_totals=bool(value))

    @property
    def RepeatAllLabels(self) -> int:
        return 2 if bool(self._meta().get("repeat_all_labels", True)) else 1

    @RepeatAllLabels.setter
    def RepeatAllLabels(self, value: int | bool) -> None:
        rep = bool(value) if isinstance(value, bool) else int(value) != 1
        self._bridge.update_pivot_table(self._pivot_id, repeat_all_labels=rep)

    def RowAxisLayout(self, RowLayout: int | str) -> dict[str, Any]:  # noqa: N803
        is_compact = (
            int(RowLayout) == 0
            if isinstance(RowLayout, int)
            else str(RowLayout).strip().lower() in ("compact", "xlcompactrow")
        )
        return self._bridge.update_pivot_table(
            self._pivot_id,
            report_layout=RowLayout,
            compact_layout=is_compact,
        )

    @property
    def PivotFields(self) -> PivotFields:
        return PivotFields(self)

    @property
    def PivotChart(self) -> Chart | None:
        for ch in self._bridge.list_charts(all_sheets=True):
            ps = ch.get("pivot_source")
            if isinstance(ps, dict) and int(ps.get("pivot_table_id") or 0) == self._pivot_id:
                return Chart(self._bridge, str(ch.get("sheet", self._sheet)), int(ch["id"]))
        return None

    def CreatePivotChart(
        self,
        ChartType: str | int = "column_clustered",  # noqa: N803
        Left: float = 360.0,  # noqa: N803
        Top: float = 20.0,  # noqa: N803
        Width: float = 420.0,  # noqa: N803
        Height: float = 260.0,  # noqa: N803
        Title: str | None = None,  # noqa: N803
    ) -> Chart:
        pname = self.Name
        ch = self._bridge.create_chart(
            chart_type=ChartType,
            title=Title or f"{pname} Chart",
            x=float(Left),
            y=float(Top),
            width=float(Width),
            height=float(Height),
            pivot_source={"pivot_table_id": self._pivot_id, "pivot_name": pname, "fmt_id": 0},
            sheet=self._sheet,
        )
        return Chart(self._bridge, self._sheet, int(ch["id"]))

    def RefreshTable(self) -> dict[str, Any]:
        return self._bridge.refresh_pivot_table(self._pivot_id)

    def AddDataField(
        self,
        Field: PivotField | str,  # noqa: N803
        Caption: str | None = None,  # noqa: N803
        Function: int | str = "sum",  # noqa: N803
    ) -> None:
        fname = Field.Name if isinstance(Field, PivotField) else str(Field)
        meta = self._meta()
        dfs = [dict(df) for df in meta.get("data_fields", [])]
        dfs.append({"field_name": fname, "caption": Caption, "function": Function})
        self._bridge.update_pivot_table(self._pivot_id, data_fields=dfs)

    def Delete(self) -> None:
        self._bridge.delete_pivot_table(self._pivot_id)


class PivotTables:
    """COM-style ``Worksheet.PivotTables`` collection."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    def _list(self) -> list[dict[str, Any]]:
        return self._bridge.list_pivot_tables(self._sheet)

    @property
    def Count(self) -> int:
        return len(self._list())

    def Item(self, key: int | str) -> PivotTable:
        pts = self._list()
        if isinstance(key, int):
            if key < 1 or key > len(pts):
                raise IndexError(f"PivotTable index out of range: {key}")
            return PivotTable(self._bridge, self._sheet, int(pts[key - 1]["id"]))
        low = str(key).lower()
        for pt in pts:
            if str(pt["name"]).lower() == low:
                return PivotTable(self._bridge, self._sheet, int(pt["id"]))
        raise KeyError(f"PivotTable not found: {key!r}")

    def __call__(self, key: int | str) -> PivotTable:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> PivotTable:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class Shape:
    """COM-style floating ``Shape`` wrapper."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, drawing_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._drawing_id = int(drawing_id)

    def _meta(self) -> dict[str, Any]:
        for d in self._bridge.list_drawings(self._sheet):
            if int(d["id"]) == self._drawing_id:
                return d
        raise KeyError(f"Shape not found: {self._drawing_id}")

    @property
    def Name(self) -> str:
        return str(self._meta()["name"])

    @Name.setter
    def Name(self, value: str) -> None:
        self._bridge.update_drawing(self._drawing_id, name=str(value), sheet=self._sheet)

    @property
    def Text(self) -> str:
        return str(self._meta().get("text", ""))

    @Text.setter
    def Text(self, value: str) -> None:
        self._bridge.update_drawing(self._drawing_id, text=str(value), sheet=self._sheet)

    @property
    def CameraRange(self) -> str:
        return str(self._meta().get("camera_range") or "")

    @CameraRange.setter
    def CameraRange(self, value: str) -> None:
        self._bridge.update_camera_picture_range(
            self._drawing_id, str(value), sheet=self._sheet
        )

    def Delete(self) -> None:
        self._bridge.delete_drawing(self._drawing_id, sheet=self._sheet)


# MsoAutoShapeType
_AUTO_SHAPES = {
    1: "rect", 2: "parallelogram", 3: "trapezoid", 4: "diamond", 5: "roundRect", 6: "octagon", 7: "triangle", 8: "rtTriangle",
    9: "ellipse", 10: "hexagon", 11: "plus", 12: "pentagon", 13: "can", 14: "cube", 15: "bevel", 33: "rightArrow", 34: "leftArrow",
    35: "upArrow", 36: "downArrow", 37: "leftRightArrow", 38: "upDownArrow", 51: "homePlate", 52: "chevron", 92: "star5",
}


class Shapes:
    """COM-style ``Worksheet.Shapes`` collection."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    @property
    def Count(self) -> int:
        return len(self._bridge.list_drawings(self._sheet))

    def AddShape(
        self,
        Type: str | int,  # noqa: N803
        Left: float,  # noqa: N803
        Top: float,  # noqa: N803
        Width: float,  # noqa: N803
        Height: float,  # noqa: N803
        Name: str | None = None,  # noqa: N803
        Text: str = "",  # noqa: N803
    ) -> Shape:
        preset = _AUTO_SHAPES.get(Type, "rect") if isinstance(Type, int) else str(Type)
        created = self._bridge.insert_shape(
            preset, text=str(Text), x=float(Left), y=float(Top), width=float(Width), height=float(Height), name=Name, sheet=self._sheet
        )
        return Shape(self._bridge, self._sheet, int(created["id"]))

    def AddCameraPicture(
        self,
        CellRange: str,  # noqa: N803
        Left: float = 0.0,  # noqa: N803
        Top: float = 0.0,  # noqa: N803
        Width: float = 180.0,  # noqa: N803
        Height: float = 90.0,  # noqa: N803
        Name: str | None = None,  # noqa: N803
    ) -> Shape:
        created = self._bridge.add_camera_picture(
            str(CellRange),
            x=float(Left),
            y=float(Top),
            width=float(Width),
            height=float(Height),
            name=Name,
            sheet=self._sheet,
        )
        return Shape(self._bridge, self._sheet, int(created["id"]))

    def Item(self, key: int | str) -> Shape:
        items = self._bridge.list_drawings(self._sheet)
        if isinstance(key, int):
            if key < 1 or key > len(items):
                raise IndexError(f"Shape index out of range: {key}")
            return Shape(self._bridge, self._sheet, int(items[key - 1]["id"]))
        low = str(key).lower()
        for item in items:
            if str(item["name"]).lower() == low:
                return Shape(self._bridge, self._sheet, int(item["id"]))
        raise KeyError(f"Shape not found: {key!r}")

    def __call__(self, key: int | str) -> Shape:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> Shape:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count


class _CfColorProxy:
    """COM ``FormatColor`` / ``BarColor`` color setter updating a CF rule live."""

    def __init__(self, getter, setter) -> None:
        self._getter = getter
        self._setter = setter

    @property
    def Color(self) -> int:
        rgb = self._getter()
        return rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        if rgb is None:
            raise ValueError(f"Invalid conditional format color: {value!r}")
        self._setter(rgb)


class _ColorScaleCriterion:
    """1-based item inside ``FormatCondition.ColorScaleCriteria``."""

    def __init__(self, cond: FormatCondition, idx0: int) -> None:
        self._cond = cond
        self._idx0 = idx0

    @property
    def FormatColor(self) -> _CfColorProxy:
        def _get() -> int:
            pts = self._cond._meta()["points"]
            return int(pts[self._idx0][1])

        def _set(rgb: int) -> None:
            def _mut(kind: dict[str, Any]) -> None:
                pts = list(kind["points"])
                cfvo, _old = pts[self._idx0]
                pts[self._idx0] = (cfvo, int(rgb))
                kind["points"] = pts

            self._cond._mutate_kind(_mut)

        return _CfColorProxy(_get, _set)

    @property
    def Type(self) -> str:
        return str(self._cond._meta()["points"][self._idx0][0]["cfvo_type"])

    @Type.setter
    def Type(self, value: int | str) -> None:
        def _mut(kind: dict[str, Any]) -> None:
            pts = list(kind["points"])
            cfvo, rgb = pts[self._idx0]
            nc = dict(cfvo)
            nc["cfvo_type"] = value
            pts[self._idx0] = (nc, rgb)
            kind["points"] = pts

        self._cond._mutate_kind(_mut)

    @property
    def Value(self) -> Any:
        return self._cond._meta()["points"][self._idx0][0].get("val")

    @Value.setter
    def Value(self, value: Any) -> None:
        def _mut(kind: dict[str, Any]) -> None:
            pts = list(kind["points"])
            cfvo, rgb = pts[self._idx0]
            nc = dict(cfvo)
            nc["val"] = value
            pts[self._idx0] = (nc, rgb)
            kind["points"] = pts

        self._cond._mutate_kind(_mut)


class _CfFontProxy:
    """COM ``FormatCondition.Font`` proxy modifying conditional rule DXF font cleanly."""

    def __init__(self, cond: FormatCondition) -> None:
        self._cond = cond

    def _font_dict(self) -> dict[str, Any]:
        dxf_id = self._cond._meta().get("dxf_id")
        if dxf_id is None:
            return {}
        dxf = self._cond._bridge.get_dxf(int(dxf_id)) or {}
        return dict(dxf.get("font") or {})

    def _set_font_field(self, key: str, value: Any) -> None:
        def _mut(dxf: dict[str, Any]) -> None:
            font = dict(dxf.get("font") or {})
            font[key] = value
            dxf["font"] = font

        self._cond._mutate_dxf(_mut)

    @property
    def Bold(self) -> bool:
        return bool(self._font_dict().get("bold", False))

    @Bold.setter
    def Bold(self, value: bool) -> None:
        self._set_font_field("bold", bool(value))

    @property
    def Italic(self) -> bool:
        return bool(self._font_dict().get("italic", False))

    @Italic.setter
    def Italic(self, value: bool) -> None:
        self._set_font_field("italic", bool(value))

    @property
    def Strikethrough(self) -> bool:
        return bool(self._font_dict().get("strikethrough", False))

    @Strikethrough.setter
    def Strikethrough(self, value: bool) -> None:
        self._set_font_field("strikethrough", bool(value))

    @property
    def Underline(self) -> int:
        raw = self._font_dict().get("underline") or "none"
        return _UNDERLINE_NAME_TO_CODE.get(str(raw).lower(), int(XlUnderlineStyle.xlUnderlineStyleNone))

    @Underline.setter
    def Underline(self, value: int | str) -> None:
        self._set_font_field("underline", value)

    @property
    def Name(self) -> str | None:
        return self._font_dict().get("name")

    @Name.setter
    def Name(self, value: str) -> None:
        self._set_font_field("name", str(value))

    @property
    def Color(self) -> int:
        rgb = self._font_dict().get("color_rgb")
        return 0 if rgb is None else rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        self._set_font_field("color_rgb", coerce_color_to_rgb(value))


class _CfInteriorProxy:
    """COM ``FormatCondition.Interior`` proxy modifying conditional rule DXF fill cleanly."""

    def __init__(self, cond: FormatCondition) -> None:
        self._cond = cond

    def _fill_dict(self) -> dict[str, Any]:
        dxf_id = self._cond._meta().get("dxf_id")
        if dxf_id is None:
            return {}
        dxf = self._cond._bridge.get_dxf(int(dxf_id)) or {}
        return dict(dxf.get("fill") or {})

    @property
    def Color(self) -> int:
        rgb = self._fill_dict().get("fg_rgb")
        return -4142 if rgb is None else rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)

        def _mut(dxf: dict[str, Any]) -> None:
            fill = dict(dxf.get("fill") or {})
            if rgb is None:
                fill["pattern"] = "none"
                fill["fg_rgb"] = None
            else:
                fill["pattern"] = "solid"
                fill["fg_rgb"] = int(rgb)
            dxf["fill"] = fill

        self._cond._mutate_dxf(_mut)


class FormatCondition:
    """COM-style ``FormatCondition`` / ``ColorScale`` / ``Databar`` / ``IconSetCondition`` wrapper."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, rule_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._id = int(rule_id)

    def _meta(self) -> dict[str, Any]:
        for rule in self._bridge.list_cf_rules(self._sheet):
            if int(rule["id"]) == self._id:
                return rule
        raise KeyError(f"Conditional format rule not found: id={self._id}")

    def _mutate_kind(self, fn: Any) -> None:
        rule_dict = dict(self._meta())
        fn(rule_dict)
        self._bridge.update_cf_rule(self._id, rule=rule_dict, sheet=self._sheet)

    def _mutate_dxf(self, fn: Any) -> None:
        rule_dict = dict(self._meta())
        dxf_id = rule_dict.pop("dxf_id", None)
        dxf = dict(self._bridge.get_dxf(int(dxf_id)) or {}) if dxf_id is not None else {}
        fn(dxf)
        rule_dict["dxf"] = dxf
        self._bridge.update_cf_rule(self._id, rule=rule_dict, sheet=self._sheet)

    @property
    def Font(self) -> _CfFontProxy:
        return _CfFontProxy(self)

    @property
    def Interior(self) -> _CfInteriorProxy:
        return _CfInteriorProxy(self)

    @property
    def Operator(self) -> Any:
        m = self._meta()
        return m.get("operator") if m.get("kind") == "cell_is" else m.get("op")

    @Operator.setter
    def Operator(self, value: int | str) -> None:
        def _mut(k: dict[str, Any]) -> None:
            key = "op" if k.get("kind") == "text_rule" else "operator"
            k[key] = value

        self._mutate_kind(_mut)

    @property
    def Formula1(self) -> Any:
        m = self._meta()
        kind = m.get("kind")
        if kind == "cell_is":
            return m.get("formula1")
        if kind == "expression":
            return m.get("formula")
        if kind == "text_rule":
            return m.get("text")
        if kind == "time_period":
            return m.get("period")
        if kind == "unique_duplicate":
            return m.get("unique")
        if kind == "top_bottom":
            return m.get("rank")
        return None

    @Formula1.setter
    def Formula1(self, value: Any) -> None:
        def _mut(k: dict[str, Any]) -> None:
            kind = k.get("kind")
            if kind == "cell_is":
                k["formula1"] = "" if value is None else str(value)
            elif kind == "expression":
                k["formula"] = "" if value is None else str(value)
            elif kind == "text_rule":
                k["text"] = "" if value is None else str(value)
            elif kind == "time_period":
                k["period"] = value
            elif kind == "unique_duplicate":
                k["unique"] = _coerce_bool_flag(value, True)
            elif kind == "top_bottom":
                k["rank"] = int(float(value))

        self._mutate_kind(_mut)

    @property
    def Formula2(self) -> Any:
        return self._meta().get("formula2")

    @Formula2.setter
    def Formula2(self, value: Any) -> None:
        self._mutate_kind(
            lambda k: k.__setitem__("formula2", None if value is None else str(value))
        )

    def __getitem__(self, key: str) -> Any:
        return self._meta()[key]

    def get(self, key: str, default: Any = None) -> Any:
        return self._meta().get(key, default)

    @property
    def Priority(self) -> int:
        return int(self._meta()["priority"])

    @Priority.setter
    def Priority(self, value: int) -> None:
        self._bridge.update_cf_rule(self._id, priority=int(value), sheet=self._sheet)

    @property
    def StopIfTrue(self) -> bool:
        return bool(self._meta()["stop_if_true"])

    @StopIfTrue.setter
    def StopIfTrue(self, value: bool) -> None:
        self._bridge.update_cf_rule(self._id, stop_if_true=bool(value), sheet=self._sheet)

    @property
    def TopBottom(self) -> int:
        return 1 if self._meta().get("bottom", False) else 0

    @TopBottom.setter
    def TopBottom(self, value: int | str) -> None:
        is_bot = int(value) == 1 if not isinstance(value, str) else value.lower() == "bottom"
        self._mutate_kind(lambda k: k.__setitem__("bottom", is_bot))

    @property
    def Percent(self) -> bool:
        return bool(self._meta().get("percent", False))

    @Percent.setter
    def Percent(self, value: bool) -> None:
        self._mutate_kind(lambda k: k.__setitem__("percent", bool(value)))

    @property
    def Rank(self) -> int:
        return int(self._meta().get("rank", 10))

    @Rank.setter
    def Rank(self, value: int) -> None:
        self._mutate_kind(lambda k: k.__setitem__("rank", int(value)))

    @property
    def AboveBelow(self) -> int:
        k = self._meta()
        above = bool(k.get("above", True))
        eq = bool(k.get("equal_average", False))
        return {(True, False): 0, (False, False): 1, (True, True): 2, (False, True): 3}[
            (above, eq)
        ]

    @AboveBelow.setter
    def AboveBelow(self, value: int) -> None:
        code = int(value)
        mapping = {0: (True, False), 1: (False, False), 2: (True, True), 3: (False, True)}
        above, eq = mapping.get(code, (True, False))

        def _mut(k: dict[str, Any]) -> None:
            k["above"] = above
            k["equal_average"] = eq

        self._mutate_kind(_mut)

    @property
    def NumStdDev(self) -> int:
        return int(self._meta().get("std_dev") or 0)

    @NumStdDev.setter
    def NumStdDev(self, value: int | None) -> None:
        self._mutate_kind(
            lambda k: k.__setitem__("std_dev", None if not value else int(value))
        )

    def ColorScaleCriteria(self, index: int) -> _ColorScaleCriterion:
        pts = self._meta().get("points", [])
        idx1 = int(index)
        if idx1 < 1 or idx1 > len(pts):
            raise IndexError(f"ColorScaleCriteria index out of range: {idx1}")
        return _ColorScaleCriterion(self, idx1 - 1)

    @property
    def BarColor(self) -> _CfColorProxy:
        return _CfColorProxy(
            lambda: int(self._meta()["color_rgb"]),
            lambda rgb: self._mutate_kind(lambda k: k.__setitem__("color_rgb", int(rgb))),
        )

    @property
    def ShowValue(self) -> bool:
        return bool(self._meta().get("show_value", True))

    @ShowValue.setter
    def ShowValue(self, value: bool) -> None:
        self._mutate_kind(lambda k: k.__setitem__("show_value", bool(value)))

    @property
    def IconSet(self) -> Any:
        return self._meta().get("icon_set")

    @IconSet.setter
    def IconSet(self, value: int | str) -> None:
        self._mutate_kind(lambda k: k.__setitem__("icon_set", value))

    @property
    def ReverseOrder(self) -> bool:
        return bool(self._meta().get("reverse", False))

    @ReverseOrder.setter
    def ReverseOrder(self, value: bool) -> None:
        self._mutate_kind(lambda k: k.__setitem__("reverse", bool(value)))

    @property
    def ShowIconOnly(self) -> bool:
        return not bool(self._meta().get("show_value", True))

    @ShowIconOnly.setter
    def ShowIconOnly(self, value: bool) -> None:
        self._mutate_kind(lambda k: k.__setitem__("show_value", not bool(value)))

    def Delete(self) -> None:
        self._bridge.delete_cf_rule(self._id, sheet=self._sheet)


def _coerce_bool_flag(raw: Any, default: bool = True) -> bool:
    if raw is None:
        return default
    if isinstance(raw, bool):
        return raw
    if isinstance(raw, (int, float)):
        return bool(raw)
    s = str(raw).strip().lower()
    if s in ("false", "0", "no", "duplicate"):
        return False
    if s in ("true", "1", "yes", "unique"):
        return True
    return default


class FormatConditions(_StyleTargetMixin):
    """COM-style ``Range.FormatConditions`` proxy supporting all CF types & multi-area sqrefs."""

    @property
    def Count(self) -> int:
        return len(self._bridge.list_cf_rules(self._sheet))

    def Item(self, key: int) -> FormatCondition:
        rules = self._bridge.list_cf_rules(self._sheet)
        idx1 = int(key)
        if idx1 < 1 or idx1 > len(rules):
            raise IndexError(f"FormatCondition index out of range: {idx1}")
        return FormatCondition(self._bridge, self._sheet, int(rules[idx1 - 1]["id"]))

    def __call__(self, key: int) -> FormatCondition:
        return self.Item(key)

    def __getitem__(self, key: int) -> FormatCondition:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def Add(
        self,
        Type: int | str,  # noqa: N803
        Operator: int | str | None = None,  # noqa: N803
        Formula1: Any = None,  # noqa: N803
        Formula2: Any = None,  # noqa: N803
    ) -> FormatCondition:
        t_code = int(Type) if isinstance(Type, int) else Type
        if t_code == 3:
            return self.AddColorScale(2)
        if t_code == 4:
            return self.AddDatabar()
        if t_code == 6:
            return self.AddIconSetCondition()

        if t_code == 1 or str(t_code).lower() in ("cell_is", "cell_value", "xlcellvalue"):
            rule: dict[str, Any] = {
                "kind": "cell_is",
                "operator": 3 if Operator is None else Operator,
                "formula1": "" if Formula1 is None else str(Formula1),
            }
            if Formula2 is not None:
                rule["formula2"] = str(Formula2)
        elif t_code == 2 or str(t_code).lower() in ("expression", "xlexpression"):
            rule = {"kind": "expression", "formula": "" if Formula1 is None else str(Formula1)}
        elif t_code == 5 or str(t_code).lower() in ("top10", "top_bottom", "xltop10"):
            rank = int(float(Formula1)) if Formula1 is not None else 10
            bottom = int(Operator) == 1 if isinstance(Operator, int) else False
            rule = {"kind": "top_bottom", "bottom": bottom, "percent": False, "rank": rank}
        elif t_code == 8 or str(t_code).lower() in ("unique_values", "unique_duplicate", "xluniquevalues"):
            rule = {"kind": "unique_duplicate", "unique": _coerce_bool_flag(Formula1, True)}
        elif t_code == 9 or str(t_code).lower() in ("contains_text", "text_rule", "xltextstring"):
            rule = {
                "kind": "text_rule",
                "op": 0 if Operator is None else Operator,
                "text": "" if Formula1 is None else str(Formula1),
            }
        elif t_code in (10, 13):
            rule = {"kind": "blanks", "invert": t_code == 13}
        elif t_code == 11 or str(t_code).lower() in ("time_period", "xltimeperiod"):
            if Formula1 is None:
                period: Any = 0
            elif isinstance(Formula1, int):
                period = int(Formula1)
            elif str(Formula1).strip().lstrip("-").isdigit():
                period = int(str(Formula1).strip())
            else:
                period = str(Formula1)
            rule = {"kind": "time_period", "period": period}
        elif t_code == 12 or str(t_code).lower() in ("above_average", "xlaboveaveragecondition"):
            rule = {"kind": "above_average", "above": True, "equal_average": False}
        elif t_code in (16, 17):
            rule = {"kind": "errors", "invert": t_code == 17}
        else:
            rule = {"kind": str(Type), "formula": "" if Formula1 is None else str(Formula1)}

        created = self._bridge.add_cf_rule(list(self._areas), rule, sheet=self._sheet)
        return FormatCondition(self._bridge, self._sheet, int(created["id"]))

    def AddColorScale(self, ColorScaleType: int = 2) -> FormatCondition:  # noqa: N803
        n = int(ColorScaleType)
        if n == 3:
            pts: list[tuple[dict[str, Any], int]] = [
                ({"cfvo_type": "min"}, 0xF8696B),
                ({"cfvo_type": "percentile", "value": "50"}, 0xFFEB84),
                ({"cfvo_type": "max"}, 0x63BE7B),
            ]
        elif n == 2:
            pts = [
                ({"cfvo_type": "min"}, 0xF8696B),
                ({"cfvo_type": "max"}, 0x63BE7B),
            ]
        else:
            raise ValueError(f"ColorScaleType must be 2 or 3, got {n}")
        created = self._bridge.add_cf_rule(
            list(self._areas), {"kind": "color_scale", "points": pts}, sheet=self._sheet
        )
        return FormatCondition(self._bridge, self._sheet, int(created["id"]))

    def AddDatabar(self) -> FormatCondition:
        created = self._bridge.add_cf_rule(
            list(self._areas),
            {"kind": "data_bar", "color_rgb": 0x638EC6, "gradient": True, "show_value": True},
            sheet=self._sheet,
        )
        return FormatCondition(self._bridge, self._sheet, int(created["id"]))

    def AddIconSetCondition(self) -> FormatCondition:
        created = self._bridge.add_cf_rule(
            list(self._areas),
            {"kind": "icon_set", "icon_set": 4, "reverse": False, "show_value": True},
            sheet=self._sheet,
        )
        return FormatCondition(self._bridge, self._sheet, int(created["id"]))

    def Delete(self) -> None:
        for ar0, ac0, ar1, ac1 in self._areas:
            self._bridge.clear_cf_rules(ar0, ac0, ar1, ac1, sheet=self._sheet)


class Validation(_StyleTargetMixin):
    """COM-style ``Range.Validation`` proxy."""

    def Delete(self) -> None:
        self._bridge.delete_validation(
            self._r0, self._c0, self._r1, self._c1, sheet=self._sheet
        )


class DisplayFormatInterior:
    """COM-style read-only ``Range.DisplayFormat.Interior`` including CF fill overrides."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, r0: int, c0: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._r0 = int(r0)
        self._c0 = int(c0)

    def _effective_rgb(self) -> int | None:
        cf_map = self._bridge.evaluate_cf_viewport(
            self._r0, self._c0, self._r0, self._c0, sheet=self._sheet
        )
        cf = cf_map.get((self._r0, self._c0)) or {}
        if cf.get("fill_fg_rgb") is not None:
            return int(cf["fill_fg_rgb"])
        if cf.get("color_scale_rgb") is not None:
            return int(cf["color_scale_rgb"])
        fill = self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet).get("fill", {})
        if str(fill.get("pattern", "none")).lower() != "none" and fill.get("fg_rgb") is not None:
            return int(fill["fg_rgb"])
        tv = self._bridge.get_table_cell_visual(self._r0, self._c0, sheet=self._sheet)
        if tv is not None and tv.get("fill_rgb") is not None:
            return int(tv["fill_rgb"])
        return None

    @property
    def Color(self) -> int:
        rgb = self._effective_rgb()
        return 0xFFFFFF if rgb is None else rgb_to_bgr(rgb)

    @property
    def ColorIndex(self) -> int:
        return -4142 if self._effective_rgb() is None else 1


class DisplayFormatFont:
    """COM-style read-only ``Range.DisplayFormat.Font`` including CF font overrides."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, r0: int, c0: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._r0 = int(r0)
        self._c0 = int(c0)

    def _effective_font(self) -> dict[str, Any]:
        base = dict(self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet).get("font", {}))
        tv = self._bridge.get_table_cell_visual(self._r0, self._c0, sheet=self._sheet)
        if tv is not None:
            if tv.get("bold") is not None and not base.get("bold"):
                base["bold"] = bool(tv["bold"])
            if tv.get("font_color_rgb") is not None and base.get("color_rgb") is None:
                base["color_rgb"] = int(tv["font_color_rgb"])
        cf_map = self._bridge.evaluate_cf_viewport(
            self._r0, self._c0, self._r0, self._c0, sheet=self._sheet
        )
        cf = cf_map.get((self._r0, self._c0)) or {}
        for src_k, dst_k in (
            ("font_bold", "bold"),
            ("font_italic", "italic"),
            ("font_underline", "underline"),
            ("font_strikethrough", "strikethrough"),
            ("font_color_rgb", "color_rgb"),
        ):
            if cf.get(src_k) is not None:
                base[dst_k] = cf[src_k]
        return base

    @property
    def Name(self) -> str:
        return str(self._effective_font().get("name") or "Calibri")

    @property
    def Size(self) -> float:
        return float(self._effective_font().get("size") or 11.0)

    @property
    def Bold(self) -> bool:
        return bool(self._effective_font().get("bold", False))

    @property
    def Italic(self) -> bool:
        return bool(self._effective_font().get("italic", False))

    @property
    def Underline(self) -> int:
        raw = str(self._effective_font().get("underline", "none")).lower()
        code = _UNDERLINE_NAME_TO_CODE.get(raw, int(XlUnderlineStyle.xlUnderlineStyleNone))
        return int(XlUnderlineStyle(code))

    @property
    def Strikethrough(self) -> bool:
        return bool(self._effective_font().get("strikethrough", False))

    @property
    def Color(self) -> int:
        rgb = self._effective_font().get("color_rgb")
        return 0 if rgb is None else rgb_to_bgr(int(rgb))

    @property
    def ColorIndex(self) -> int:
        return -4105 if self._effective_font().get("color_rgb") is None else 1


class DisplayFormatObj:
    """COM-style ``Range.DisplayFormat`` surfacing effective evaluated formatting."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, r0: int, c0: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._r0 = int(r0)
        self._c0 = int(c0)

    @property
    def Interior(self) -> DisplayFormatInterior:
        return DisplayFormatInterior(self._bridge, self._sheet, self._r0, self._c0)

    @property
    def Font(self) -> DisplayFormatFont:
        return DisplayFormatFont(self._bridge, self._sheet, self._r0, self._c0)

    @property
    def NumberFormat(self) -> str:
        cf_map = self._bridge.evaluate_cf_viewport(
            self._r0, self._c0, self._r0, self._c0, sheet=self._sheet
        )
        cf = cf_map.get((self._r0, self._c0)) or {}
        if cf.get("num_fmt"):
            return str(cf["num_fmt"])
        return str(
            self._bridge.get_cell_style(self._r0, self._c0, sheet=self._sheet).get(
                "num_format", "General"
            )
        )


def _coerce_spark_type(val: Any) -> str | int:
    if isinstance(val, str):
        norm = val.strip().lower()
        if norm in ("1", "line", "xlsparkline"):
            return "line"
        if norm in ("2", "column", "xlsparkcolumn"):
            return "column"
        if norm in ("3", "win_loss", "winloss", "xlsparkstacked"):
            return "win_loss"
        return val
    return int(val)


def _format_sparkline_source_ref(items: list[dict[str, Any]], host_sheet: str) -> str:
    if not items:
        return ""
    parsed: list[tuple[str, int, int, int, int]] = []
    for it in items:
        raw = str(it.get("data_formula") or "").strip().lstrip("=")
        try:
            sh_name, r0, c0, r1, c1 = parse_a1_ref(host_sheet, raw)
        except ValueError:
            return raw
        parsed.append((sh_name, r0, c0, r1, c1))
    sh0 = parsed[0][0]
    min_r = min(p[1] for p in parsed)
    min_c = min(p[2] for p in parsed)
    max_r = max(p[3] for p in parsed)
    max_c = max(p[4] for p in parsed)
    body = format_range_a1(min_r, min_c, max_r, max_c, row_abs=False, col_abs=False)
    if sh0.lower() != host_sheet.lower():
        pref = f"'{sh0.replace(chr(39), chr(39) * 2)}'" if not sh0.isidentifier() else sh0
        return f"{pref}!{body}"
    return body


class SparklineObj:
    """Single item in ``SparklineGroup.Item(i)``."""

    def __init__(
        self, bridge: WorkbookBridge, sheet: str, row: int, col: int, source_data: str
    ) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._row = int(row)
        self._col = int(col)
        self._source_data = str(source_data).lstrip("=")

    @property
    def Location(self) -> Any:
        from .range_obj import Range

        return Range(self._bridge, self._sheet, self._row, self._col, self._row, self._col)

    @property
    def SourceData(self) -> str:
        raw = self._source_data
        if "!" in raw:
            sh_raw, rng_raw = raw.rsplit("!", 1)
            sh_clean = sh_raw.strip().strip("'").replace("''", "'")
            if sh_clean.lower() == self._sheet.lower():
                return rng_raw.replace("$", "")
        return raw.replace("$", "")


class SparklineGroupObj:
    """COM-style ``SparklineGroup`` wrapper matching ``EXCEL.EXE 16.0``."""

    def __init__(self, bridge: WorkbookBridge, sheet: str, group_id: int) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._group_id = int(group_id)

    def _grp(self) -> dict[str, Any]:
        for g in self._bridge.list_sparkline_groups(self._sheet):
            if int(g["id"]) == self._group_id:
                return g
        raise KeyError(f"SparklineGroup {self._group_id} not found on sheet {self._sheet!r}")

    @property
    def Count(self) -> int:
        return len(self._grp().get("items") or [])

    @property
    def Type(self) -> int:
        return int(self._grp().get("spark_type_code", 1))

    @Type.setter
    def Type(self, value: int | str) -> None:
        self._bridge.update_sparkline_group(
            self._group_id, sheet=self._sheet, spark_type=_coerce_spark_type(value)
        )

    @property
    def Location(self) -> Any:
        from .range_obj import Range

        items = self._grp().get("items") or []
        if not items:
            return Range(self._bridge, self._sheet, 0, 0, 0, 0)
        r0 = min(int(it["row"]) for it in items)
        c0 = min(int(it["col"]) for it in items)
        r1 = max(int(it["row"]) for it in items)
        c1 = max(int(it["col"]) for it in items)
        return Range(self._bridge, self._sheet, r0, c0, r1, c1)

    @Location.setter
    def Location(self, value: Any) -> None:
        self.ModifyLocation(value)

    @property
    def SourceData(self) -> str:
        return _format_sparkline_source_ref(self._grp().get("items") or [], self._sheet)

    @SourceData.setter
    def SourceData(self, value: Any) -> None:
        self.ModifySourceData(value)

    def _recreate(self, data_ref: Any, loc_ref: Any) -> None:
        grp = self._grp()
        if hasattr(data_ref, "Address") and hasattr(data_ref, "_sheet"):
            data_str = f"'{data_ref._sheet.replace(chr(39), chr(39) * 2)}'!{data_ref.Address(False, False)}"
        else:
            data_str = str(data_ref).strip().lstrip("=")
        if hasattr(loc_ref, "_r0") and hasattr(loc_ref, "_c0"):
            loc_arg: Any = (int(loc_ref._r0), int(loc_ref._c0), int(loc_ref._r1), int(loc_ref._c1))
        else:
            loc_arg = str(loc_ref).strip().lstrip("=")
        with self._bridge.undo_group("Modify SparklineGroup"):
            self._bridge.delete_sparkline_group(group_id=self._group_id, sheet=self._sheet)
            created = self._bridge.create_sparkline_group(
                data_str,
                loc_arg,
                sheet=self._sheet,
                spark_type=grp.get("spark_type", "line"),
                min_axis_type=grp.get("min_axis_type", "individual"),
                max_axis_type=grp.get("max_axis_type", "individual"),
                manual_min=grp.get("manual_min"),
                manual_max=grp.get("manual_max"),
                display_blanks_as=grp.get("display_blanks_as", "zero"),
                line_weight_pt=float(grp.get("line_weight_pt", 0.75)),
                date_axis=bool(grp.get("date_axis", False)),
                date_formula=grp.get("date_formula"),
                right_to_left=bool(grp.get("right_to_left", False)),
                display_x_axis=bool(grp.get("display_x_axis", False)),
                display_hidden=bool(grp.get("display_hidden", False)),
                show_markers=bool(grp.get("show_markers", False)),
                show_high=bool(grp.get("show_high", False)),
                show_low=bool(grp.get("show_low", False)),
                show_first=bool(grp.get("show_first", False)),
                show_last=bool(grp.get("show_last", False)),
                show_negative=bool(grp.get("show_negative", False)),
                colors=grp.get("colors"),
            )
        self._group_id = int(created["id"])

    def ModifyLocation(self, Location: Any) -> None:  # noqa: N803
        self._recreate(self.SourceData, Location)

    def ModifySourceData(self, SourceData: Any) -> None:  # noqa: N803
        self._recreate(SourceData, self.Location)

    def Item(self, Index: int) -> SparklineObj:  # noqa: N803
        items = self._grp().get("items") or []
        idx = int(Index)
        if idx < 1 or idx > len(items):
            raise IndexError(f"Sparkline index out of range (1..{len(items)}): {Index}")
        it = items[idx - 1]
        return SparklineObj(
            self._bridge,
            self._sheet,
            int(it["row"]),
            int(it["col"]),
            str(it.get("data_formula") or ""),
        )

    def Delete(self) -> None:
        self._bridge.delete_sparkline_group(group_id=self._group_id, sheet=self._sheet)

    def __call__(self, Index: int) -> SparklineObj:  # noqa: N803
        return self.Item(Index)

    def __getitem__(self, key: int) -> SparklineObj:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        items = self._grp().get("items") or []
        for idx in range(1, len(items) + 1):
            yield self.Item(idx)


class SparklineGroups:
    """COM-style 1-based collection ``Range.SparklineGroups`` / ``Worksheet.SparklineGroups``."""

    def __init__(
        self,
        bridge: WorkbookBridge,
        sheet: str,
        *,
        location_rect: tuple[int, int, int, int] | None = None,
    ) -> None:
        self._bridge = bridge
        self._sheet = sheet
        self._location_rect = location_rect

    def _matching_groups(self) -> list[dict[str, Any]]:
        all_groups = self._bridge.list_sparkline_groups(self._sheet)
        if self._location_rect is None:
            return all_groups
        r0, c0, r1, c1 = self._location_rect
        matched = []
        for g in all_groups:
            if any(
                r0 <= int(it["row"]) <= r1 and c0 <= int(it["col"]) <= c1
                for it in (g.get("items") or [])
            ):
                matched.append(g)
        return matched

    @property
    def Count(self) -> int:
        return len(self._matching_groups())

    def Add(
        self,
        Type: int | str,  # noqa: N803
        SourceData: Any,  # noqa: N803
        Location: Any = None,  # noqa: N803
    ) -> SparklineGroupObj:
        if Location is not None:
            if hasattr(Location, "_r0") and hasattr(Location, "_c0"):
                loc_arg: Any = (int(Location._r0), int(Location._c0), int(Location._r1), int(Location._c1))
            else:
                loc_arg = str(Location).strip().lstrip("=")
        elif self._location_rect is not None:
            loc_arg = self._location_rect
        else:
            raise ValueError("Location is required when adding a SparklineGroup on Worksheet")
        if hasattr(SourceData, "Address") and hasattr(SourceData, "_sheet"):
            src_arg = f"'{SourceData._sheet.replace(chr(39), chr(39) * 2)}'!{SourceData.Address(False, False)}"
        else:
            src_arg = str(SourceData).strip().lstrip("=")
        grp = self._bridge.create_sparkline_group(
            src_arg,
            loc_arg,
            sheet=self._sheet,
            spark_type=_coerce_spark_type(Type),
        )
        return SparklineGroupObj(self._bridge, self._sheet, int(grp["id"]))

    def Clear(self) -> None:
        for g in list(self._matching_groups()):
            self._bridge.delete_sparkline_group(group_id=int(g["id"]), sheet=self._sheet)

    def Item(self, Index: int) -> SparklineGroupObj:  # noqa: N803
        groups = self._matching_groups()
        idx = int(Index)
        if idx < 1 or idx > len(groups):
            raise IndexError(f"SparklineGroup index out of range (1..{len(groups)}): {Index}")
        return SparklineGroupObj(self._bridge, self._sheet, int(groups[idx - 1]["id"]))

    def __call__(self, Index: int) -> SparklineGroupObj:  # noqa: N803
        return self.Item(Index)

    def __getitem__(self, key: int) -> SparklineGroupObj:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for g in self._matching_groups():
            yield SparklineGroupObj(self._bridge, self._sheet, int(g["id"]))


def _parse_m_query_or_fallback(
    name: str,
    m_text: str,
    *,
    source_kind: str = "m_script",
    source_params: dict[str, Any] | None = None,
    steps: list[Any] | None = None,
):
    from hms_excel.data_tools.power_query import PowerQueryDefinition, parse_m_script

    try:
        return parse_m_script(name, m_text)
    except ValueError:
        return PowerQueryDefinition(
            name=name,
            source_kind=source_kind or "m_script",
            source_params=dict(source_params or {}),
            steps=list(steps or []),
        )


class WorkbookQueryObj:
    """COM-style ``WorkbookQuery`` wrapper backed by Power Query workbook storage."""

    def __init__(self, bridge: WorkbookBridge, name: str) -> None:
        self._bridge = bridge
        self._name = str(name)

    def _load_all(self):
        from hms_excel.data_tools.power_query import load_queries_from_workbook

        return list(load_queries_from_workbook(self._bridge))

    def _find(self):
        low = self._name.lower()
        for q in self._load_all():
            if q.name.lower() == low:
                return q
        raise KeyError(f"WorkbookQuery not found: {self._name!r}")

    @property
    def Name(self) -> str:
        return self._find().name

    @Name.setter
    def Name(self, value: str) -> None:
        from hms_excel.data_tools.power_query import save_queries_to_workbook

        new_name = str(value).strip()
        if not new_name:
            raise ValueError("Query Name cannot be empty")
        queries = self._load_all()
        low_cur = self._name.lower()
        if new_name.lower() != low_cur and any(q.name.lower() == new_name.lower() for q in queries):
            raise ValueError(f"Query named {new_name!r} already exists")
        for q in queries:
            if q.name.lower() == low_cur:
                q.name = new_name
                break
        save_queries_to_workbook(self._bridge, queries)
        self._name = new_name

    @property
    def Formula(self) -> str:
        from hms_excel.data_tools.power_query import render_m_script

        q = self._find()
        return q.m_code if q.m_code else render_m_script(q)

    @Formula.setter
    def Formula(self, value: str) -> None:
        from hms_excel.data_tools.power_query import save_queries_to_workbook

        m_text = str(value or "")
        queries = self._load_all()
        low = self._name.lower()
        updated = False
        for i, q in enumerate(queries):
            if q.name.lower() == low:
                parsed = _parse_m_query_or_fallback(
                    q.name,
                    m_text,
                    source_kind=q.source_kind,
                    source_params=q.source_params,
                    steps=q.steps,
                )
                parsed.target_sheet = q.target_sheet
                parsed.target_row = q.target_row
                parsed.target_col = q.target_col
                parsed.table_name = q.table_name
                parsed.create_table = q.create_table
                parsed.load_to_model = q.load_to_model
                parsed.model_table = q.model_table
                desc = q.source_params.get("_description")
                if desc is not None:
                    parsed.source_params["_description"] = desc
                parsed.m_code = m_text
                queries[i] = parsed
                updated = True
                break
        if not updated:
            raise KeyError(f"WorkbookQuery not found: {self._name!r}")
        save_queries_to_workbook(self._bridge, queries)

    @property
    def Description(self) -> str:
        return str(self._find().source_params.get("_description") or "")

    @Description.setter
    def Description(self, value: str) -> None:
        from hms_excel.data_tools.power_query import save_queries_to_workbook

        queries = self._load_all()
        low = self._name.lower()
        for q in queries:
            if q.name.lower() == low:
                q.source_params["_description"] = str(value or "")
                break
        save_queries_to_workbook(self._bridge, queries)

    def Refresh(self) -> None:
        from hms_excel.data_tools.power_query import evaluate_query, load_query_to_sheet

        q = self._find()
        if q.target_sheet:
            load_query_to_sheet(self._bridge, q, queries_snapshot=self._load_all())
        else:
            evaluate_query(self._bridge, q, queries_snapshot=self._load_all())

    def Delete(self) -> None:
        from hms_excel.data_tools.power_query import save_queries_to_workbook

        queries = self._load_all()
        low = self._name.lower()
        remaining = [q for q in queries if q.name.lower() != low]
        if len(remaining) == len(queries):
            raise KeyError(f"WorkbookQuery not found: {self._name!r}")
        save_queries_to_workbook(self._bridge, remaining)


class WorkbookQueries:
    """COM-style 1-based collection ``Workbook.Queries``."""

    def __init__(self, bridge: WorkbookBridge) -> None:
        self._bridge = bridge

    def _load_all(self):
        from hms_excel.data_tools.power_query import load_queries_from_workbook

        return list(load_queries_from_workbook(self._bridge))

    @property
    def Count(self) -> int:
        return len(self._load_all())

    def Add(
        self,
        Name: str,  # noqa: N803
        Formula: str,  # noqa: N803
        Description: str = "",  # noqa: N803
    ) -> WorkbookQueryObj:
        from hms_excel.data_tools.power_query import save_queries_to_workbook

        qname = str(Name).strip()
        if not qname:
            raise ValueError("Query Name cannot be empty")
        queries = self._load_all()
        if any(q.name.lower() == qname.lower() for q in queries):
            raise ValueError(f"Query named {qname!r} already exists")
        m_text = str(Formula or "")
        qdef = _parse_m_query_or_fallback(qname, m_text)
        qdef.m_code = m_text
        if Description:
            qdef.source_params["_description"] = str(Description)
        queries.append(qdef)
        save_queries_to_workbook(self._bridge, queries)
        return WorkbookQueryObj(self._bridge, qname)

    def Item(self, key: int | str) -> WorkbookQueryObj:
        queries = self._load_all()
        if isinstance(key, int):
            if key < 1 or key > len(queries):
                raise IndexError(f"WorkbookQuery index out of range (1..{len(queries)}): {key}")
            return WorkbookQueryObj(self._bridge, queries[key - 1].name)
        low = str(key).lower()
        for q in queries:
            if q.name.lower() == low:
                return WorkbookQueryObj(self._bridge, q.name)
        raise KeyError(f"WorkbookQuery not found: {key!r}")

    def __call__(self, key: int | str) -> WorkbookQueryObj:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> WorkbookQueryObj:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for q in self._load_all():
            yield WorkbookQueryObj(self._bridge, q.name)


class Tab:
    """COM-style ``Worksheet.Tab`` color proxy."""

    def __init__(self, bridge: WorkbookBridge, sheet: str) -> None:
        self._bridge = bridge
        self._sheet = sheet

    @property
    def Color(self) -> int | None:
        rgb = self._bridge.get_tab_color(self._sheet)
        return None if rgb is None else rgb_to_bgr(int(rgb))

    @Color.setter
    def Color(self, value: Any) -> None:
        rgb = coerce_color_to_rgb(value)
        self._bridge.set_tab_color(rgb, sheet=self._sheet)

    @property
    def ColorIndex(self) -> int:
        return -4142 if self.Color is None else 1

    @ColorIndex.setter
    def ColorIndex(self, value: int) -> None:
        if int(value) in (-4142, -4105):
            self._bridge.set_tab_color(None, sheet=self._sheet)


def _serialize_wf_arg(arg: Any, *, date_1904: bool) -> Any:
    if hasattr(arg, "_as_wf_ref"):
        return arg._as_wf_ref()
    if isinstance(arg, dt.datetime):
        return float(
            hms_excel_core.datetime_parts_to_serial(
                arg.year, arg.month, arg.day, arg.hour, arg.minute, arg.second, date_1904
            )
        )
    if isinstance(arg, dt.date):
        return float(
            hms_excel_core.datetime_parts_to_serial(
                arg.year, arg.month, arg.day, 0, 0, 0, date_1904
            )
        )
    if isinstance(arg, (list, tuple)):
        return [_serialize_wf_arg(item, date_1904=date_1904) for item in arg]
    return arg


def _finalize_wf_result(res: Any) -> Any:
    if isinstance(res, list):
        return tuple(
            tuple(cell for cell in row) if isinstance(row, list) else row for row in res
        )
    return res


class WorksheetFunction:
    """COM-style ``Application.WorksheetFunction`` routing all 456 Excel functions through Rust."""

    _COM_TO_RUST: dict[str, str] = {}
    for _fn in SpecLoader.default().worksheet_functions:
        _COM_TO_RUST[_fn.com_name.lower()] = _fn.name
        _COM_TO_RUST.setdefault(_fn.name.lower(), _fn.name)
        _COM_TO_RUST.setdefault(_fn.name.replace(".", "_").lower(), _fn.name)

    def __init__(self, app: Any) -> None:
        self._app = app

    def __dir__(self) -> list[str]:
        return sorted({fn.com_name for fn in SpecLoader.default().worksheet_functions})

    def __getattr__(self, attr: str):
        rust_name = self._COM_TO_RUST.get(attr.lower())
        if rust_name is None:
            raise AttributeError(f"WorksheetFunction has no function {attr!r}")

        def _invoke(*args: Any) -> Any:
            wb = self._app.ActiveWorkbook
            bridge = wb._bridge
            sheet = bridge.active_sheet()
            date_1904 = bridge.get_date_1904()
            ser_args = [_serialize_wf_arg(a, date_1904=date_1904) for a in args]
            res = bridge.call_worksheet_function(rust_name, ser_args, sheet=sheet)
            return _finalize_wf_result(res)

        _invoke.__name__ = attr
        return _invoke


class CustomView:
    """COM-style ``Workbook.CustomViews(i)`` entry."""

    def __init__(self, bridge: WorkbookBridge, name: str) -> None:
        self._bridge = bridge
        self._name = str(name)

    def _meta(self) -> dict[str, Any]:
        low = self._name.lower()
        for cv in self._bridge.list_custom_views():
            if str(cv.get("name", "")).lower() == low:
                return cv
        raise KeyError(f"CustomView not found: {self._name!r}")

    @property
    def Name(self) -> str:
        return str(self._meta()["name"])

    @property
    def PrintSettings(self) -> bool:
        return bool(self._meta().get("include_print_settings", True))

    @property
    def RowColSettings(self) -> bool:
        return bool(self._meta().get("include_hidden_rows_cols_filter", True))

    def Show(self) -> None:
        self._bridge.show_custom_view(self._name)

    def Delete(self) -> None:
        self._bridge.delete_custom_view(self._name)


class CustomViews:
    """COM-style 1-based and name-indexed ``Workbook.CustomViews`` collection."""

    def __init__(self, bridge: WorkbookBridge, *, workbook: Any = None) -> None:
        self._bridge = bridge
        self._workbook = workbook

    @property
    def Count(self) -> int:
        return len(self._bridge.list_custom_views())

    def Add(
        self,
        ViewName: str,  # noqa: N803
        PrintSettings: bool = True,  # noqa: N803
        RowColSettings: bool = True,  # noqa: N803
    ) -> CustomView:
        saved = self._bridge.save_custom_view(
            str(ViewName),
            include_print_settings=bool(PrintSettings),
            include_hidden_rows_cols_filter=bool(RowColSettings),
        )
        return CustomView(self._bridge, str(saved["name"]))

    def Item(self, key: int | str) -> CustomView:
        items = self._bridge.list_custom_views()
        if isinstance(key, int):
            if key < 1 or key > len(items):
                raise IndexError(f"CustomView index out of range (1-based): {key}")
            return CustomView(self._bridge, str(items[key - 1]["name"]))
        low = str(key).lower()
        for item in items:
            if str(item.get("name", "")).lower() == low:
                return CustomView(self._bridge, str(item["name"]))
        raise KeyError(f"CustomView not found: {key!r}")

    def __call__(self, key: int | str) -> CustomView:
        return self.Item(key)

    def __getitem__(self, key: int | str) -> CustomView:
        return self.Item(key)

    def __len__(self) -> int:
        return self.Count

    def __iter__(self):
        for item in self._bridge.list_custom_views():
            yield CustomView(self._bridge, str(item["name"]))
