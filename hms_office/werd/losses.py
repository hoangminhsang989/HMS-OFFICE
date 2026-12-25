"""What an RTF file would lose when HMS-EDOC writes it."""

from __future__ import annotations

import io
import re
from typing import Any
import zipfile

from hms_office.common.i18n import tr

LOSSES = {
    "comments": lambda l: tr("Nhận xét", "Comments", "메모", lang=l),
    "boxes": lambda l: tr("Hộp chữ và hình vẽ", "Text boxes and drawings", "텍스트 상자 및 도형", lang=l),
    "watermark": lambda l: tr("Hình mờ", "The watermark", "워터마크", lang=l),
    "inner": lambda l: tr("Bảng lồng trong bảng (chỉ còn chữ)", "Tables inside tables (only their text stays)", "표 안의 표(텍스트만 유지됨)", lang=l),
    "header": lambda l: tr("Định dạng và hình ở đầu trang, chân trang", "Format and pictures of headers and footers", "머리글/바닥글의 서식과 그림", lang=l),
    "formulas": lambda l: tr("Công thức toán", "Formulas", "수식", lang=l),
    "objects": lambda l: tr("Đối tượng nhúng", "Embedded objects", "포함된 개체", lang=l),
    "sections": lambda l: tr("Các phần có khổ giấy hoặc số cột riêng", "Sections with their own paper or columns", "용지나 단이 다른 구역", lang=l),
}


def rtf_file_losses(data: bytes) -> list[str]:
    """What the RTF file has that is not kept."""
    out = []
    for name, words in (
        ("comments", rb"annotation"),
        ("boxes", rb"shptxt|shpinst|do"),
        ("inner", rb"nesttableprops"),
        ("formulas", rb"mmath"),
        ("objects", rb"objdata"),
        ("sections", rb"sect"),
    ):
        if re.search(rb"\\(?:" + words + rb")(?![A-Za-z])", data):
            out.append(name)
    if b"WaterMark" in data:
        out.append("watermark")
    for found in re.finditer(rb"\{\\(?:header|footer)[lrf]?(?![a-z])", data):
        depth, end = 1, found.end()
        while depth and end < len(data):
            depth += {b"{": 1, b"}": -1}.get(data[end : end + 1], 0)
            end += 2 if data[end : end + 1] == b"\\" else 1
        if re.search(rb"\\(?:pict|trowd|qc|qr|b|i|cf[1-9]\d*)(?![a-z0-9])", data[found.end() : end]):
            out.append("header")
            break
    return out


def rtf_losses(model: dict[str, Any], original: bytes | None) -> list[str]:
    """What the document has that an RTF file would not get. ``original`` is the Word file it came from."""
    out = [key for key, name in (("comments", "comments"), ("boxes", "text_boxes"), ("watermark", "watermark")) if model.get(name)]
    cells = [cell for block in model["blocks"] if block["kind"] == "table" for row in block["rows"] for cell in row]
    if any(inner["kind"] == "table" for cell in cells for inner in cell.get("blocks") or []):
        out.append("inner")
    if any(block.get("section_break") for block in model["blocks"]):
        out.append("sections")
    if original is not None:
        with zipfile.ZipFile(io.BytesIO(original)) as archive:
            heads = [archive.read(n) for n in archive.namelist() if re.fullmatch(r"word/(?:header|footer)\d*\.xml", n)]
            body = archive.read("word/document.xml") if "word/document.xml" in archive.namelist() else b""
        if any(re.search(rb'<w:(?:drawing|pict|tbl|b|i|color)[ />]|<w:jc w:val="(?:center|right)"', head) for head in heads):
            out.append("header")
        if b"<m:oMath" in body:
            out.append("formulas")
        if b"<w:object" in body:
            out.append("objects")
    return out
