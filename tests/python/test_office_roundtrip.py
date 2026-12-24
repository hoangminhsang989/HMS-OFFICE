"""Files made by Microsoft Office must survive being opened and saved here.

The packages below have the traits of real Office files that used to be lost: localized style
IDs, format that is only in styles, layouts, masters and themes, and escaped characters.
"""

from __future__ import annotations

import base64
import json
import re
import struct
import zipfile
import zlib
from pathlib import Path
from xml.etree import ElementTree

import pytest

pytest.importorskip("PySide6")
import hms_office_core as core
from PySide6.QtGui import QTextDocument
from PySide6.QtWidgets import QApplication

from hms_office.werd.doc_bridge import model_to_qtextdocument, qtextdocument_to_model

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
THEME = f"""<a:theme xmlns:a="{A}"><a:themeElements>
<a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:accent1><a:srgbClr val="156082"/></a:accent1></a:clrScheme>
<a:fontScheme name="x"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme>
<a:fmtScheme name="x"><a:lnStyleLst><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>"""


@pytest.fixture(scope="module", autouse=True)
def _app():
    yield QApplication.instance() or QApplication([])


def _png() -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    rows = b"".join(b"\0" + b"\xff\0\0" * 40 for _ in range(30))
    head = struct.pack(">IIBBBBB", 40, 30, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b"")


def _rels(*items: tuple[str, str, str]) -> str:
    body = "".join(
        f'<Relationship Id="{i}" Type="{REL}/{kind}" Target="{target}"'
        + (' TargetMode="External"/>' if kind == "hyperlink" else "/>")
        for i, kind, target in items
    )
    return f'<Relationships xmlns="{PKG}">{body}</Relationships>'


def _package(path: Path, parts: dict[str, str | bytes]) -> Path:
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


# --- Word -----------------------------------------------------------------------------------

STYLES = f"""<w:styles xmlns:w="{W}"><w:docDefaults>
<w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Binhthng"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="u1"><w:name w:val="heading 1"/><w:basedOn w:val="Binhthng"/>
<w:pPr><w:spacing w:before="360" w:after="80"/></w:pPr>
<w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="0F4761"/><w:sz w:val="40"/></w:rPr></w:style>
</w:styles>"""


def _word_model(tmp_path: Path, body: str, link: str = "https://e.com/?a=1&amp;b=2") -> tuple[dict, dict]:
    """Return the model as read, and as read again after a trip through the editor and a save."""
    doc = f'<w:document xmlns:w="{W}" xmlns:r="{REL}" xmlns:a="{A}"><w:body>{body}</w:body></w:document>'
    src = _package(
        tmp_path / "in.docx",
        {
            "word/document.xml": doc,
            "word/styles.xml": STYLES,
            "word/theme/theme1.xml": THEME,
            "word/media/image1.png": _png(),
            "word/comments.xml": f'<w:comments xmlns:w="{W}"><w:comment w:id="0" w:author="An"><w:p><w:r><w:t>Hay</w:t></w:r></w:p></w:comment></w:comments>',
            "word/_rels/document.xml.rels": _rels(
                ("rId1", "styles", "styles.xml"), ("rId2", "image", "media/image1.png"),
                ("rId3", "hyperlink", link), ("rId4", "comments", "comments.xml"),
            ),
        },
    )
    first = json.loads(core.word_read_docx_json(str(src)))
    qdoc = QTextDocument()
    model_to_qtextdocument(first, qdoc)
    saved = {**first, **{k: v for k, v in qtextdocument_to_model(qdoc).items() if k in ("blocks", "media")}}
    out = tmp_path / "out.docx"
    core.word_write_docx_json(json.dumps(saved), str(out), False)
    return first, json.loads(core.word_read_docx_json(str(out)))


def _text(block: dict) -> str:
    return "".join(r["text"] for r in block["runs"])


def _para(text: str, ppr: str = "") -> str:
    return f'<w:p><w:pPr>{ppr}</w:pPr><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def test_word_localized_heading_keeps_style_and_format(tmp_path):
    _, back = _word_model(tmp_path, _para("Mục", '<w:pStyle w:val="u1"/>') + _para("Thân"))
    head, body = back["blocks"]
    assert head["style_id"] == "Heading1"
    assert (head["space_before_twips"], head["space_after_twips"]) == (360, 80)
    run = head["runs"][0]
    assert (run["font_family"], run["font_size_pt"], run["color"].upper()) == ("Georgia", 20.0, "#0F4761")
    assert not run["bold"], "the style in the file is not bold"
    run = body["runs"][0]
    assert (run["font_family"], run["font_size_pt"], body["space_after_twips"]) == ("Verdana", 12.0, 160)


def test_word_special_characters_in_text_and_links(tmp_path):
    link = '<w:p><w:hyperlink r:id="rId3"><w:r><w:t>R&amp;D</w:t></w:r></w:hyperlink></w:p>'
    first, back = _word_model(tmp_path, _para("A &amp; B &lt;c&gt; &#233;") + link)
    for model in (first, back):
        assert _text(model["blocks"][0]) == "A & B <c> é"
        run = model["blocks"][1]["runs"][0]
        assert (run["text"], run["hyperlink"]) == ("R&D", "https://e.com/?a=1&b=2")


def test_word_empty_paragraphs_and_sections_survive(tmp_path):
    sect = (
        '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1600" w:right="1440" w:bottom="1300" w:left="1000"/></w:sectPr>'
    )
    last = (
        '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>'
        '<w:pgMar w:top="700" w:right="700" w:bottom="700" w:left="700"/></w:sectPr>'
    )
    body = _para("Một") + "<w:p/>" + f"<w:p><w:pPr>{sect}</w:pPr></w:p>" + _para("Hai") + last
    _, back = _word_model(tmp_path, body)
    assert [_text(b) for b in back["blocks"]] == ["Một", "", "", "Hai"]
    end = back["blocks"][2]
    assert end["section_break"] == "nextPage"
    assert end["section_margins_twips"] == [1600, 1440, 1300, 1000]
    assert back["page_setup"]["landscape"] is True
    assert back["page_setup"]["margin_left_twips"] == 700


def test_word_picture_with_extension_list_keeps_its_size(tmp_path):
    pic = (
        '<w:p><w:r><w:drawing><wp:inline xmlns:wp="x"><wp:extent cx="381000" cy="285750"/>'
        '<a:graphic><a:blip r:embed="rId2"><a:extLst><a:ext uri="{x}"/></a:extLst></a:blip></a:graphic>'
        "</wp:inline></w:drawing></w:r></w:p>"
    )
    _, back = _word_model(tmp_path, pic)
    run = back["blocks"][0]["runs"][0]
    assert base64.b64decode(back["media"][run["image_name"]]).startswith(b"\x89PNG")
    assert (run["image_width_px"], run["image_height_px"]) == (40, 30)


def test_word_table_cells_keep_paragraphs_and_get_no_extra_colour(tmp_path):
    def row(*cells: str) -> str:
        return "<w:tr>" + "".join(f"<w:tc>{c}</w:tc>" for c in cells) + "</w:tr>"

    look = '<w:tblPr><w:tblLook w:val="04A0" w:firstRow="1" w:noHBand="0"/></w:tblPr>'
    table = f"<w:tbl>{look}{row(_para('a') + _para('b'), _para('c'))}{row(_para('d'), _para('e'))}</w:tbl>"
    _, back = _word_model(tmp_path, _para("Trước") + table + _para("Sau"))
    assert [b["kind"] for b in back["blocks"]] == ["paragraph", "table", "paragraph"]
    cells = [c for r in back["blocks"][1]["rows"] for c in r]
    assert [c["text"] for c in cells] == ["a\nb", "c", "d", "e"]
    assert {c["shading"] for c in cells} == {""}
    assert {(c["font_family"], c["font_size_pt"]) for c in cells} == {("Verdana", 12.0)}


def test_word_table_first_adds_no_paragraph(tmp_path):
    table = f"<w:tbl><w:tr><w:tc>{_para('a')}</w:tc></w:tr></w:tbl>"
    _, back = _word_model(tmp_path, table + _para("Sau"))
    assert [b["kind"] for b in back["blocks"]] == ["table", "paragraph"]


def test_word_comment_covers_its_paragraph(tmp_path):
    body = _para("x") + (
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Có nhận xét</w:t></w:r>'
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'
    )
    _word_model(tmp_path, body)
    xml = zipfile.ZipFile(tmp_path / "out.docx").read("word/document.xml").decode()
    start, end = xml.index("<w:commentRangeStart"), xml.index("<w:commentRangeEnd")
    assert start < xml.index("Có nhận xét") < end


def test_word_numbered_items_count_up_in_the_editor():
    item = {"kind": "paragraph", "list_kind": "numbered", "runs": [{"text": "x"}]}
    blocks = [item, {**item, "list_level": 1}, item, {"kind": "paragraph", "runs": [{"text": "y"}]}, item]
    qdoc = QTextDocument()
    model_to_qtextdocument({"blocks": blocks}, qdoc)
    found = [qdoc.findBlockByNumber(i) for i in range(len(blocks))]
    assert [b.textList().itemText(b) if b.textList() else "" for b in found] == ["1.", "a.", "2.", "", "1."]


# --- PowerPoint -----------------------------------------------------------------------------


def _sp(name: str, ph: str, sp_pr: str, text: str = "", style: str = "", num: int = 2) -> str:
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{num}" name="{name}"/><p:cNvSpPr/><p:nvPr>{ph}</p:nvPr></p:nvSpPr>'
        f"<p:spPr>{sp_pr}</p:spPr>{style}<p:txBody><a:bodyPr/><a:lstStyle/>{text}</p:txBody></p:sp>"
    )


def _xfrm(x: int, y: int, w: int, h: int) -> str:
    pt = 12700
    return f'<a:xfrm><a:off x="{x * pt}" y="{y * pt}"/><a:ext cx="{w * pt}" cy="{h * pt}"/></a:xfrm>'


def _tree(root: str, shapes: str, rest: str = "") -> str:
    return (
        f'<p:{root} xmlns:a="{A}" xmlns:p="{P}" xmlns:r="{REL}"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
        f"{shapes}</p:spTree></p:cSld>{rest}</p:{root}>"
    )


MASTER_REST = (
    '<p:clrMap bg1="lt1" tx1="dk1" accent1="accent1"/><p:txStyles><p:titleStyle><a:lvl1pPr algn="ctr"><a:buNone/>'
    '<a:defRPr sz="4400"><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
    '<p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:buChar char="•"/><a:defRPr sz="2800"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>'
    '<a:lvl2pPr marL="685800" indent="-228600"><a:buChar char="–"/><a:defRPr sz="2400"><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle></p:txStyles>'
)
TITLE, BODY = '<p:ph type="title"/>', '<p:ph idx="1"/>'


def _ppt(tmp_path: Path, shapes: str) -> Path:
    slide_rels = _rels(
        ("rId1", "slideLayout", "../slideLayouts/slideLayout2.xml"), ("rId2", "hyperlink", "https://e.com/?a=1&amp;b=2"),
        ("rId3", "notesSlide", "../notesSlides/notesSlide1.xml"),
    )
    notes = _sp("n", '<p:ph type="body" idx="1"/>', "", "<a:p><a:r><a:t>Ghi chú</a:t></a:r></a:p>")
    notes += _sp("s", '<p:ph type="sldNum" idx="5"/>', "", '<a:p><a:fld type="slidenum"><a:t>7</a:t></a:fld></a:p>')
    return _package(
        tmp_path / "in.pptx",
        {
            "ppt/presentation.xml": f'<p:presentation xmlns:p="{P}"><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
            "ppt/slides/slide1.xml": _tree("sld", shapes),
            "ppt/slides/_rels/slide1.xml.rels": slide_rels,
            "ppt/notesSlides/notesSlide1.xml": _tree("notes", notes),
            "ppt/slideLayouts/slideLayout2.xml": _tree(
                "sldLayout", _sp("t", TITLE, "") + _sp("b", BODY, _xfrm(60, 150, 800, 300))
            ),
            "ppt/slideLayouts/_rels/slideLayout2.xml.rels": _rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")),
            "ppt/slideMasters/slideMaster1.xml": _tree(
                "sldMaster", _sp("t", TITLE, _xfrm(60, 30, 800, 100)) + _sp("b", '<p:ph type="body" idx="1"/>', _xfrm(1, 1, 1, 1)), MASTER_REST
            ),
            "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rels(("rId1", "theme", "../theme/theme1.xml")),
            "ppt/theme/theme1.xml": THEME,
        },
    )


LIST = (
    "<a:p><a:r><a:t>Một &amp; hai</a:t></a:r></a:p>"
    '<a:p><a:pPr lvl="1"/><a:r><a:rPr b="1"/><a:t>Ba</a:t></a:r>'
    '<a:endParaRPr b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:endParaRPr></a:p>'
)


def _save(deck: dict, path: Path) -> tuple[dict, str]:
    core.ppt_write_pptx_json(json.dumps(deck), str(path), False)
    xml = zipfile.ZipFile(path).read("ppt/slides/slide1.xml").decode()
    return json.loads(core.ppt_read_pptx_json(str(path))), xml


def test_ppt_placeholders_take_place_and_format_from_master(tmp_path):
    src = _ppt(tmp_path, _sp("Tiêu đề 1", TITLE, "", "<a:p><a:r><a:t>Chào</a:t></a:r></a:p>") + _sp("ND", BODY, "", LIST, num=3))
    deck = json.loads(core.ppt_read_pptx_json(str(src)))
    for model in (deck, _save(deck, tmp_path / "out.pptx")[0]):
        title, body = model["slides"][0]["elements"]
        assert [title[k] for k in ("x_pt", "y_pt", "w_pt", "h_pt")] == [60, 30, 800, 100]
        assert [body[k] for k in ("x_pt", "y_pt", "w_pt", "h_pt")] == [60, 150, 800, 300]
        assert (title["name"], title["placeholder"], title["align"]) == ("Tiêu đề 1", "title", "center")
        assert (title["font_family"], title["font_size_pt"], title["text_color"]) == ("Georgia", 44.0, "#000000")
        # The first paragraph decides, not the last one
        assert (body["font_family"], body["font_size_pt"], body["bold"]) == ("Verdana", 28.0, False)
        assert body["text_color"] == "#000000"
        assert "Một & hai" in body["text"]
        assert model["slides"][0]["notes"] == "Ghi chú"


def test_ppt_untouched_text_keeps_the_format_of_each_paragraph(tmp_path):
    src = _ppt(tmp_path, _sp("ND", BODY, "", LIST))
    deck = json.loads(core.ppt_read_pptx_json(str(src)))
    deck["slides"][0]["elements"][0]["x_pt"] += 10
    _, xml = _save(deck, tmp_path / "moved.pptx")
    assert 'sz="2800"' in xml and 'sz="2400"' in xml and 'lvl="1"' in xml and 'char="–"' in xml

    body = deck["slides"][0]["elements"][0]
    body["text"] = "Đã sửa"
    back, xml = _save(deck, tmp_path / "edited.pptx")
    assert back["slides"][0]["elements"][0]["text"].endswith("Đã sửa")
    assert "Ba" not in xml


def test_ppt_shape_style_and_text_link(tmp_path):
    style = (
        '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
        '<a:effectRef idx="0"/><a:fontRef idx="minor"><a:schemeClr val="bg1"/></a:fontRef></p:style>'
    )
    text = '<a:p><a:r><a:rPr><a:hlinkClick r:id="rId2"/></a:rPr><a:t>Liên kết</a:t></a:r></a:p>'
    geometry = _xfrm(10, 20, 30, 40) + '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt(tmp_path, _sp("S", "", geometry, text, style)))))
    out = tmp_path / "out.pptx"
    back, xml = _save(deck, out)
    for model in (deck, back):
        el = model["slides"][0]["elements"][0]
        assert (el["fill_color"], el["stroke_color"], el["stroke_pt"], el["text_color"]) == ("#156082", "#156082", 1.5, "#FFFFFF")
    assert "<a:hlinkClick r:id=" in xml
    rels = zipfile.ZipFile(out).read("ppt/slides/_rels/slide1.xml.rels").decode()
    assert "https://e.com/?a=1&amp;b=2" in rels


def test_ppt_translucent_fill_flat_line_and_thin_stroke(tmp_path):
    fill = '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>'
    line = '<a:ln w="6350"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln>'
    rect = _xfrm(10, 20, 30, 40) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + fill + line
    flat = _xfrm(10, 90, 300, 0) + '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>' + line
    shapes = _sp("R", "", rect) + (
        f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="L"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>{flat}</p:spPr></p:cxnSp>'
    )
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt(tmp_path, shapes))))
    for model in (deck, _save(deck, tmp_path / "out.pptx")[0]):
        box, rule = model["slides"][0]["elements"]
        assert (box["kind"], box["fill_color"], box["fill_opacity"], box["stroke_pt"]) == ("rect", "#FF0000", 0.5, 0.5)
        assert (rule["h_pt"], rule["stroke_pt"], rule["name"]) == (0, 0.5, "L")


def test_ppt_table_keeps_columns_paragraphs_and_style(tmp_path):
    def cell(*lines: str, pr: str = "<a:tcPr/>") -> str:
        return "<a:tc><a:txBody><a:bodyPr/>" + "".join(f"<a:p><a:r><a:t>{t}</a:t></a:r></a:p>" for t in lines) + f"</a:txBody>{pr}</a:tc>"

    red = '<a:tcPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:tcPr>'
    grid = f'<a:gridCol w="{60 * 12700}"/><a:gridCol w="{140 * 12700}"/>'
    frame = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="B"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="0" y="0"/><a:ext cx="{400 * 12700}" cy="{80 * 12700}"/></p:xfrm><a:graphic><a:graphicData><a:tbl>'
        "<a:tblPr firstRow=\"1\"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>"
        f'<a:tblGrid>{grid}</a:tblGrid><a:tr h="400000">{cell("a", "b")}{cell("c", pr=red)}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
    )
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt(tmp_path, frame))))
    back, xml = _save(deck, tmp_path / "out.pptx")
    for model in (deck, back):
        table = model["slides"][0]["elements"][0]
        assert table["table_rows"] == [["a\nb", "c"]]
        assert (table["w_pt"], table["table_col_widths_pt"]) == (200, [60, 140])
    assert xml.count("FF0000") == 1
    assert "C43E1C" not in xml, "the header colour must stay with the table style"


def _ppt_with_design(tmp_path: Path, shapes: str, after: str = "") -> Path:
    """Like `_ppt`, but with everything that PowerPoint needs to find the master, and a logo."""
    with zipfile.ZipFile(_ppt(tmp_path, shapes)) as z:
        parts: dict[str, str | bytes] = {n: z.read(n) for n in z.namelist()}
    kind = "application/vnd.openxmlformats-officedocument."
    types = {
        "slideMasters/slideMaster1": "presentationml.slideMaster",
        "slideLayouts/slideLayout2": "presentationml.slideLayout",
        "theme/theme1": "theme",
    }
    overrides = "".join(f'<Override PartName="/ppt/{n}.xml" ContentType="{kind}{t}+xml"/>' for n, t in types.items())
    parts["[Content_Types].xml"] = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        f'<Default Extension="xml" ContentType="application/xml"/>{overrides}</Types>'
    )
    parts["ppt/presentation.xml"] = (
        f'<p:presentation xmlns:p="{P}" xmlns:r="{REL}"><p:sldMasterIdLst><p:sldMasterId id="2147483660" r:id="rId1"/></p:sldMasterIdLst>'
        '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>'
    )
    parts["ppt/_rels/presentation.xml.rels"] = _rels(
        ("rId1", "slideMaster", "slideMasters/slideMaster1.xml"), ("rId2", "slide", "slides/slide1.xml")
    )
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = _rels(
        ("rId1", "theme", "../theme/theme1.xml"), ("rId2", "image", "../media/bg.png"), ("rId3", "slideLayout", "../slideLayouts/slideLayout2.xml")
    )
    picture = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId2"/><a:stretch/></a:blipFill></p:bgPr></p:bg>'
    parts["ppt/slideMasters/slideMaster1.xml"] = parts["ppt/slideMasters/slideMaster1.xml"].decode().replace("<p:cSld>", "<p:cSld>" + picture)
    parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].decode().replace("</p:cSld>", "</p:cSld>" + after)
    parts["ppt/media/bg.png"] = _png()
    return _package(tmp_path / "design.pptx", parts)


def test_ppt_design_of_the_file_is_kept(tmp_path):
    src = _ppt_with_design(tmp_path, _sp("T", TITLE, "", "<a:p><a:r><a:t>A</a:t></a:r></a:p>"))
    deck = json.loads(core.ppt_read_pptx_json(str(src)))
    assert deck["slides"][0]["bg_image_name"] == "bg.png"
    back, xml = _save(deck, tmp_path / "1.pptx")
    back, xml = _save(back, tmp_path / "2.pptx")
    assert "<p:bg>" not in xml, "the slide must still follow the master"
    with zipfile.ZipFile(tmp_path / "2.pptx") as z:
        names = z.namelist()
        assert len(names) == len(set(names))
        assert "Georgia" in z.read("ppt/theme/theme1.xml").decode()
        assert [n for n in names if n.startswith("ppt/slideLayouts/s")] == ["ppt/slideLayouts/slideLayout1.xml"]
        assert "slideLayouts/slideLayout1.xml" in z.read("ppt/slides/_rels/slide1.xml.rels").decode()
        assert "../media/bg.png" in z.read("ppt/slideMasters/_rels/slideMaster1.xml.rels").decode()
        assert 'id="2147483660"' in z.read("ppt/presentation.xml").decode()

    # A background that the user picks belongs to the slide
    back["slides"][0].update(bg_color="#123456", bg_image_name="")
    assert '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="123456"/>' in _save(back, tmp_path / "3.pptx")[1]
    back["theme_accent"] = "#ABCDEF"
    _save(back, tmp_path / "4.pptx")
    theme = zipfile.ZipFile(tmp_path / "4.pptx").read("ppt/theme/theme1.xml").decode()
    assert "ABCDEF" in theme and "Georgia" in theme


def test_ppt_groups_connectors_and_timing_survive(tmp_path):
    def rect(num: int, x: int) -> str:
        return _sp(f"R{num}", "", _xfrm(x, 0, 20, 20) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', num=num)

    child = _xfrm(0, 0, 100, 20).replace("</a:xfrm>", '<a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="254000"/></a:xfrm>')
    group = f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="Nhóm &amp; 1"/></p:nvGrpSpPr><p:grpSpPr>{child}</p:grpSpPr>{rect(31, 0)}{rect(32, 80)}</p:grpSp>'
    cxn = (
        '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="40" name="C"/><p:cNvCxnSpPr><a:stCxn id="31" idx="3"/><a:endCxn id="32" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>'
        f'<p:spPr>{_xfrm(20, 10, 60, 0)}<a:prstGeom prst="bentConnector2"><a:avLst/></a:prstGeom><a:ln w="6350"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
    )
    timing = (
        '<p:timing><p:tnLst><p:par><p:cTn id="1" presetID="10" presetClass="entr" nodeType="withEffect"><p:childTnLst><p:animEffect transition="in" filter="fade"><p:cBhvr>'
        '<p:cTn id="2" dur="2000"/><p:tgtEl><p:spTgt spid="30"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'
    )
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt_with_design(tmp_path, group + cxn, timing))))
    first, second, line = deck["slides"][0]["elements"]
    assert (first["groups"][0]["name"], first["x_pt"], second["x_pt"]) == ("Nhóm & 1", 0, 80)
    second["x_pt"] = 180
    back, xml = _save(deck, tmp_path / "out.pptx")
    back, xml = _save(back, tmp_path / "again.pptx")
    root = ElementTree.fromstring(xml)
    grp = root.find(f".//{{{P}}}grpSp")
    ids = {e.get("name"): e.get("id") for e in root.iter(f"{{{P}}}cNvPr")}
    assert [e.get("name") for e in grp.iter(f"{{{P}}}cNvPr")] == ["Nhóm & 1", "R31", "R32"]
    assert grp.find(f"{{{P}}}grpSpPr/{{{A}}}xfrm/{{{A}}}ext").get("cx") == str(200 * 12700)
    assert len(set(ids.values())) == len(ids)
    assert root.find(f".//{{{P}}}spTgt").get("spid") == ids["Nhóm & 1"]
    assert 'dur="2000"' in xml and "withEffect" in xml
    assert root.find(f".//{{{A}}}stCxn").get("id") == ids["R31"] and root.find(f".//{{{A}}}endCxn").get("id") == ids["R32"]
    assert 'prst="bentConnector2"' in xml

    # Timing that the user changes is written anew
    back["slides"][0]["elements"][0]["animation"] = "fly"
    assert "withEffect" not in _save(back, tmp_path / "changed.pptx")[1]


def test_ppt_edited_text_keeps_the_format_of_other_paragraphs(tmp_path):
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt(tmp_path, _sp("ND", BODY, "", LIST)))))
    body = deck["slides"][0]["elements"][0]
    body["text"] = body["text"].replace("Ba", "Bốn") + "\nNăm"
    back, xml = _save(deck, tmp_path / "out.pptx")
    assert back["slides"][0]["elements"][0]["text"] == body["text"]
    assert "• " not in "".join(e.text or "" for e in ElementTree.fromstring(xml).iter(f"{{{A}}}t")), "bullets must not double"
    assert xml.count('lvl="1"') == 2 and xml.count('sz="2400"') >= 2 and 'sz="2800"' in xml


def test_word_tracked_changes_do_not_become_formatting():
    look = {"color": "#ff0000", "underline": False, "strike": False}
    runs = [{"text": t, "revision": r, "revision_author": "A", **look} for t, r in (("x", "ins"), ("y", "del"), ("z", "moveTo"))]
    runs.append({"text": "u", "revision": "ins", "color": "", "underline": True, "underline_style": "single"})
    qdoc = QTextDocument()
    model_to_qtextdocument({"blocks": [{"kind": "paragraph", "runs": runs}]}, qdoc)
    out = [r for b in qtextdocument_to_model(qdoc)["blocks"] for r in b["runs"]]
    assert [(r["color"], r["underline"], r["strike"]) for r in out[:3]] == [("#ff0000", False, False)] * 3
    assert (out[3]["color"], out[3]["underline"]) == ("", True)


def test_ppt_swapped_colours_and_layout_picture(tmp_path):
    swap = '<p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" accent1="accent1"/></p:clrMapOvr>'
    pic = '<p:ph type="pic" idx="9"/>'
    fill = '<a:blipFill><a:blip r:embed="rId7"/><a:stretch/></a:blipFill>'
    src = _ppt_with_design(tmp_path, _sp("T", TITLE, "", "<a:p><a:r><a:t>A</a:t></a:r></a:p>") + _sp("P", pic, "", num=3), swap)
    with zipfile.ZipFile(src) as z:
        parts: dict[str, str | bytes] = {n: z.read(n) for n in z.namelist()}
    layout = "ppt/slideLayouts/slideLayout2.xml"
    parts[layout] = parts[layout].decode().replace("</p:spTree>", _sp("p", pic, _xfrm(5, 6, 70, 80) + fill) + "</p:spTree>")
    parts["ppt/slideLayouts/_rels/slideLayout2.xml.rels"] = _rels(
        ("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"), ("rId7", "image", "../media/bg.png")
    )
    deck = json.loads(core.ppt_read_pptx_json(str(_package(src, parts))))
    back, xml = _save(deck, tmp_path / "out.pptx")
    for model in (deck, back):
        title, picture = model["slides"][0]["elements"]
        assert title["text_color"] == "#FFFFFF"
        assert (picture["fill_image_name"], picture["placeholder"], picture["w_pt"]) == ("bg.png", "pic", 70)
    assert "overrideClrMapping" in xml


def test_every_media_type_is_declared(tmp_path):
    """Office refuses a file that has a part without a type."""
    data = base64.b64encode(b"x").decode()
    media = {f"m.{ext}": data for ext in ("svg", "EMF", "gif", "mp4", "odd")}
    core.ppt_write_pptx_json(json.dumps({"slides": [{}], "media": media}), str(tmp_path / "a.pptx"), False)
    core.word_write_docx_json(json.dumps({"blocks": [], "media": media}), str(tmp_path / "a.docx"), False)
    for name in ("a.pptx", "a.docx"):
        with zipfile.ZipFile(tmp_path / name) as z:
            types = z.read("[Content_Types].xml").decode()
        for ext in ("svg", "emf", "gif", "mp4", "odd"):
            assert types.count(f'Extension="{ext}"') == 1, (name, ext)


def test_word_pictures_keep_their_original_data():
    media = {"a.jpg": base64.b64encode(_png()).decode(), "b.emf": base64.b64encode(b"not shown by Qt").decode()}
    runs = [{"image_name": n, "image_width_px": 20, "image_height_px": 10} for n in media]
    qdoc = QTextDocument()
    model_to_qtextdocument({"blocks": [{"kind": "paragraph", "runs": runs}], "media": media}, qdoc)
    out = qtextdocument_to_model(qdoc)
    assert out["media"] == media
    assert [r["image_width_px"] for r in out["blocks"][0]["runs"]] == [20, 20]


def test_ppt_untouched_shapes_still_follow_the_design(tmp_path):
    look = _xfrm(10, 20, 30, 40) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
    shapes = _sp("T", TITLE, "", "<a:p><a:r><a:t>A</a:t></a:r></a:p>") + _sp("R", "", look, num=3) + _sp("S", "", look, num=4)
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt_with_design(tmp_path, shapes))))
    deck["slides"][0]["elements"][2]["fill_color"] = "#00FF00"
    back, xml = _save(deck, tmp_path / "out.pptx")
    assert xml.count("<p:spPr/>") == 1 and xml.count('schemeClr val="accent1"') == 1 and xml.count("00FF00") == 1
    back["slides"][0]["elements"][0]["x_pt"] += 5
    moved, xml = _save(back, tmp_path / "moved.pptx")
    assert "<p:spPr/>" not in xml
    assert moved["slides"][0]["elements"][0]["x_pt"] == 65


def _frame(num: int, uri: str, content: str, name: str = "O") -> str:
    place = _xfrm(100, 100, 200, 100).replace("a:xfrm", "p:xfrm")
    return (
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{num}" name="{name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>{place}'
        f'<a:graphic><a:graphicData uri="{uri}">{content}</a:graphicData></a:graphic></p:graphicFrame>'
    )


def _with_objects(tmp_path: Path) -> Path:
    """A slide with SmartArt in a group, a workbook, a video, a formula and a link to a slide."""
    dml = "http://schemas.openxmlformats.org/drawingml/2006"
    smart = _frame(5, f"{dml}/diagram", f'<dgm:relIds xmlns:dgm="{dml}/diagram" r:dm="rId10" r:lo="rId11"/>', "SmartArt")
    group = (
        '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>'
        f"{_xfrm(0, 0, 400, 400).replace('</a:xfrm>', '<a:chOff x="0" y="0"/><a:chExt cx="2540000" cy="2540000"/></a:xfrm>')}</p:grpSpPr>{smart}"
        f"{_sp('S', '', _xfrm(0, 0, 50, 50), num=6)}</p:grpSp>"
    )
    ole = '<mc:AlternateContent><mc:Choice Requires="v"><p:oleObj spid="_x0000_s1026" r:id="rId13" progId="Excel.Sheet.12"><p:embed/></p:oleObj></mc:Choice></mc:AlternateContent>'
    video = (
        '<p:pic><p:nvPicPr><p:cNvPr id="8" name="Video"/><p:cNvPicPr/><p:nvPr><a:videoFile r:link="rId14"/></p:nvPr></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="rId15"/></p:blipFill><p:spPr>{_xfrm(1, 2, 30, 40)}</p:spPr></p:pic>'
    )
    alt = '<mc:AlternateContent><mc:Choice Requires="{0}">{1}</mc:Choice><mc:Fallback>{2}</mc:Fallback></mc:AlternateContent>'
    formula = _sp("Formula", "", _xfrm(9, 9, 90, 30), "<a:p><a14:m/></a:p>", num=9)
    zoom = _frame(10, "http://schemas.microsoft.com/office/powerpoint/2016/slidezoom", "<pslz:sldZm/>")
    shapes = group + _frame(7, "http://schemas.openxmlformats.org/presentationml/2006/ole", ole, "Workbook") + video
    shapes += alt.format("a14", formula, _sp("Formula", "", _xfrm(9, 9, 90, 30), num=9)) + alt.format("pslz", zoom, _sp("Zoom", "", _xfrm(5, 5, 50, 50), num=10))
    src = _ppt_with_design(tmp_path, shapes)
    with zipfile.ZipFile(src) as z:
        parts: dict[str, str | bytes] = {n: z.read(n) for n in z.namelist()}
    mc = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="urn:a14" xmlns:pslz="urn:z"'
    parts["ppt/slides/slide1.xml"] = parts["ppt/slides/slide1.xml"].decode().replace("<p:sld ", f"<p:sld {mc} ", 1)
    new = (
        ("rId10", "diagramData", "../diagrams/data1.xml"), ("rId11", "diagramLayout", "../diagrams/layout1.xml"),
        ("rId12", "diagramDrawing", "../diagrams/drawing1.xml"), ("rId13", "package", "../embeddings/book.xlsx"),
        ("rId14", "video", "../media/m.mp4"), ("rId15", "image", "../media/bg.png"), ("rId16", "vmlDrawing", "../drawings/vml1.vml"),
    )
    rels = parts["ppt/slides/_rels/slide1.xml.rels"].decode()
    parts["ppt/slides/_rels/slide1.xml.rels"] = rels.replace("</Relationships>", _rels(*new).split(">", 1)[1])
    text = "<dgm:pt><dgm:t><a:p><a:r><a:t>Bước</a:t></a:r></a:p></dgm:t></dgm:pt>"
    ext = '<dgm:extLst><a:ext uri="d"><dsp:dataModelExt xmlns:dsp="urn:dsp" relId="rId12"/></a:ext></dgm:extLst>'
    parts["ppt/diagrams/data1.xml"] = f'<dgm:dataModel xmlns:dgm="urn:d" xmlns:a="{A}"><dgm:ptLst>{text}</dgm:ptLst>{ext}</dgm:dataModel>'
    parts["ppt/diagrams/layout1.xml"] = '<dgm:layoutDef xmlns:dgm="urn:d"/>'
    drawn = f'{_xfrm(0, 0, 100, 50)}<a:prstGeom prst="chevron"/><a:solidFill><a:schemeClr val="accent1"/></a:solidFill>'
    parts["ppt/diagrams/drawing1.xml"] = (
        f'<dsp:drawing xmlns:dsp="urn:dsp" xmlns:a="{A}"><dsp:spTree>{_sp("d", "", drawn, "<a:p><a:r><a:t>Bước</a:t></a:r></a:p>").replace("p:", "dsp:")}</dsp:spTree></dsp:drawing>'
    )
    parts["ppt/embeddings/book.xlsx"] = b"\x00workbook"
    parts["ppt/media/m.mp4"] = b"video"
    parts["ppt/drawings/vml1.vml"] = '<xml xmlns:v="urn:v" xmlns:o="urn:o"><v:shape id="_x0000_s1026"><v:imagedata o:relid="rId1"/></v:shape></xml>'
    parts["ppt/drawings/_rels/vml1.vml.rels"] = _rels(("rId1", "image", "../media/bg.png"))
    return _package(src, parts)


def _check_parts(path: Path) -> dict[str, bytes]:
    """All relationships lead to a part, and all IDs in the slide have a relationship."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    assert len(parts) == len(zipfile.ZipFile(path).namelist())
    for name, data in parts.items():
        if name.endswith(".rels"):
            folder = Path(name).parent.parent
            for rel in ElementTree.fromstring(data):
                if rel.get("TargetMode") != "External":
                    target = rel.get("Target", "")
                    full = target.lstrip("/") if target.startswith("/") else (folder / target).as_posix()
                    steps: list[str] = []
                    for step in full.split("/"):
                        steps = steps[:-1] if step == ".." else [*steps, step]
                    assert "/".join(steps) in parts, (name, target)
    slide = parts["ppt/slides/slide1.xml"].decode()
    ids = {r.get("Id") for r in ElementTree.fromstring(parts["ppt/slides/_rels/slide1.xml.rels"])}
    assert set(re.findall(r' r:\w+="([^"]+)"', slide)) <= ids
    return parts


def test_ppt_objects_that_cannot_be_edited_survive(tmp_path):
    first = json.loads(core.ppt_read_pptx_json(str(_with_objects(tmp_path))))
    out = tmp_path / "out.pptx"
    back, xml = _save(first, out)
    for deck in (first, back):
        shapes = {e["name"]: e for e in deck["slides"][0]["elements"]}
        assert [n for n, e in shapes.items() if e["kind"] == "object"] == ["SmartArt", "Workbook", "Video", "Formula"]
        # The group makes its shapes twice as large
        assert [shapes["SmartArt"][k] for k in ("x_pt", "y_pt", "w_pt", "h_pt")] == [200, 200, 400, 200]
        [shape] = shapes["SmartArt"]["object"]["preview"]
        assert (shape["kind"], shape["fill_color"], shape["text"]) == ("freeform", "#156082", "Bước")
        assert shapes["Workbook"]["object"]["preview"][0]["image_name"] == "bg.png"
        assert shapes["Video"]["object"]["preview"][0]["kind"] == "image"
        assert shapes["Zoom"]["kind"] != "object"
    parts = _check_parts(out)
    assert b"\x00workbook" in parts.values() and "spid=" not in xml and "<a14:m/>" in xml
    rel = re.search(r'Id="(\w+)"[^>]*diagramDrawing', parts["ppt/slides/_rels/slide1.xml.rels"].decode())
    assert any(f'relId="{rel[1]}"'.encode() in p for p in parts.values())


def test_ppt_objects_can_be_moved_resized_and_copied(tmp_path):
    deck = json.loads(core.ppt_read_pptx_json(str(_with_objects(tmp_path))))
    elements = deck["slides"][0]["elements"]
    copy = json.loads(json.dumps(elements[0]))
    elements.append({**copy, "id": "copy", "groups": [], "x_pt": 7})
    elements[0]["w_pt"] = 300
    elements[2]["y_pt"] = 11
    out = tmp_path / "out.pptx"
    back, _ = _save(deck, out)
    parts = _check_parts(out)
    # PowerPoint makes a new drawing for the resized SmartArt, but needs the one of the copy
    assert sum(b"<dsp:drawing " in p for p in parts.values()) == 1
    assert sum(b"dataModelExt" in p for p in parts.values()) == 1
    shapes = back["slides"][0]["elements"]
    assert [shapes[0]["w_pt"], shapes[2]["y_pt"], shapes[-1]["x_pt"]] == [300, 11, 7]
    assert shapes[0]["object"]["preview"][0]["text"] == "Bước"


def test_ppt_text_keeps_the_theme_font(tmp_path):
    """A theme can have another font for Vietnamese, which a fixed font name would replace."""
    text = "<a:p><a:r><a:t>Tiêu đề</a:t></a:r></a:p>"
    deck = json.loads(core.ppt_read_pptx_json(str(_ppt_with_design(tmp_path, _sp("T", TITLE, "", text)))))
    assert deck["slides"][0]["elements"][0]["font_family"] == "Georgia"
    _, xml = _save(deck, tmp_path / "out.pptx")
    assert 'typeface="+mj-lt"' in xml and "Georgia" not in xml
