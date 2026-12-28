"""Files that Excel refused to open, or that lost something, after HMS-ECELL saved them.

Every record layout checked here was compared with a file written by Excel itself.
"""

from __future__ import annotations

import re
import struct
import zipfile

import pytest

from hms_excel.bridge import WorkbookBridge


@pytest.fixture()
def book(qapp):
    bridge = WorkbookBridge()
    bridge.set_cell_input(0, 0, "a")
    return bridge


@pytest.fixture(scope="module")
def qapp():
    from PySide6.QtWidgets import QApplication

    return QApplication.instance() or QApplication([])


def reopen(path):
    bridge = WorkbookBridge()
    bridge.load_workbook(str(path))
    return bridge


def xls_records(path):
    """(record id, body) of the Workbook stream; the stream starts at the first BOF."""
    data = path.read_bytes()
    pos = data.index(b"\x09\x08\x10\x00\x00\x06\x05\x00")
    out = []
    while pos + 4 <= len(data):
        rec, size = struct.unpack_from("<HH", data, pos)
        if rec == 0 and size == 0:
            break
        out.append((rec, data[pos + 4 : pos + 4 + size]))
        pos += 4 + size
    return out


def xlsb_records(path, part):
    data = zipfile.ZipFile(path).read(part)
    pos, out = 0, []
    while pos < len(data):
        rec = data[pos]
        pos += 1
        if rec & 0x80:
            rec = (rec & 0x7F) | (data[pos] << 7)
            pos += 1
        size = shift = 0
        while True:
            byte = data[pos]
            pos += 1
            size |= (byte & 0x7F) << shift
            shift += 7
            if not byte & 0x80:
                break
        out.append((rec, data[pos : pos + size]))
        pos += size
    return out


# --- renaming a sheet -------------------------------------------------------------------------


def test_formulas_follow_a_renamed_sheet(book):
    book.add_sheet("Phụ", switch=False)
    book.add_sheet("Phụ 2", switch=False)
    book.set_cell_input("Phụ", 0, 0, "5")
    book.set_cell_input("Phụ 2", 0, 0, "7")
    first = book.active_sheet()
    formulas = {
        1: ("=Phụ!A1*2", "='Kho hàng'!A1*2", "10"),
        2: ("=phụ!A1*2", "='Kho hàng'!A1*2", "10"),
        3: ("=SUM(Phụ!A1:A3)", "=SUM('Kho hàng'!A1:A3)", "5"),
        4: ("='Phụ 2'!A1", "='Phụ 2'!A1", "7"),
        5: ('="Phụ!A1"', '="Phụ!A1"', "Phụ!A1"),
        6: ("=SUM('Phụ:Phụ 2'!A1)", "=SUM('Kho hàng:Phụ 2'!A1)", "12"),
    }
    for row, (text, _, _) in formulas.items():
        book.set_cell_input(first, row, 0, text)
    shown_before = {r: book.get_cell_display(first, r, 0) for r in formulas}

    book.rename_sheet("Phụ", "Kho hàng")
    for row, (_, formula, shown) in formulas.items():
        assert book.get_cell_formula(first, row, 0) == formula
        assert book.get_cell_display(first, row, 0) == shown

    book.undo()
    assert {r: book.get_cell_display(first, r, 0) for r in formulas} == shown_before
    assert book.get_cell_formula(first, 1, 0) == "=Phụ!A1*2"
    assert book.get_cell_formula(first, 6, 0) == "=SUM('Phụ:Phụ 2'!A1)"
    book.redo()
    assert book.get_cell_formula(first, 1, 0) == "='Kho hàng'!A1*2"


def test_rules_and_links_follow_a_renamed_sheet(book):
    book.add_sheet("Data", switch=False)
    book.add_cf_rule("A1:A5", {"type": "expression", "formula": "=Data!$A$1>3"})
    book.set_validation("B1:B5", {"type": "list", "formula1": "=Data!$A$1:$A$3"})
    book.set_cell_hyperlink(0, 2, None, location="Data!B2")
    book.rename_sheet("Data", "Kho")
    assert "Kho!$A$1>3" in str(book.list_cf_rules())
    assert "Kho!$A$1:$A$3" in str(book.list_validations())
    assert book.get_cell_hyperlink_info(0, 2)["location"] == "Kho!B2"


# --- pivot tables -----------------------------------------------------------------------------


def test_pivot_from_excel_keeps_its_text_field_as_text(book, tmp_path):
    """Excel leaves `containsString` out when a field has text; the default is true."""
    for row, (name, value) in enumerate([("Hàng", "Tiền"), ("Bút", 1), ("Vở", 2), ("Bút", 3)]):
        book.set_cell_input(row, 0, name)
        book.set_cell_input(row, 1, str(value))
    sheet = book.active_sheet()
    book.create_pivot_table(
        dest_sheet=sheet,
        top_left=(2, 4),
        source_sheet=sheet,
        source_range="A1:B4",
        fields=[{"name": "Hàng", "orientation": "row"}],
        data_fields=[{"field_name": "Tiền", "function": "sum"}],
    )
    first = tmp_path / "a.xlsx"
    book.save_xlsx(str(first))

    # The same file as Excel writes it: no attribute on a field that holds text.
    excel_like = tmp_path / "b.xlsx"
    with zipfile.ZipFile(first) as src, zipfile.ZipFile(excel_like, "w") as dst:
        for name in src.namelist():
            body = src.read(name)
            if "pivotCacheDefinition" in name and name.endswith(".xml"):
                body = re.sub(rb' containsString="1"', b"", body)
            dst.writestr(name, body)
    again = tmp_path / "c.xlsx"
    reopen(excel_like).save_xlsx(str(again))
    with zipfile.ZipFile(again) as z:
        name = next(n for n in z.namelist() if re.search(r"pivotCacheDefinition\d+\.xml$", n))
        field = re.search(r'name="Hàng".*?<sharedItems([^>]*)>', z.read(name).decode(), re.S)
    assert 'containsString="0"' not in field.group(1)


# --- .xls -------------------------------------------------------------------------------------


def test_xls_protection_records_are_where_excel_wants_them(book, tmp_path):
    path = tmp_path / "p.xls"
    book.protect_sheet(password="abc", legacy_hash=True, allow_format_cells=True)
    book.save_xls(str(path))
    records = xls_records(path)
    ids = [r for r, _ in records]
    sheet = ids.index(0x0809, 1)
    assert sheet < ids.index(0x0013, sheet) < ids.index(0x0055, sheet)
    assert ids.index(0x0012, sheet) < ids.index(0x0055, sheet)
    header = next(b for r, b in records if r == 0x0867)
    assert len(header) == 23
    assert header[14] == 1 and header[15:19] == b"\xff" * 4
    assert reopen(path).get_protection_status()["sheet_protected"]


def test_xls_notes_have_the_drawing_excel_needs(book, tmp_path):
    path = tmp_path / "n.xls"
    many = 1100  # more than one block of shape ids
    for row in range(many):
        book.set_comment(row, 1, f"n{row}", author="A")
    book.add_sheet("Hai")
    book.set_comment(2, 2, "có dấu " * 1500, author="Tác giả")
    book.save_xls(str(path))
    records = xls_records(path)
    ids = [r for r, _ in records]

    group = records[ids.index(0x00EB)][1]
    assert ids.index(0x00EB) < ids.index(0x00FC)
    _, blocks, shapes, drawings = struct.unpack_from("<4I", group, 16)
    assert (blocks, shapes, drawings) == (4, many + 1 + 2, 2)
    assert struct.unpack_from("<I", group, 4)[0] == len(group) - 8

    starts = [i for i, r in enumerate(ids) if r == 0x0809][1:]
    for start, count in zip(starts, (many, 1), strict=True):
        end = ids.index(0x000A, start)
        part = records[start:end]
        assert [r for r, _ in part].count(0x005D) == count
        assert [r for r, _ in part].count(0x001C) == count
        drawing = b"".join(b for r, b in part if r == 0x00EC)
        assert struct.unpack_from("<I", drawing, 4)[0] == len(drawing) - 8
    back = reopen(path)
    names = back.sheet_names()
    assert len(back.list_comments(names[0])) == many
    assert back.get_cell_comment(2, 2, sheet="Hai") == ("có dấu " * 1500)


LINKS = [
    ("https://example.com/a?b=c&d=1", None, 0x03),
    ("mailto:an@example.com", None, 0x03),
    (r"C:\Tài liệu\a b.xlsx", None, 0x03),
    (r"C:\x\y.txt", None, 0x03),
    (r"\\may-chu\chung\tệp.xlsx", None, 0x103),
    ("thu muc/tep.docx", None, 0x01),
    ("https://example.com/", "phan2", 0x0B),
    (None, "Sheet1!B2", 0x08),
]


def test_xls_links_have_the_flags_excel_writes(book, tmp_path):
    path = tmp_path / "l.xls"
    for row, (target, location, _) in enumerate(LINKS):
        book.set_cell_hyperlink(row, 0, target, location=location)
        book.set_cell_hyperlink(row, 1, target, location=location, display="Xem")
    book.save_xls(str(path))
    flags = {}
    for rec, body in xls_records(path):
        if rec == 0x01B8:
            row, _, col = struct.unpack_from("<HHH", body)
            flags[row, col] = struct.unpack_from("<I", body, 28)[0]
    back = reopen(path)
    for row, (target, location, want) in enumerate(LINKS):
        assert flags[row, 0] & ~0x14 == want
        assert flags[row, 1] == want | 0x14
        link = back.get_cell_hyperlink_info(row, 1)
        assert (link["target"] or None, link["location"]) == (target, location)
        assert link["display"] == "Xem"


# --- .xlsb ------------------------------------------------------------------------------------


def test_xlsb_header_and_footer_are_closed(book, tmp_path):
    path = tmp_path / "h.xlsb"
    book.set_page_setup(
        {"header_footer": {"odd_header": "&C&BBáo cáo", "odd_footer": "&LTrang &P"}}
    )
    book.save_xlsb(str(path))
    ids = [r for r, _ in xlsb_records(path, "xl/worksheets/sheet1.bin")]
    assert ids[ids.index(0x01DF) + 1] == 0x01E0
    setup = reopen(path).get_page_setup()
    assert "Báo cáo" in str(setup) and "Trang &P" in str(setup)


# --- LET and LAMBDA ---------------------------------------------------------------------------

NAMED = [
    ("=LET(x,5,y,x*2,x+y)", "15", "_xlfn.LET(_xlpm.x,5,_xlpm.y,_xlpm.x*2,_xlpm.x+_xlpm.y)"),
    ("=LAMBDA(a,b,a*b)(3,4)", "12", "_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a*_xlpm.b)(3,4)"),
    (
        "=LET(f,LAMBDA(n,n+1),f(2))",
        "3",
        "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.n,_xlpm.n+1),_xlpm.f(2))",
    ),
    (
        '=LET(so,SUM(1,2),so&" so")',
        "3 so",
        '_xlfn.LET(_xlpm.so,SUM(1,2),_xlpm.so&" so")',
    ),
]


@pytest.mark.parametrize(("formula", "shown", "stored"), NAMED)
def test_let_and_lambda_names_are_stored_as_excel_stores_them(
    book, tmp_path, formula, shown, stored
):
    book.set_cell_input(0, 0, formula)
    xlsx, xlsb = tmp_path / "l.xlsx", tmp_path / "l.xlsb"
    book.save_xlsx(str(xlsx))
    book.save_xlsb(str(xlsb))
    text = zipfile.ZipFile(xlsx).read("xl/worksheets/sheet1.xml").decode()
    assert re.search(r"<f[^>]*>(.*?)</f>", text).group(1).replace("&amp;", "&").replace(
        "&quot;", '"'
    ) == stored
    names = [b.decode("utf-16le", "replace") for r, b in xlsb_records(xlsb, "xl/workbook.bin")
             if r == 0x27]
    names += [b[1:].decode("utf-16le", "replace")
              for r, b in xlsb_records(xlsb, "xl/workbook.bin") if r == 0x27]
    paths = [xlsx]
    if not formula.endswith(")(3,4)"):  # .xlsb keeps only the value of a LAMBDA called at once
        paths.append(xlsb)
        assert any("_xlfn.L" in n for n in names) and any("_xlpm." in n for n in names)
    for path in paths:
        back = reopen(path)
        assert back.get_cell_formula(0, 0).replace("_xlfn.", "") == formula
        assert back.get_cell_display(0, 0) == shown
        assert back.list_defined_names() == []


# --- charts of Excel 2016 ---------------------------------------------------------------------

CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
KINDS = {
    "waterfall": ("waterfall", "val", "<cx:layoutPr><cx:subtotals/></cx:layoutPr>"),
    "funnel": ("funnel", "val", ""),
    "treemap": ("treemap", "size", ""),
    "sunburst": ("sunburst", "size", ""),
    "histogram": (
        "clusteredColumn",
        "val",
        '<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>',
    ),
    "box_whisker": ("boxWhisker", "val", ""),
}


def excel_chart_file(book, tmp_path, kind):
    """A workbook with one chart as Excel writes it, made from an ordinary column chart."""
    layout, dim, pr = KINDS[kind]
    for row, (name, value) in enumerate([("Tên", "Thu"), ("A", 3), ("B", 5), ("C", 2)]):
        book.set_cell_input(row, 0, name)
        book.set_cell_input(row, 1, str(value))
    sheet = book.active_sheet()
    book.create_chart(chart_type="column_clustered", source_range="A1:B4", title="Cũ")
    plain, path = tmp_path / "plain.xlsx", tmp_path / f"{kind}.xlsx"
    book.save_xlsx(str(plain))
    chart = (
        f'<cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        f'xmlns:cx="{CX}"><cx:chartData><cx:data id="0"><cx:strDim type="cat">'
        f'<cx:f>{sheet}!$A$2:$A$4</cx:f></cx:strDim><cx:numDim type="{dim}">'
        f"<cx:f>{sheet}!$B$2:$B$4</cx:f></cx:numDim></cx:data></cx:chartData><cx:chart>"
        f'<cx:title pos="t"><cx:tx><cx:rich><a:p><a:r><a:t>Tiền </a:t></a:r><a:r>'
        f"<a:t>thu</a:t></a:r></a:p></cx:rich></cx:tx></cx:title><cx:plotArea>"
        f'<cx:plotAreaRegion><cx:series layoutId="{layout}" uniqueId="{{GIU-LAI}}"><cx:tx>'
        f"<cx:txData><cx:f>{sheet}!$B$1</cx:f><cx:v>Thu</cx:v></cx:txData></cx:tx>"
        f'<cx:dataId val="0"/>{pr}</cx:series></cx:plotAreaRegion></cx:plotArea>'
        f'<cx:legend pos="t"/></cx:chart></cx:chartSpace>'
    )
    rels = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Target="style1.xml" '
        'Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(plain) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            if name == "xl/charts/chart1.xml":
                continue
            text = src.read(name).decode()
            if name == "[Content_Types].xml":
                text = re.sub(
                    r'<Override PartName="/xl/charts/chart1.xml"[^>]*/>',
                    '<Override PartName="/xl/charts/chartEx1.xml" '
                    'ContentType="application/vnd.ms-office.chartex+xml"/>'
                    '<Override PartName="/xl/charts/style1.xml" '
                    'ContentType="application/vnd.ms-office.chartstyle+xml"/>',
                    text,
                )
            elif "drawings/_rels" in name:
                text = text.replace("chart1.xml", "chartEx1.xml").replace(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
                    "http://schemas.microsoft.com/office/2014/relationships/chartEx",
                )
            elif "drawings/drawing" in name:
                text = text.replace(
                    "http://schemas.openxmlformats.org/drawingml/2006/chart", CX
                )
            dst.writestr(name, text)
        dst.writestr("xl/charts/chartEx1.xml", chart)
        dst.writestr("xl/charts/style1.xml", "<cs:chartStyle xmlns:cs='urn:x' id='395'/>")
        dst.writestr("xl/charts/_rels/chartEx1.xml.rels", rels)
    return path, chart


def chart_parts(path):
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("xl/charts/")]
        return {n: z.read(n).decode() for n in names}, {
            n: z.read(n).decode()
            for n in z.namelist()
            if "drawings/" in n or n == "[Content_Types].xml"
        }


@pytest.mark.parametrize("kind", KINDS)
def test_new_chart_kinds_come_back_as_they_were(book, tmp_path, kind):
    path, chart = excel_chart_file(book, tmp_path, kind)
    back = reopen(path)
    spec = back.list_charts()[0]
    assert (spec["chart_type"], spec["title"]) == (kind, "Tiền thu")
    out = tmp_path / "out.xlsx"
    back.save_xlsx(str(out))
    charts, around = chart_parts(out)
    assert charts["xl/charts/chartEx1.xml"] == chart
    assert "xl/charts/chart1.xml" not in charts
    assert any("395" in body for body in charts.values())
    assert len(charts) == 3
    types = around["[Content_Types].xml"]
    assert 'chartEx1.xml" ContentType="application/vnd.ms-office.chartex+xml"' in types
    assert "relationships/chartEx" in around["xl/drawings/_rels/drawing1.xml.rels"]
    needs = "cx2" if kind == "funnel" else "cx1"
    assert f'Requires="{needs}"' in around["xl/drawings/drawing1.xml"]


def test_edits_go_into_the_original_chart(book, tmp_path):
    path, _ = excel_chart_file(book, tmp_path, "waterfall")
    back = reopen(path)
    chart_id = back.list_charts()[0]["id"]
    back.update_chart(chart_id, title="Lãi & lỗ")
    back.rename_sheet(back.active_sheet(), "Số liệu")
    out = tmp_path / "out.xlsx"
    back.save_xlsx(str(out))
    text = chart_parts(out)[0]["xl/charts/chartEx1.xml"]
    assert "Lãi &amp; lỗ" in text and "Tiền" not in text
    assert "GIU-LAI" in text  # still Excel's own XML
    assert "'Số liệu'!$B$2:$B$4" in text.replace("&apos;", "'")
    assert reopen(out).list_charts()[0]["title"] == "Lãi & lỗ"


def test_a_chart_changed_too_much_is_written_anew(book, tmp_path):
    path, _ = excel_chart_file(book, tmp_path, "waterfall")
    back = reopen(path)
    chart_id = back.list_charts()[0]["id"]
    back.update_chart(chart_id, chart_type="pareto", y_axis={"title": "Đồng"})
    out = tmp_path / "out.xlsx"
    back.save_xlsx(str(out))
    text = chart_parts(out)[0]["xl/charts/chartEx1.xml"]
    assert 'layoutId="paretoLine"' in text and "Đồng" in text
    again = reopen(out).list_charts()[0]
    assert again["chart_type"] == "pareto" and len(again["series"]) == 1
    assert again["y_axis"]["title"] == "Đồng"

    back.update_chart(chart_id, chart_type="column_clustered")
    back.save_xlsx(str(out))
    assert "xl/charts/chart1.xml" in chart_parts(out)[0]


def test_new_error_kinds_are_not_written_as_values(book, tmp_path):
    """Excel refuses a workbook with `<v>#CALC!</v>` or `<v>#SPILL!</v>`."""
    for row in range(1, 4):
        book.set_cell_input(row, 0, "7")
    book.set_cell_input(0, 2, "=UNIQUE(A2:A4,,TRUE)")
    book.set_cell_input(0, 3, "=SEQUENCE(3)")
    book.set_cell_input(1, 3, "chặn")
    assert [book.get_cell_display(0, c) for c in (2, 3)] == ["#CALC!", "#SPILL!"]
    path = tmp_path / "e.xlsx"
    book.save_xlsx(str(path))
    text = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    assert "#CALC!" not in text and "#SPILL!" not in text
    assert text.count('ca="1"') == 2
    back = reopen(path)
    assert [back.get_cell_display(0, c) for c in (2, 3)] == ["#CALC!", "#SPILL!"]


def test_array_constants_have_the_class_excel_writes(book, tmp_path):
    """0x20 (reference class) inside an operator made Excel stop working."""
    book.set_cell_input(0, 0, "=SUM({1,2;3,4}*{1;2})")
    path = tmp_path / "a.xlsb"
    book.save_xlsb(str(path))
    formula = next(b for r, b in xlsb_records(path, "xl/worksheets/sheet1.bin") if r == 9)
    assert formula[22] == 0x60 and formula[37] == 0x60
    assert reopen(path).get_cell_formula(0, 0) == "=SUM({1,2;3,4}*{1;2})"


# --- formulas over whole ranges ---------------------------------------------------------------

FORMATS = ("xlsx", "xlsb", "xls")


def numbers(bridge, count=5):
    for row in range(count):
        bridge.set_cell_input(row, 0, str(row + 1))


def save(bridge, path):
    getattr(bridge, f"save_{path.suffix[1:]}")(str(path))


def rewrite(path, part, *changes):
    """Changes text of one part of a zipped file."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    text = parts[part].decode()
    for old, new in changes:
        assert old in text
        text = text.replace(old, new)
    parts[part] = text.encode()
    with zipfile.ZipFile(path, "w") as z:
        for name, body in parts.items():
            z.writestr(name, body)


@pytest.mark.parametrize("ext", FORMATS)
def test_range_formulas_keep_text_and_value(book, tmp_path, ext):
    numbers(book)
    formulas = {
        0: ("=SUM(IF(A1:A5>2,A1:A5))", "12"),
        1: ("=SUM(A1:A5*2)", "30"),
        2: ("=SUMPRODUCT((A1:A5>2)*A1:A5)", "12"),
        3: ("=SUM(@A1:A5,A1:A5*2)", "34"),
        4: ("=AREAS((A1,A2:A3))", "2"),
        5: ("=MROUND(7,3)+GCD(12,18)", "12"),
        6: ("=INDEX(A1:A5,3)*2", "6"),
        7: ("=NOPE(1,A1:A2)", "#NAME?"),
    }
    for row, (text, _) in formulas.items():
        book.set_cell_input(row, 2, text)
    book.set_cell_input(0, 4, "=A1:A3*2")
    path = tmp_path / f"r.{ext}"
    save(book, path)
    back = reopen(path)
    for _ in range(2):
        for row, (text, shown) in formulas.items():
            assert (back.get_cell_formula(row, 2), back.get_cell_display(row, 2)) == (text, shown)
        assert [back.get_cell_display(r, 4) for r in range(4)] == ["2", "4", "6", ""]
        assert [back.get_cell_formula(r, 4) for r in range(3)] == ["=A1:A3*2", None, None]
        back._wb.recalculate()


def test_xlsx_marks_only_formulas_that_need_whole_ranges(book, tmp_path):
    """Without the mark Excel shows `SUM(IF(@A1:A5>2,A1:A5))` and another number."""
    numbers(book)
    for row, text in enumerate(
        ("=SUM(IF(A1:A5>2,A1:A5))", "=SUM(A1:A5)", "=INDEX(A1:A5,2)", "=LEN(@A1:A5)")
    ):
        book.set_cell_input(row, 2, text)
    path = tmp_path / "m.xlsx"
    book.save_xlsx(str(path))
    xml = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode()
    assert re.findall(r"<f[^>]*>[^<]*</f>", xml) == [
        '<f t="array" ref="C1">SUM(IF(A1:A5&gt;2,A1:A5))</f>',
        "<f>SUM(A1:A5)</f>",
        "<f>INDEX(A1:A5,2)</f>",
        "<f>LEN(A1:A5)</f>",
    ]


def test_signs_for_one_cell_and_for_a_spilled_range(book, tmp_path):
    """Excel refuses an `.xlsx` with `C1#` or `@A1` in a formula, a name or a rule."""
    numbers(book)
    book.set_cell_input(0, 2, "=A1:A3*2")
    book.set_cell_input(0, 4, "=SUM(C1#)")
    book.set_cell_input(1, 4, "=SUM(@A1:A5)")
    book.set_defined_name("tran", "=Sheet1!$C$1#")
    book.set_validation("G1", {"type": "list", "formula1": "=$C$1#"})
    path = tmp_path / "s.xlsx"
    book.save_xlsx(str(path))
    z = zipfile.ZipFile(path)
    sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert "<f>SUM(_xlfn.ANCHORARRAY(C1))</f>" in sheet
    assert "<f>SUM(_xlfn.SINGLE(A1:A5))</f>" in sheet
    assert "<formula1>_xlfn.ANCHORARRAY($C$1)</formula1>" in sheet
    assert "_xlfn.ANCHORARRAY(Sheet1!$C$1)" in z.read("xl/workbook.xml").decode()
    back = reopen(path)
    assert back.get_cell_formula(0, 4) == "=SUM(C1#)"
    assert back.get_cell_formula(1, 4) == "=SUM(@A1:A5)"
    assert back.get_validation_at(0, 6)["formula1"] == "=$C$1#"


def test_one_cell_of_a_range_in_files_of_older_excel(book, tmp_path):
    """Such a formula has no mark: Excel takes one cell, and shows `@`."""
    numbers(book)
    book.set_cell_input(1, 2, "=SUM(@A1:A5*2)")
    path = tmp_path / "o.xlsx"
    book.save_xlsx(str(path))
    rewrite(path, "docProps/app.xml", ("HMS-ECELL", "Microsoft Excel"))
    back = reopen(path)
    back._wb.recalculate()
    assert (back.get_cell_formula(1, 2), back.get_cell_display(1, 2)) == ("=SUM(@A1:A5*2)", "4")


def test_files_of_older_hms_ecell_keep_their_meaning(book, tmp_path):
    numbers(book)
    book.set_cell_input(1, 2, "=SUM(@A1:A5*2)")
    old = tmp_path / "old.xlsx"
    book.save_xlsx(str(old))
    rewrite(old, "docProps/app.xml", ("16.0301", "16.0300"))
    back = reopen(old)
    back._wb.recalculate()
    assert (back.get_cell_formula(1, 2), back.get_cell_display(1, 2)) == ("=SUM(A1:A5*2)", "30")
    # Saved again it is a file of this version, with everything marked
    back.set_cell_input(2, 2, "=SUM(@A1:A5*2)")
    new = tmp_path / "new.xlsx"
    back.save_xlsx(str(new))
    again = reopen(new)
    assert [again.get_cell_formula(r, 2) for r in (1, 2)] == ["=SUM(A1:A5*2)", "=SUM(@A1:A5*2)"]


def test_xls_calls_toolpak_functions_as_an_add_in(book, tmp_path):
    """By number they came out as `=#N/A` in Excel."""
    book.set_cell_input(0, 0, "=MROUND(7,3)")
    path = tmp_path / "t.xls"
    book.save_xls(str(path))
    records = xls_records(path)
    assert (0x1AE, b"\x01\x00\x01\x3a") in records
    assert any(r == 0x23 and b[8:14] == b"MROUND" for r, b in records)
    formula = next(b for r, b in records if r == 6)
    assert formula[22] == 0x39 and formula[-4:] == b"\x42\x03\xff\x00"


def test_unknown_functions_are_names_without_a_formula(book, tmp_path):
    """As add-in names they made Excel refuse the whole `.xlsb` file."""
    book.set_cell_input(0, 0, "=NOPE(1)+khongco")
    path = tmp_path / "u.xlsb"
    book.save_xlsb(str(path))
    records = xlsb_records(path, "xl/workbook.bin")
    names = [b for r, b in records if r == 0x27]
    assert [b[-12:] for b in names] == [b"\0" * 8 + b"\xff" * 4] * 2
    assert not any(r in (0x163, 0x168) for r, _ in records)
    back = reopen(path)
    assert back.get_cell_formula(0, 0) == "=NOPE(1)+khongco"
    assert back.list_defined_names() == []


@pytest.mark.parametrize("ext", ("xlsb", "xls"))
def test_table_references_become_ranges(book, tmp_path, ext):
    for r, row in enumerate((("Tên", "Tiền"), ("a", "10"), ("b", "20"))):
        for c, text in enumerate(row):
            book.set_cell_input(r, c, text)
    name = book.create_table(0, 0, 2, 1, name="tblBan")
    assert name
    book.set_cell_input(0, 4, "=SUM(tblBan[Tiền])")
    path = tmp_path / f"b.{ext}"
    save(book, path)
    back = reopen(path)
    assert (back.get_cell_formula(0, 4), back.get_cell_display(0, 4)) == ("=SUM($B$2:$B$3)", "30")
