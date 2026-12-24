"""Round 16 REA + Microsoft Office 16 parity tests across all 5 Rust modules & 6 apps."""

from __future__ import annotations

from datetime import datetime, timedelta
import json
from pathlib import Path
import zipfile

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QMouseEvent, QTextCursor
from PySide6.QtWidgets import QComboBox

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.ppoint.canvas import SlideShowWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_werd_r16_vml_watermark_dropcap_toc_gutter_linenums_table_banding(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    try:
        win.editor.clear()
        cur = win.editor.textCursor()
        cur.insertText("Chương 1 Tổng quan")
        win._on_command("werd.style_h1")
        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        win._on_command("werd.style_normal")
        cur = win.editor.textCursor()
        cur.insertText("Ngày xửa ngày xưa trong HMS-EDOC Round 16 có Drop Cap thật.")
        assert win.set_drop_cap(3) == 3
        assert win.toggle_widow_control(True) is True

        # Insert TOC at end (emits OOXML TOC field)
        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        win.editor.setTextCursor(cur)
        win._on_command("werd.toc_insert")

        # Insert 3x2 table with banding & custom border color
        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(3, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Cột A")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Cột B")
        tbl.cellAt(1, 0).firstCursorPosition().insertText("Dòng 1")
        tbl.cellAt(1, 1).firstCursorPosition().insertText("100")
        tbl.cellAt(2, 0).firstCursorPosition().insertText("Dòng 2")
        tbl.cellAt(2, 1).firstCursorPosition().insertText("200")
        win.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        assert win.set_table_banding(True, border_color="#185ABD") is True

        # Real VML watermark, Gutter & Line Numbering
        win.paper_frame.watermark_text = "CONFIDENTIAL"
        assert win.set_gutter_twips(720) == 720
        ln_res = win.set_line_numbering(True, count_by=2, restart="newPage")
        assert ln_res["line_numbering"] is True
        assert ln_res["line_num_count_by"] == 2

        out_docx = tmp_path / "r16_werd.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx) as zf:
            hdr1 = zf.read("word/header1.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert "PowerPlusWaterMarkObject1" in hdr1
        assert 'string="CONFIDENTIAL"' in hdr1
        assert 'w:dropCap="drop" w:lines="3"' in dxml
        assert "<w:widowControl/>" in dxml
        assert "TOC \\o" in dxml
        assert 'w:gutter="720"' in dxml
        assert '<w:lnNumType w:countBy="2" w:restart="newPage"/>' in dxml
        assert 'w:noHBand="0"' in dxml
        assert 'w:color="185ABD"' in dxml
    finally:
        win.set_dirty(False)
        win.close()

    win2 = WerdMainWindow()
    try:
        win2.on_load_file(out_docx)
        assert win2.paper_frame.watermark_text == "CONFIDENTIAL"
        assert win2.header_edit.text() == ""
        assert int(win2._page_setup["gutter_twips"]) == 720
        assert bool(win2._page_setup["line_numbering"]) is True
        assert int(win2._page_setup["line_num_count_by"]) == 2
        assert win2.editor.line_numbering is True
        m2 = win2.to_document_model()
        dc_paras = [b for b in m2["blocks"] if b["kind"] == "paragraph" and b.get("drop_cap_lines") == 3]
        assert len(dc_paras) == 1
        assert dc_paras[0]["widow_control"] is True
        assert "".join(r["text"] for r in dc_paras[0]["runs"]).startswith("Ngày xửa ngày xưa")
        toc_paras = [b for b in m2["blocks"] if b["kind"] == "paragraph" and b.get("is_toc")]
        assert len(toc_paras) >= 1
        tbls = [b for b in m2["blocks"] if b["kind"] == "table"]
        assert len(tbls) == 1
        assert tbls[0]["banded_rows"] is True
        assert tbls[0]["border_color"].upper() == "#185ABD"
    finally:
        win2.set_dirty(False)
        win2.close()


def test_ppoint_r16_roundrect_adj_margins_double_arrow_slide_jump_and_thumbnail(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    try:
        win._on_command("ppt.new_slide")
        win._cur_idx = 0
        win._refresh_all()

        # Add a roundRect directly to slide 1
        rr = {
            "id": "rr_r16",
            "kind": "roundRect",
            "x_pt": 80.0,
            "y_pt": 80.0,
            "w_pt": 240.0,
            "h_pt": 100.0,
            "text": "Nhảy tới Slide 2",
            "fill_color": "#DBEAFE",
            "stroke_color": "#185ABD",
            "text_color": "#0F172A",
        }
        ln = {
            "id": "ln_r16",
            "kind": "line",
            "x_pt": 80.0,
            "y_pt": 220.0,
            "w_pt": 300.0,
            "h_pt": 12.0,
            "stroke_color": "#C43E1C",
            "stroke_pt": 2.0,
        }
        win._cur_slide()["elements"].extend([rr, ln])
        win._on_el_selected(rr)
        assert win.set_corner_radius_pct(25.0) == 25.0
        assert win.set_text_margins_pt(18.0, 12.0, 18.0, 12.0) == (18.0, 12.0, 18.0, 12.0)
        assert win.set_shape_hyperlink("slide:2") is True

        win._on_el_selected(ln)
        assert win.toggle_line_start_arrow(True) is True
        assert win.toggle_line_end_arrow(True) is True

        out_pptx = tmp_path / "r16_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx) as zf:
            assert "docProps/thumbnail.jpeg" in zf.namelist()
            thumb_bytes = zf.read("docProps/thumbnail.jpeg")
            assert thumb_bytes[:2] == b"\xff\xd8"
            root_rels = zf.read("_rels/.rels").decode("utf-8")
            assert "metadata/thumbnail" in root_rels
            s1rels = zf.read("ppt/slides/_rels/slide1.xml.rels").decode("utf-8")
            assert 'Target="slide2.xml"' in s1rels
            assert 'Target="slide2.xml" TargetMode="External"' not in s1rels
            s1xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert 'action="ppaction://hlinksldjump"' in s1xml
            assert '<a:gd name="adj" fmla="val 25000"/>' in s1xml
            assert 'lIns="228600"' in s1xml
            assert 'tIns="152400"' in s1xml
            assert '<a:headEnd type="triangle"/>' in s1xml
            assert '<a:tailEnd type="triangle"/>' in s1xml

        # Verify SlideShowWindow internal slide jump click navigates directly to Slide 2
        ssw = SlideShowWindow(win._deck, 0)
        ssw.resize(960, 540)
        try:
            tr_r = ssw._slide_target_rect()
            click_pt = QPointF(tr_r.left() + 140.0 * (tr_r.width() / 960.0), tr_r.top() + 120.0 * (tr_r.height() / 540.0))
            ev = QMouseEvent(
                QMouseEvent.Type.MouseButtonPress,
                click_pt,
                click_pt,
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
            ssw.mousePressEvent(ev)
            assert ssw._idx == 1
        finally:
            ssw.close()
    finally:
        win.set_dirty(False)
        win.close()

    win2 = PPointMainWindow()
    try:
        win2.on_load_file(out_pptx)
        assert len(str(win2._deck.get("thumbnail_b64") or "")) > 100
        els = win2._deck["slides"][0]["elements"]
        rr_back = next(e for e in els if e.get("text") == "Nhảy tới Slide 2")
        assert rr_back["kind"] == "roundRect"
        assert abs(float(rr_back["corner_radius_pct"]) - 25.0) < 0.2
        assert abs(float(rr_back["margin_left_pt"]) - 18.0) < 0.2
        assert abs(float(rr_back["margin_top_pt"]) - 12.0) < 0.2
        assert rr_back["hyperlink"] == "slide:2"
        ln_back = next(e for e in els if e.get("kind") == "line")
        assert ln_back["start_arrow"] is True
        assert ln_back["end_arrow"] is True
    finally:
        win2.set_dirty(False)
        win2.close()


def test_publi_r16_table_editor_multicol_color_scheme_and_bleed_crop_svg(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    try:
        win._on_command("pub.add_text")
        tf = win._cur_page()["frames"][-1]
        tf["text"] = "Cột một nội dung dài\nCột hai phân bổ đều"
        win._on_frame_selected(tf)
        assert win.set_frame_text_columns(2, 5.0) == (2, 5.0)

        tfr = win.insert_table_frame(2, 2)
        assert win.set_table_frame_rows([["Gói", "Giá"], ["Pro", "99k"]], tfr) is True
        sch = win.apply_color_scheme("corporate_navy")
        assert sch["primary"] == "#185ABD"
        assert win._cur_page()["bg_color"] == "#F8FAFC"

        win._pub_doc["crop_marks"] = True
        win._pub_doc["bleed_mm"] = 3.0
        out_hpub = tmp_path / "r16_pub.hpub"
        win.on_save_file(out_hpub)

        svg_with_marks = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert 'data-crop-marks="true"' in svg_with_marks
        assert "99k" in svg_with_marks
        assert "Cột một" in svg_with_marks

        win._pub_doc["crop_marks"] = False
        svg_no_marks = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert 'data-crop-marks="true"' not in svg_no_marks
    finally:
        win.set_dirty(False)
        win.close()

    win2 = PubliMainWindow()
    try:
        win2.on_load_file(out_hpub)
        frames = win2._cur_page()["frames"]
        tf_b = next(f for f in frames if f.get("kind") == "text")
        assert tf_b["text_columns"] == 2
        assert abs(float(tf_b["text_gutter_mm"]) - 5.0) < 0.05
        tbl_b = next(f for f in frames if f.get("kind") == "table")
        assert tbl_b["table_rows"] == [["Gói", "Giá"], ["Pro", "99k"]]
    finally:
        win2.set_dirty(False)
        win2.close()


def test_axess_r16_visual_query_fk_lookup_constraints_and_documenter_fix(qapp, tmp_path: Path) -> None:
    db_path = tmp_path / "r16_edata.db"
    win = AxessMainWindow(db_path=db_path)
    try:
        win.db.conn.execute("CREATE TABLE KhachR16 (id INTEGER PRIMARY KEY AUTOINCREMENT, ten TEXT NOT NULL)")
        win.db.conn.execute("INSERT INTO KhachR16 (ten) VALUES ('Công ty HMS'), ('Đối tác Beta')")
        win.db.conn.execute(
            "CREATE TABLE DonHangR16 (id INTEGER PRIMARY KEY AUTOINCREMENT, khach_id INTEGER REFERENCES KhachR16(id), tong REAL)"
        )
        win.db.conn.execute("INSERT INTO DonHangR16 (khach_id, tong) VALUES (1, 1500.0), (2, 2400.0)")
        win.db.conn.commit()
        win.db.create_index("DonHangR16", "khach_id")

        # Regression check: generate_schema_documenter must not crash when table has custom indexes
        doc_md = win.db.generate_schema_documenter()
        assert "idx_DonHangR16_khach_id" in doc_md
        assert "DonHangR16.khach_id" in doc_md

        # Column constraints in Design View (NOT NULL + DEFAULT)
        win.db.add_column("DonHangR16", "trang_thai", "TEXT", not_null=True, default_val="ACTIVE")
        cols_meta = {c["name"]: c for c in win.db.table_columns("DonHangR16")}
        assert cols_meta["trang_thai"]["notnull"] == 1
        assert "ACTIVE" in str(cols_meta["trang_thai"]["dflt_value"])

        # Form View FK Lookup ComboBox
        win._cur_table = "DonHangR16"
        win._open_form_view()
        fk_widget = win._form_inputs["khach_id"]
        assert isinstance(fk_widget, QComboBox)
        assert any("Công ty HMS" in fk_widget.itemText(i) for i in range(fk_widget.count()))

        # Visual Query Designer SQL generation & execution
        sql, qcols, qrows = win.run_visual_query(
            "DonHangR16",
            ["id", "khach_id", "trang_thai"],
            where_col="tong",
            where_op=">",
            where_val="1800",
            order_col="id",
            order_desc=True,
            limit=10,
        )
        assert "SELECT" in sql and "WHERE" in sql and "ORDER BY" in sql and "DESC" in sql
        assert qcols == ["id", "khach_id", "trang_thai"]
        assert len(qrows) == 1
        assert qrows[0][1] == 2
        assert qrows[0][2] == "ACTIVE"
    finally:
        win.set_dirty(False)
        win.close()


def test_outlok_r16_bulk_actions_html_message_and_calendar_conflicts(qapp, tmp_path: Path) -> None:
    win = OutlokMainWindow(db_path=tmp_path / "r16_mail.db")
    try:
        m1 = win.store.add_message(
            folder="Inbox",
            subject="HTML Report R16",
            sender="boss@hms.local",
            recipients="team@hms.local",
            body="<html><body><b>Báo cáo Round 16</b></body></html>",
            is_html=True,
            is_read=0,
        )
        m2 = win.store.add_message(
            folder="Inbox",
            subject="Follow-up 1",
            sender="dev@hms.local",
            recipients="team@hms.local",
            body="Ping 1",
            is_read=0,
        )
        m3 = win.store.add_message(
            folder="Inbox",
            subject="Follow-up 2",
            sender="qa@hms.local",
            recipients="team@hms.local",
            body="Ping 2",
            is_read=0,
        )
        # Update HTML draft/message
        win.store.update_message(
            m1,
            folder="Inbox",
            subject="HTML Report R16 Updated",
            sender="boss@hms.local",
            recipients="team@hms.local",
            body="<html><body><i>Đã cập nhật HTML</i></body></html>",
            is_html=True,
        )
        row1 = next(m for m in win.store.list_messages("Inbox") if m["id"] == m1)
        assert row1["is_html"] == 1
        assert "<i>Đã cập nhật HTML</i>" in row1["body"]

        # Multi-select bulk actions
        assert win.bulk_mail_action("mark_read", msg_ids=[m1, m2, m3]) == 3
        assert win.bulk_mail_action("flag", msg_ids=[m2, m3]) == 2
        assert win.bulk_mail_action("move", msg_ids=[m2, m3], target_folder="Archive") == 2
        arch = win.store.list_messages("Archive")
        assert len(arch) == 2
        assert all(m["is_read"] == 1 and m["flagged"] == 1 for m in arch)

        # Calendar conflict detection & upcoming reminder banner
        win.store.add_event("Họp sáng", "20261205T090000", "20261205T100000", "Phòng A", reminder_min=15)
        conflicts = win.store.find_event_conflicts("20261205T093000", "20261205T103000")
        assert len(conflicts) == 1
        assert conflicts[0]["summary"] == "Họp sáng"
        assert win.store.find_event_conflicts("20261205T103000", "20261205T113000") == []
        tomorrow = (datetime.now() + timedelta(days=1)).strftime("%Y%m%d")
        win.store.add_event("Họp sáng", f"{tomorrow}T090000", f"{tomorrow}T100000", "Phòng A", reminder_min=15)
        win._refresh_calendar()
        assert not win.cal_reminder_banner.isHidden()
        assert "Họp sáng" in win.cal_reminder_banner.text()
    finally:
        win.set_dirty(False)
        win.close()


def test_onote_r16_versions_attachments_subpage_collapse_and_section_lock(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        # 1. File Attachment Card + roundtrip extract
        src_att = tmp_path / "tailieu_r16.txt"
        src_att.write_bytes(b"HMS-ENOTE Round 16 binary payload \x00\x01\x02")
        att_blk = win.attach_file_to_page(src_att)
        assert att_blk["attachment_name"] == "tailieu_r16.txt"
        assert att_blk["attachment_size"] == len(src_att.read_bytes())

        # 2. Page Version History snapshot + restore
        snap = win.save_page_version(author="HMS-QA")
        assert snap["title"] == "Trang chào mừng"
        win._cur_page()["title"] = "Tiêu đề đã sửa tạm"
        win._cur_page()["blocks"] = []
        assert win.restore_page_version(0) is True
        assert win._cur_page()["title"] == "Trang chào mừng"
        assert any(b.get("attachment_name") == "tailieu_r16.txt" for b in win._cur_page()["blocks"])

        # 3. Subpage Collapse / Expand
        win._on_command("note.add_subpage")
        win._page_idx = 0
        win._refresh_nav()
        assert win.page_list.count() == 2
        assert win.toggle_subpages_collapsed() is True
        assert win.page_list.count() == 1
        assert "▸(1)" in win.page_list.item(0).text()
        assert win.toggle_subpages_collapsed() is False
        assert win.page_list.count() == 2

        # 4. Section Password Protection
        assert win.set_section_password("hms2026") is True
        assert win.is_section_locked(0) is True
        assert win.canvas.read_only is True
        assert win.unlock_section("wrongpw", sec_idx=0) is False
        assert win.is_section_locked(0) is True

        out_hnote = tmp_path / "r16_note.hnote"
        win.on_save_file(out_hnote)
    finally:
        win.set_dirty(False)
        win.close()

    win2 = ONoteMainWindow()
    try:
        win2.on_load_file(out_hnote)
        assert win2.is_section_locked(0) is True
        assert win2.unlock_section("hms2026", sec_idx=0) is True
        assert win2.is_section_locked(0) is False
        assert len(win2._cur_page().get("versions") or []) == 1
        dest_att = tmp_path / "extracted_r16.txt"
        assert win2.extract_attachment_to("tailieu_r16.txt", dest_att) == dest_att
        assert dest_att.read_bytes() == b"HMS-ENOTE Round 16 binary payload \x00\x01\x02"
        assert win2.remove_section_password("hms2026", sec_idx=0) is True
        assert win2.is_section_locked(0) is False
    finally:
        win2.set_dirty(False)
        win2.close()
