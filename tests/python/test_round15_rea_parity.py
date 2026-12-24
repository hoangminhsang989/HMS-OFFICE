"""Round 15 REA + Microsoft Office 16 COM parity tests across all 6 HMS-ESUITE apps."""
from __future__ import annotations

import json
from pathlib import Path
import zipfile

from PySide6.QtGui import QTextCursor
from PySide6.QtWidgets import QApplication

import hms_office_core as core
from hms_office.common.runtime_paths import SuiteRuntimePaths

REPO_ROOT = Path(__file__).resolve().parents[2]


def _ensure_qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app  # type: ignore[return-value]


def _paths(app_key: str, tmp_path: Path) -> SuiteRuntimePaths:
    data = tmp_path / f"data_{app_key}"
    data.mkdir(parents=True, exist_ok=True)
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=REPO_ROOT,
        resource_root=REPO_ROOT,
        data_dir=data,
        portable=True,
    )


def test_r15_edoc_endnotes_odd_even_pgnum_underline_style_and_table_layout(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.werd.app import WerdMainWindow

    win = WerdMainWindow(_paths("werd", tmp_path))
    try:
        win.editor.setPlainText("Doan chinh kiem thu gach chan doi va chu thich cuoi.")
        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.Start)
        cur.movePosition(QTextCursor.MoveOperation.Right, QTextCursor.MoveMode.KeepAnchor, 10)
        win.editor.setTextCursor(cur)
        assert win.set_underline_style("double") == "double"

        cur.movePosition(QTextCursor.MoveOperation.End)
        win.editor.setTextCursor(cur)
        en = win.add_endnote("Chu thich cuoi tai lieu R15")
        assert en["id"] == 1

        win.header_edit.setText("Dau trang le R15")
        win.footer_edit.setText("Trang {PAGE} / {NUMPAGES}")
        assert win.set_different_odd_even(True, "Dau trang chan R15", "Chan trang chan {PAGE}") is True
        assert win.set_page_number_start(5) == 5

        cur = win.editor.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Cot A")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Cot B")
        win.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        assert win._table_edit_action("table_align_center") is True
        assert win.set_table_col_widths([2880, 4320]) == [2880, 4320]

        out = tmp_path / "r15_edoc.docx"
        win.on_save_file(out)
        assert out.is_file()

        with zipfile.ZipFile(out) as zf:
            names = set(zf.namelist())
            assert {"word/endnotes.xml", "word/header3.xml", "word/footer3.xml"} <= names
            assert "<w:evenAndOddHeaders/>" in zf.read("word/settings.xml").decode("utf-8")
            dxml = zf.read("word/document.xml").decode("utf-8")
            assert '<w:u w:val="double"/>' in dxml
            assert '<w:endnoteReference w:id="1"/>' in dxml
            assert '<w:pgNumType w:start="5"/>' in dxml
            assert '<w:jc w:val="center"/>' in dxml
            assert '<w:gridCol w:w="2880"/>' in dxml

        win2 = WerdMainWindow(_paths("werd2", tmp_path))
        try:
            win2.on_load_file(out)
            m = win2.to_document_model()
            assert m["different_odd_even"] is True
            assert m["even_header_text"] == "Dau trang chan R15"
            assert m["footer_text"] == "Trang {PAGE} / {NUMPAGES}"
            assert m["page_setup"]["page_number_start"] == 5
            assert len(m["endnotes"]) == 1
            assert m["endnotes"][0]["text"] == "Chu thich cuoi tai lieu R15"
            para0 = m["blocks"][0]
            assert any(r.get("underline_style") == "double" for r in para0["runs"])
            tbl_blk = next(b for b in m["blocks"] if b["kind"] == "table")
            assert tbl_blk["align"] == "center"
            assert tbl_blk["col_widths_twips"] == [2880, 4320]
        finally:
            win2.close()
    finally:
        win.close()


def test_r15_eshow_shape_gradient_text_shadow_columns_date_section_and_arrow(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.ppoint.app import PPointMainWindow

    win = PPointMainWindow(_paths("ppoint", tmp_path))
    try:
        sl = win._cur_slide()
        el = sl["elements"][0]
        el["kind"] = "roundRect"
        el["fill_color"] = "#1144AA"
        el["text"] = "Cot mot noi dung\nCot hai bong chu"
        win._selected_el = el
        win._on_el_selected(el)

        assert win.set_element_fill_gradient("#CCEEFF", angle_deg=45.0) == "#CCEEFF"
        assert win.toggle_element_text_shadow(True) is True
        assert win.set_element_text_columns(2) == 2
        assert win.set_slide_section("Mo dau R15") == "Mo dau R15"
        win.set_slide_header_footer(footer_text="HMS-ESHOW R15", show_slide_number=True, date_text="2026-12-04")

        # Add line with end arrowhead
        line_el = {
            "id": "ln_r15",
            "kind": "line",
            "x_pt": 80.0,
            "y_pt": 420.0,
            "w_pt": 280.0,
            "h_pt": 12.0,
            "stroke_color": "#C43E1C",
            "stroke_pt": 2.0,
        }
        sl["elements"].append(line_el)
        win._selected_el = line_el
        assert win.toggle_line_end_arrow(True) is True

        out = tmp_path / "r15_eshow.pptx"
        win.on_save_file(out)
        assert out.is_file()

        # Verify canvas renders cleanly without error
        pm = win.render_print_preview_pixmap()
        assert not pm.isNull()

        back = json.loads(core.ppt_read_pptx_json(str(out)))
        s0 = back["slides"][0]
        assert s0["section_title"] == "Mo dau R15"
        assert s0["date_text"] == "2026-12-04"
        e0 = s0["elements"][0]
        assert e0["fill_gradient_end"].upper() == "#CCEEFF"
        assert e0["text_shadow"] is True
        assert e0["text_columns"] == 2
        ln_back = next(e for e in s0["elements"] if e["kind"] == "line")
        assert ln_back["end_arrow"] is True
    finally:
        win.close()


def test_r15_eprint_drop_cap_grad_angle_table_frame_and_custom_guides(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.publi.app import PubliMainWindow

    win = PubliMainWindow(_paths("publi", tmp_path))
    try:
        win._on_command("pub.add_text")
        fr = win._active_frame_list()[0]
        fr["text"] = "DropCap mở đầu cho bài viết DTP chuyên nghiệp.\nDòng thứ hai."
        fr["align"] = "left"
        fr["fill_color"] = "#E4F4F2"
        win._selected_frame = fr
        assert win.set_frame_drop_cap(3) == 3
        assert win.set_frame_fill_gradient("#BAE6FD", angle_deg=45.0) == "#BAE6FD"
        assert win.set_frame_gradient_angle(135.0) == 135.0
        tbl = win.insert_table_frame(3, 3)
        assert tbl["kind"] == "table" and len(tbl["table_rows"]) == 3
        assert win.add_custom_guide("x", 105.0) == 105.0
        assert win.add_custom_guide("y", 148.5) == 148.5

        out = tmp_path / "r15_eprint.hpub"
        win.on_save_file(out)
        assert out.is_file()

        pm = win.render_print_preview_pixmap()
        assert not pm.isNull()

        back = json.loads(core.publi_read_hpub_json(str(out)))
        assert back["guides_x_mm"] == [105.0]
        assert back["guides_y_mm"] == [148.5]
        f0 = back["pages"][0]["frames"][0]
        assert f0["drop_cap_lines"] == 3
        assert abs(f0["fill_gradient_angle_deg"] - 135.0) < 0.1
        svg = core.publi_page_svg(json.dumps(back), 0)
        assert "ropCap" in svg
        assert "Mục 1.1" in svg
    finally:
        win.close()


def test_r15_edata_selection_filter_crosstab_integrity_and_documenter(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.axess.app import AxessMainWindow

    win = AxessMainWindow(_paths("axess", tmp_path))
    try:
        win._headless_documenter = True
        win._cur_table = "DonHang"
        win._load_table_datasheet("DonHang")

        # Filter by selection (=) and excluding (!=)
        cnt_eq = win.apply_selection_filter("MaKH", "1", exclude=False)
        assert cnt_eq == 1
        cnt_ne = win.apply_selection_filter("MaKH", "1", exclude=True)
        assert cnt_ne == 1
        win.clear_selection_filter()

        # Crosstab pivot
        p_cols, p_rows = win.run_crosstab_query("DonHang", "MaKH", "SanPham", "TongTien", agg="SUM")
        assert p_cols[0] == "MaKH"
        assert len(p_rows) == 2

        # Integrity check & Database Documenter
        integ = win.run_integrity_check()
        assert integ["ok"] is True
        assert integ["fk_violations"] == []
        md = win.open_database_documenter()
        assert "Bảng `KhachHang`" in md
        assert "Bảng `DonHang`" in md
        assert "`DonHang.MaKH` → `KhachHang.MaKH`" in md
    finally:
        win.close()


def test_r15_email_signatures_search_ops_thread_switcher_and_ics_vcf_r15(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.outlok.app import OutlokMainWindow

    win = OutlokMainWindow(_paths("outlok", tmp_path))
    try:
        # Signatures manager
        sid = win.store.save_signature("Công ty", "Trân trọng,\nĐội ngũ HMS R15", is_default=True)
        assert sid > 0
        assert "Đội ngũ HMS R15" in win.store.get_default_signature()

        # Structured Outlook search operators
        m1 = win.store.add_message(
            folder="Inbox",
            subject="Báo giá Dự án Alpha",
            sender="ketoan@partner.vn",
            recipients="ceo@hms.local",
            body="Đính kèm báo giá.",
            importance="High",
            is_read=0,
            flagged=1,
            attachments=["baogia.pdf"],
        )
        win.store.set_message_category(m1, "Tài chính")
        res_ops = win.store.list_messages(
            "Inbox",
            "from:partner.vn subject:Alpha category:Tài has:attachment is:unread is:flagged importance:high",
        )
        assert len(res_ops) == 1 and int(res_ops[0]["id"]) == m1

        # Quick reply auto-includes default signature & conversation thread switcher works
        win._cur_folder = "Inbox"
        win._refresh_mail()
        idx_m1 = next(i for i, m in enumerate(win._cur_msgs) if int(m["id"]) == m1)
        win.msg_list.setCurrentRow(idx_m1)
        rep_id = win.send_quick_reply("Đã duyệt báo giá Alpha!")
        assert rep_id > 0
        rep_row = win.store.conn.execute("SELECT body FROM messages WHERE id=?", (rep_id,)).fetchone()
        assert "Đội ngũ HMS R15" in str(rep_row[0])
        assert not win._rp_thread_btn.isHidden()
        assert win._rp_thread_btn.text() == "💬 2"
        assert win.jump_to_message_id(rep_id) is True
        assert win._cur_msg_id == rep_id

        # ICS recurrence/reminder/status + VCF address/notes/birthday roundtrip
        win.store.add_event(
            "Giao ban R15",
            "20261207T083000",
            "20261207T091500",
            "Phòng họp 1",
            rrule="FREQ=WEEKLY",
            reminder_min=15,
            status="CONFIRMED",
        )
        ics_p = tmp_path / "r15_cal.ics"
        win.store.export_ics_file(ics_p)
        ics_txt = ics_p.read_text(encoding="utf-8")
        assert "RRULE:FREQ=WEEKLY" in ics_txt
        assert "TRIGGER:-PT15M" in ics_txt
        win.store.add_contact(
            "Trần Minh",
            "minh@hms.local",
            "0908000111",
            "HMS",
            "Lead",
            address="45 Nguyễn Huệ, Q1",
            notes="VIP R15",
            birthday="1990-08-20",
        )
        vcf_p = tmp_path / "r15_contacts.vcf"
        win.store.export_vcf_file(vcf_p)
        vcf_txt = vcf_p.read_text(encoding="utf-8")
        assert r"45 Nguyễn Huệ\, Q1" in vcf_txt
        assert "BDAY:1990-08-20" in vcf_txt
        assert "NOTE:VIP R15" in vcf_txt
    finally:
        win.close()


def test_r15_enote_page_color_rule_lines_recycle_bin_and_quick_math(tmp_path: Path) -> None:
    _ensure_qapp()
    from hms_office.onote.app import ONoteMainWindow

    win = ONoteMainWindow(_paths("onote", tmp_path))
    try:
        # Page Color + Rule Lines persisted in .hnote & HTML
        assert win.set_page_bg_color("#FEF9C3") == "#FEF9C3"
        assert win.set_page_rule_lines("college") == "college"

        # Quick Math evaluator (safe AST)
        win._cur_page()["blocks"].append(
            {
                "id": "qm1",
                "x": 40.0,
                "y": 240.0,
                "w": 320.0,
                "title": "Tính toán R15",
                "body": "Chi phí: 25*4=\nCăn bậc 2: sqrt(144)=\nTổng: (120+80)/4=",
                "tag": "star",
            }
        )
        cnt = win.evaluate_page_math()
        assert cnt == 3
        btxt = win._cur_page()["blocks"][-1]["body"]
        assert "25*4=100" in btxt
        assert "sqrt(144)=12" in btxt
        assert "(120+80)/4=50" in btxt

        # Add a second page, soft-delete into Recycle Bin, verify persistence & restore
        win._on_command("note.add_page")
        win._cur_page()["title"] = "Trang tạm R15"
        assert win.delete_current_page() is True
        assert len(win._nb.get("deleted_pages") or []) == 1

        out = tmp_path / "r15_enote.hnote"
        win.on_save_file(out)
        html_out = tmp_path / "r15_enote.html"
        win.export_page_html(html_out)
        assert "#FEF9C3" in html_out.read_text(encoding="utf-8")

        win2 = ONoteMainWindow(_paths("onote2", tmp_path))
        try:
            win2.on_load_file(out)
            p0 = win2._cur_page()
            assert p0["bg_color"] == "#FEF9C3"
            assert p0["rule_lines"] == "college"
            assert len(win2._nb.get("deleted_pages") or []) == 1
            assert win2.restore_deleted_page(0) is True
            assert win2._cur_page()["title"] == "Trang tạm R15"
        finally:
            win2.close()
    finally:
        win.close()
