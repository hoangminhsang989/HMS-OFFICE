"""Round 21 REA-driven Office 16 & ISO 32000-1 PAdES PDF parity verification across all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import zipfile

import fitz
import pytest

import hms_office_core
from hms_office.axess.app import AxessMainWindow
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.epdf.app import EPdfMainWindow
from hms_office.epdf.pdf_engine import PdfDocumentEngine
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def _isolated_paths(tmp_path: Path, app_key: str) -> SuiteRuntimePaths:
    return SuiteRuntimePaths(
        app_key=app_key,
        install_dir=tmp_path,
        resource_root=tmp_path,
        data_dir=tmp_path / f"{app_key}_data",
        portable=False,
    )


def test_r21_epdf_pades_byterange_signing_tamper_page_labels_sanitize_and_tables(qapp, tmp_path: Path) -> None:
    # Build a 3-page PDF with a ruled table, metadata, annotation & attachment
    src_pdf = tmp_path / "r21_epdf_src.pdf"
    doc = fitz.open()
    for pno in range(3):
        pg = doc.new_page(width=595, height=842)
        pg.insert_text((56, 68), f"HMS-EPDF Round 21 Page {pno + 1}", fontsize=16.0, fontname="helv")
        if pno == 0:
            # Draw clean 3x3 ruled grid table for PyMuPDF find_tables()
            x_cols = [56, 210, 360, 520]
            y_rows = [110, 142, 174, 206]
            shape = pg.new_shape()
            for y in y_rows:
                shape.draw_line(fitz.Point(x_cols[0], y), fitz.Point(x_cols[-1], y))
            for x in x_cols:
                shape.draw_line(fitz.Point(x, y_rows[0]), fitz.Point(x, y_rows[-1]))
            shape.finish(color=(0.15, 0.25, 0.4), width=1.0)
            shape.commit()
            grid_txt = [
                ["Item", "Qty", "Amount"],
                ["HMS-ESUITE Pro", "10", "5000000"],
                ["HMS-EPDF Addon", "4", "1600000"],
            ]
            for ri, row in enumerate(grid_txt):
                for ci, val in enumerate(row):
                    pg.insert_text((x_cols[ci] + 8, y_rows[ri] + 20), val, fontsize=10.5, fontname="helv")
    doc.set_metadata({"title": "Sensitive Draft", "author": "Secret Author"})
    doc.save(str(src_pdf))
    doc.close()

    # Generate RSA-2048 X.509 PKCS#12 credential
    p12_path = PdfDocumentEngine.generate_self_signed_p12(
        tmp_path / "signer_r21.p12",
        "HMS Chief Engineer",
        "r21-pass",
        org="HMS Engineering",
    )

    win = EPdfMainWindow()
    try:
        assert win.open_path(src_pdf)
        win.add_attachment("secret_note.txt", b"internal note")
        win.engine.add_sticky_note(0, (480, 120), "Reviewer remark")

        # 1. Extract structured tables -> CSV
        tables = win.extract_tables(0)
        assert len(tables) >= 1
        assert tables[0]["row_count"] == 3 and tables[0]["col_count"] == 3
        assert any("HMS-ESUITE Pro" in cell for r in tables[0]["rows"] for cell in r)
        csv_files = win.extract_tables_to_csv(tmp_path / "csv_tables")
        assert len(csv_files) >= 1 and "HMS-ESUITE Pro" in csv_files[0].read_text(encoding="utf-8-sig")

        # 2. Configure PDF ISO 32000-1 /PageLabels (i, ii, A-1)
        rules = win.set_page_labels(
            [
                {"startpage": 0, "style": "r", "firstpagenum": 1},
                {"startpage": 2, "style": "D", "prefix": "A-", "firstpagenum": 1},
            ]
        )
        assert len(rules) == 2
        assert win.engine.get_page_display_label(0) == "i"
        assert win.engine.get_page_display_label(1) == "ii"
        assert win.engine.get_page_display_label(2) == "A-1"

        # 3. Sanitize PDF (strip metadata, attachments, annotations)
        san_pdf = tmp_path / "r21_sanitized.pdf"
        san_res = win.sanitize_pdf(san_pdf, linear=True)
        assert san_pdf.is_file() and san_res["removed_attachments"] == 1 and san_res["removed_annots"] >= 1
        sdoc = fitz.open(str(san_pdf))
        try:
            assert (sdoc.metadata.get("author") or "") == ""
            assert len(sdoc.embfile_names()) == 0
            assert len(list(sdoc[0].annots() or ())) == 0
        finally:
            sdoc.close()

        # 4. Real ISO 32000-1 PAdES /ByteRange + /SubFilter /adbe.pkcs7.detached signing & verification
        signed_pdf = tmp_path / "r21_pades_signed.pdf"
        sign_res = win.sign_pdf_pades(p12_path, "r21-pass", signed_pdf, reason="Board Final Approval")
        assert sign_res["signed"] is True and sign_res["valid"] is True
        assert sign_res["standard"] == "ISO-32000-1/adbe.pkcs7.detached"
        assert len(sign_res["byte_range"]) == 4

        raw_signed = signed_pdf.read_bytes()
        assert b"/Filter /Adobe.PPKLite" in raw_signed
        assert b"/SubFilter /adbe.pkcs7.detached" in raw_signed
        assert b"/ByteRange [" in raw_signed

        # Verify independently AND via PyMuPDF signature widget inspection
        ver = win.verify_pades_byterange(signed_pdf)
        assert ver["signed"] is True and ver["valid"] is True and ver["sig_ok"] is True and ver["digest_ok"] is True
        assert ver["tampered"] is False
        assert ver["signer"] == "HMS Chief Engineer"
        assert "Board Final Approval" in ver["reason"]
        # Also verify verify_pdf_signature auto-dispatches to PAdES ByteRange
        ver2 = win.engine.verify_pdf_signature(signed_pdf)
        assert ver2["valid"] is True and ver2["standard"] == "ISO-32000-1/adbe.pkcs7.detached"

        chk_doc = fitz.open(str(signed_pdf))
        try:
            assert chk_doc.page_count == 3
            p0 = chk_doc[0]
            sig_widgets = [w for w in (p0.widgets() or ()) if w.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE]
            assert len(sig_widgets) == 1
            assert sig_widgets[0].field_name == "HMSSignature1"
        finally:
            chk_doc.close()

        # 5. Flip ONE single byte in the signed body -> verifier MUST reject with tampered=True
        tampered_pdf = tmp_path / "r21_pades_tampered.pdf"
        tampered_buf = bytearray(raw_signed)
        pos = tampered_buf.find(b"HMS-EPDF Round 21")
        if pos < 0:
            pos = 32
        tampered_buf[pos] ^= 0x01
        tampered_pdf.write_bytes(bytes(tampered_buf))
        bad_ver = win.verify_pades_byterange(tampered_pdf)
        assert bad_ver["signed"] is True
        assert bad_ver["valid"] is False
        assert bad_ver["digest_ok"] is False
        assert bad_ver["tampered"] is True
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_werd_omml_equation_at_least_hidden_lang_and_category(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    try:
        win.set_doc_category("Engineering Spec")
        win.editor.setPlainText("Đoạn kiểm thử giãn dòng tối thiểu và văn bản ẩn")
        win.set_at_least_line_spacing_pt(20.0)
        cur = win.editor.textCursor()
        cur.setPosition(0)
        cur.setPosition(14, cur.MoveMode.KeepAnchor)
        win.editor.setTextCursor(cur)
        win.set_run_hidden(True)
        cur.select(cur.SelectionType.BlockUnderCursor)
        win.editor.setTextCursor(cur)
        win.set_run_language("vi-VN")

        cur.movePosition(cur.MoveOperation.End)
        win.editor.setTextCursor(cur)
        eq = win.insert_equation("E = mc^2 + (a+b)/c + sqrt(x_1)")
        assert "mc^2" in eq

        out_docx = tmp_path / "r21_werd.docx"
        win.on_save_file(out_docx)

        with zipfile.ZipFile(out_docx, "r") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            cxml = zf.read("docProps/core.xml").decode("utf-8")
        assert "<m:oMathPara><m:oMath>" in dxml
        assert "<m:sSup>" in dxml and "<m:f>" in dxml and "<m:rad>" in dxml
        assert 'w:line="400" w:lineRule="atLeast"' in dxml
        assert "<w:vanish/>" in dxml
        assert '<w:lang w:val="vi-VN"/>' in dxml
        assert "<cp:category>Engineering Spec</cp:category>" in cxml

        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m = win2.to_document_model()
            assert m["doc_category"] == "Engineering Spec"
            eq_blocks = [b for b in m["blocks"] if b.get("kind") == "paragraph" and b.get("equation_omml")]
            assert len(eq_blocks) == 1 and "c^2" in eq_blocks[0]["equation_omml"]
            p0 = m["blocks"][0]
            assert p0["line_spacing_at_least_twips"] == 400
            assert any(r.get("hidden") for r in p0["runs"])
            assert any(r.get("lang") == "vi-VN" for r in p0["runs"])
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_ppoint_stacked_percent_scatter_kiosk_loop_category_and_process_diagram(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    try:
        win.set_slideshow_loop(True)
        win.set_doc_category("Executive Deck")
        win.insert_chart(
            chart_type="bar_stacked",
            title="Xếp chồng",
            categories=["Q1", "Q2"],
            series=[
                {"name": "Bắc", "values": [40.0, 55.0], "color": "#185ABD"},
                {"name": "Nam", "values": [30.0, 45.0], "color": "#C43E1C"},
            ],
            x_pt=24.0,
            y_pt=80.0,
            w_pt=290.0,
            h_pt=220.0,
            show_data_labels=True,
        )
        win.insert_chart(
            chart_type="bar_percent",
            title="Tỷ trọng 100%",
            categories=["Q1", "Q2"],
            series=[
                {"name": "Online", "values": [60.0, 75.0], "color": "#0F766E"},
                {"name": "Offline", "values": [40.0, 25.0], "color": "#D97706"},
            ],
            x_pt=330.0,
            y_pt=80.0,
            w_pt=290.0,
            h_pt=220.0,
            show_data_labels=True,
        )
        win.insert_chart(
            chart_type="scatter",
            title="Phân tán XY",
            categories=["10", "20", "30", "40"],
            series=[{"name": "Hiệu suất", "values": [12.5, 28.0, 41.5, 63.0], "color": "#7C3AED"}],
            x_pt=636.0,
            y_pt=80.0,
            w_pt=300.0,
            h_pt=220.0,
            show_data_labels=True,
        )
        proc_els = win.insert_process_diagram(
            ["Phân tích REA", "Thiết kế lõi", "Kiểm chứng COM", "Đóng gói"],
            title="Quy trình HMS Vòng 21",
            y_pt=350.0,
            h_pt=105.0,
        )
        assert len(proc_els) == 1 + 4 + 3  # title + 4 cards + 3 arrows

        out_pptx = tmp_path / "r21_ppoint.pptx"
        win.on_save_file(out_pptx)

        with zipfile.ZipFile(out_pptx, "r") as zf:
            ppxml = zf.read("ppt/presProps.xml").decode("utf-8")
            cxml = zf.read("docProps/core.xml").decode("utf-8")
            ch_xmls = [zf.read(n).decode("utf-8") for n in sorted(zf.namelist()) if n.startswith("ppt/charts/chart")]
        assert 'loop="1"' in ppxml
        assert "<cp:category>Executive Deck</cp:category>" in cxml
        assert any('val="stacked"' in x for x in ch_xmls)
        assert any('val="percentStacked"' in x for x in ch_xmls)
        assert any("<c:scatterChart>" in x for x in ch_xmls)

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._deck["slideshow_loop"] is True
            assert win2._deck["doc_category"] == "Executive Deck"
            ctypes = [e["chart"]["chart_type"] for e in win2._deck["slides"][0]["elements"] if e.get("kind") == "chart"]
            assert ctypes == ["bar_stacked", "bar_percent", "scatter"]
        finally:
            win2.set_dirty(False)
            win2.close()
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_publi_cmyk_separations_callout_ribbon_banner_and_page_tokens(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    try:
        win._pub_doc["master_frames"].append(
            {
                "id": "mf_pg",
                "kind": "text",
                "x_mm": 20.0,
                "y_mm": 282.0,
                "w_mm": 170.0,
                "h_mm": 10.0,
                "text": "Trang {{PAGE}} / {{TOTAL_PAGES}}",
                "align": "right",
                "on_master": True,
            }
        )
        co = win.insert_callout_frame("Ưu đãi bản phát hành Vòng 21!")
        rb = win.insert_ribbon_banner("CHỨNG NHẬN CHẤT LƯỢNG HMS")
        assert co["kind"] == "callout" and rb["kind"] == "ribbon_banner"

        cmyk = win.rgb_to_cmyk("#077568")
        assert cmyk[0] > 90.0 and cmyk[3] > 50.0
        sep = win.get_color_separations_report()
        assert sep["swatch_count"] >= 4 and sep["max_tac_pct"] > 0.0

        svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert 'data-callout-frame="true"' in svg
        assert 'data-ribbon-banner="true"' in svg
        assert "Trang 1 / 1" in svg
        png_out = win.export_page_png(tmp_path / "r21_pub.png", dpi=96)
        assert png_out.is_file() and png_out.stat().st_size > 1000
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_axess_fts5_macros_and_verified_backup_snapshot(qapp, tmp_path: Path) -> None:
    win = AxessMainWindow(db_path=tmp_path / "r21_edata.hdb")
    try:
        fts_name = win.enable_fts_search("DonHang", ["SanPham"])
        assert fts_name == "_hms_fts_DonHang"
        # Insert new row after FTS5 enabled -> sync trigger MUST index it automatically
        win.db.conn.execute(
            "INSERT INTO DonHang(MaKH, SanPham, TongTien) VALUES (?, ?, ?)",
            (1, "Bộ công cụ Quantum CAD 2026", 9800000),
        )
        win.db.conn.commit()
        hdrs, rows = win.search_fts("DonHang", "Quantum")
        assert "SanPham" in hdrs and len(rows) == 1 and "Quantum" in str(rows[0][2])

        # SQL Macro persistence + atomic execution
        win.save_macro(
            "BoostPrices",
            [
                "UPDATE DonHang SET TongTien = TongTien + 100000 WHERE SanPham LIKE '%Quantum%'",
                "INSERT INTO KhachHang(TenKH, Email, DienThoai) VALUES ('Khách Macro R21', 'macro@hms.local', '0901234567')",
            ],
        )
        assert any(m["name"] == "BoostPrices" for m in win.list_macros())
        mres = win.run_macro("BoostPrices")
        assert mres["steps_executed"] == 2 and mres["rows_affected"] == 2

        # Verified SHA-256 backup snapshot & tamper rejection
        snap = win.create_backup_snapshot(tmp_path / "backups", label="r21_clean")
        snap_p = Path(snap["path"])
        assert snap_p.is_file() and Path(snap["manifest_path"]).is_file()
        # Mutate DB, then restore from verified snapshot
        win.db.conn.execute("DELETE FROM DonHang")
        win.db.conn.commit()
        assert len(win.db.execute_sql("SELECT * FROM DonHang")[1]) == 0
        win.restore_backup_snapshot(snap_p)
        assert len(win.db.execute_sql("SELECT * FROM DonHang")[1]) == 3

        # Corrupt 1 byte in snapshot -> restore MUST raise ValueError
        corrupt = bytearray(snap_p.read_bytes())
        corrupt[-1] ^= 0xFF
        snap_p.write_bytes(bytes(corrupt))
        with pytest.raises(ValueError, match="SHA-256"):
            win.restore_backup_snapshot(snap_p)
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_outlok_threads_dedup_contacts_and_mail_merge_drafts(qapp, tmp_path: Path) -> None:
    win = OutlokMainWindow(runtime_paths=_isolated_paths(tmp_path, "email"))
    try:
        win.store.add_message(folder="Inbox", subject="Kế hoạch Vòng 21", sender="a@hms.local", recipients="me@hms.local", sent_at="2026-12-05 08:00", body="Bản 1", is_read=1)
        win.store.add_message(folder="Inbox", subject="Re: Kế hoạch Vòng 21", sender="b@hms.local", recipients="me@hms.local", sent_at="2026-12-05 09:30", body="Bản 2", is_read=0)
        win.store.add_message(folder="Inbox", subject="FW: Re: Kế hoạch Vòng 21", sender="c@hms.local", recipients="me@hms.local", sent_at="2026-12-05 10:15", body="Bản 3", is_read=0)
        threads = win.list_conversation_threads("Inbox")
        hit = next((t for t in threads if t["thread_subject"] == "Kế hoạch Vòng 21"), None)
        assert hit is not None and hit["count"] == 3 and hit["unread"] == 2
        assert len(hit["participants"]) == 3

        # Duplicate contact deduplication (preserving non-empty org/phone/title)
        win.store.add_contact("Nguyễn An", "an@hms.local", phone="", org="HMS Tech", title="")
        win.store.add_contact("Nguyen An", "AN@HMS.LOCAL", phone="0909888777", org="", title="Lead Engineer")
        dedup = win.merge_duplicate_contacts()
        assert dedup["merged_groups"] >= 1 and dedup["removed_count"] >= 1
        merged = next(c for c in win.store.list_contacts() if c["email"].lower() == "an@hms.local")
        assert merged["phone"] == "0909888777" and merged["org"] == "HMS Tech" and merged["title"] == "Lead Engineer"

        # Mail Merge personalized Drafts
        win.save_mail_template("InviteR21", "Thư mời {{Name}} — {{Role}}", "Xin chào {{Name}}, vị trí {{Role}}.")
        drafts = win.create_mail_merge_drafts(
            "InviteR21",
            [
                {"email": "lan@hms.local", "Name": "Lan", "Role": "QA"},
                {"email": "minh@hms.local", "Name": "Minh", "Role": "Dev"},
            ],
        )
        assert len(drafts) == 2
        draft_msgs = win.store.list_messages(folder="Drafts")
        assert any("Thư mời Lan — QA" in m["subject"] and m["recipients"] == "lan@hms.local" for m in draft_msgs)
        assert any("Thư mời Minh — Dev" in m["subject"] and m["recipients"] == "minh@hms.local" for m in draft_msgs)
    finally:
        win.set_dirty(False)
        win.close()


def test_r21_onote_inline_math_notebook_replace_meeting_notes_and_toc(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        mtg = win.insert_meeting_notes_page(
            "Họp triển khai Vòng 21",
            "2026-12-05 10:00",
            ["An (Rust)", "Bình (QA)"],
            ["Chốt PAdES PDF", "Kiểm chứng Office 16 COM"],
        )
        assert mtg["title"] == "Họp triển khai Vòng 21"
        # Add inline math calculation block
        mtg["blocks"].append(
            {
                "id": "math1",
                "x": 36.0,
                "y": 380.0,
                "w": 420.0,
                "title": "Tính toán ngân sách",
                "body": "125 * 4.5 + 30 =\nsqrt(144) + 2^3 =\n__import__('os').system('echo bad') =",
                "tag": "",
            }
        )
        evals = win.evaluate_inline_math()
        assert len(evals) == 2  # malicious __import__ line safely ignored!
        assert abs(evals[0]["result"] - 592.5) < 1e-6
        assert abs(evals[1]["result"] - 20.0) < 1e-6
        assert "125 * 4.5 + 30 = 592.5" in mtg["blocks"][-1]["body"]
        assert "sqrt(144) + 2^3 = 20" in mtg["blocks"][-1]["body"]

        # Notebook-wide Find & Replace + Undo verification
        rep = win.find_and_replace_notebook("Vòng 21", "Round 21 Enterprise")
        assert rep["replacements"] >= 1 and rep["pages_touched"] >= 1
        assert "Round 21 Enterprise" in win._cur_page()["title"]
        win.undo_notebook()
        assert "Vòng 21" in win._cur_page()["title"]

        # TOC Markdown outline export
        toc_path = tmp_path / "notebook_toc.md"
        md = win.export_toc_outline_md(toc_path)
        assert toc_path.is_file() and "[[Họp triển khai Vòng 21]]" in md and "`#meeting`" in md
    finally:
        win.set_dirty(False)
        win.close()
