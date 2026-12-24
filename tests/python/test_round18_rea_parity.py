"""Round 18 REA-driven parity & Pro feature test suite across all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
from pathlib import Path
import struct
import wave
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


def _write_sample_wav(dest: Path, duration_sec: float = 2.0, rate: int = 8000) -> Path:
    nframes = int(rate * duration_sec)
    with wave.open(str(dest), "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)
        wf.setframerate(rate)
        wf.writeframes(struct.pack("<" + "h" * nframes, *([0] * nframes)))
    return dest


def test_r18_epdf_acroform_flatten_x509_seal_tamper_bates_crop_summary_diff(qapp, tmp_path: Path) -> None:
    win = EPdfMainWindow()
    try:
        # 1. AcroForm fields + fill + flatten
        win.add_form_field_current((60, 420, 260, 444), "CustomerName", value="Initial", label="Khách hàng")
        win.add_form_field_current((60, 460, 78, 478), "ApprovedBox", field_type="checkbox", value=False)
        fields = win.engine.list_form_fields()
        assert len(fields) == 2
        assert win.fill_form_field("CustomerName", "Công ty HMS Việt Nam")
        assert win.fill_form_field("ApprovedBox", True)
        updated = {f["name"]: f["value"] for f in win.engine.list_form_fields()}
        assert updated["CustomerName"] == "Công ty HMS Việt Nam"
        assert bool(updated["ApprovedBox"]) is True

        flat_pdf = tmp_path / "flattened.pdf"
        win.flatten_to_path(flat_pdf)
        d_flat = fitz.open(str(flat_pdf))
        try:
            assert len(list(d_flat[0].widgets() or ())) == 0
        finally:
            d_flat.close()

        # 2. Bates numbering + Crop page
        win.insert_blank_after_current()
        win.go_to_page(0)
        codes = win.apply_bates("HMS-", 101, 5)
        assert codes == ["HMS-00101", "HMS-00102"]
        assert "HMS-00101" in win.engine.extract_page_text(0)
        assert "HMS-00102" in win.engine.extract_page_text(1)

        w0, h0 = win.engine.get_page_size_mm(0)
        w1, h1 = win.crop_current_page(20, 20, 20, 20)
        assert w1 < w0 - 10.0
        assert h1 < h0 - 10.0

        # 3. Comments summary export (.docx & .txt) matching Foxit CommentsSummary.fpi
        win.engine.add_sticky_note(0, (120, 140), "Ghi chú kiểm duyệt vòng 18", author="QA")
        sum_docx = tmp_path / "comments_summary.docx"
        sum_txt = tmp_path / "comments_summary.txt"
        out_docx, cnt = win.export_comments_summary(sum_docx)
        assert out_docx.is_file() and cnt >= 1
        parsed_sum = json.loads(hms_office_core.word_read_docx_json(str(sum_docx)))
        assert any(b.get("kind") == "table" for b in parsed_sum["blocks"])
        out_txt, cnt2 = win.export_comments_summary(sum_txt)
        assert cnt2 == cnt and "Ghi chú kiểm duyệt vòng 18" in out_txt.read_text(encoding="utf-8")

        # 4. X.509 cryptographic seal & tamper detection
        p12_path = PdfDocumentEngine.generate_self_signed_p12(tmp_path / "signer.p12", "HMS QA Officer", "secret123")
        assert p12_path.is_file()
        signed_pdf = tmp_path / "sealed.pdf"
        info = win.sign_cryptographic_to_path(p12_path, "secret123", signed_pdf, reason="Final Signoff")
        assert info["valid"] is True and info["tampered"] is False
        ver_ok = win.verify_signature(signed_pdf)
        assert ver_ok["signed"] is True and ver_ok["valid"] is True and ver_ok["tampered"] is False
        assert ver_ok["signer"] == "HMS QA Officer"

        # Tamper with the sealed PDF and confirm verify detects tampering!
        tampered_pdf = tmp_path / "sealed_tampered.pdf"
        tdoc = fitz.open(str(signed_pdf))
        try:
            tdoc[0].insert_text((60, 700), "UNAUTHORIZED EDIT", fontsize=12)
            tdoc.save(str(tampered_pdf), deflate=True, garbage=3)
        finally:
            tdoc.close()
        ver_bad = win.verify_signature(tampered_pdf)
        assert ver_bad["signed"] is True
        assert ver_bad["sig_ok"] is True
        assert ver_bad["tampered"] is True
        assert ver_bad["valid"] is False

        # 5. PDF Text Diff comparison
        win.open_path(signed_pdf)
        same_cmp = win.compare_with_pdf(signed_pdf)
        assert same_cmp["identical"] is True
        diff_cmp = win.compare_with_pdf(tampered_pdf)
        assert diff_cmp["identical"] is False
        assert 1 in diff_cmp["changed_pages"]
        assert "UNAUTHORIZED EDIT" in diff_cmp["diff_text"]
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_werd_tooltip_table_height_padding_footnote_fmt_and_summary(qapp, tmp_path: Path) -> None:
    win = WerdMainWindow()
    try:
        win.editor.clear()
        assert win.insert_hyperlink("https://hms.pro.vn", "Cổng HMS", tooltip="Mở cổng HMS chính thức")
        win.set_footnote_num_fmt("lowerRoman")
        win.add_footnote("Chú thích theo số La Mã thường")
        win._comments.append({"id": 1, "author": "QA", "date": "2026-12-05", "text": "Duyệt bảng giá", "block_index": 0})
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Tên")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Giá")
        win.editor.setTextCursor(tbl.cellAt(0, 0).firstCursorPosition())
        assert win.set_table_row_height_and_padding(row_height_twips=560, cell_margin_twips=160)

        out_docx = tmp_path / "r18_word.docx"
        win.on_save_file(out_docx)
        with zipfile.ZipFile(out_docx) as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
            sxml = zf.read("word/settings.xml").decode("utf-8")
            assert 'w:tooltip="Mở cổng HMS chính thức"' in dxml
            assert '<w:trHeight w:val="560" w:hRule="atLeast"/>' in dxml
            assert '<w:top w:w="160" w:type="dxa"/>' in dxml
            assert '<w:numFmt w:val="lowerRoman"/>' in dxml
            assert '<w:numFmt w:val="lowerRoman"/>' in sxml

        # Reload into fresh window and verify full roundtrip
        win2 = WerdMainWindow()
        try:
            win2.on_load_file(out_docx)
            m2 = win2.to_document_model()
            assert m2["footnote_num_fmt"] == "lowerRoman"
            hl_runs = [r for b in m2["blocks"] if b.get("kind") == "paragraph" for r in b.get("runs", []) if r.get("hyperlink")]
            assert hl_runs and hl_runs[0]["hyperlink_tooltip"] == "Mở cổng HMS chính thức"
            tbls = [b for b in m2["blocks"] if b.get("kind") == "table"]
            assert tbls and tbls[0]["row_height_twips"] == 560 and tbls[0]["cell_margin_twips"] == 160
        finally:
            win2.set_dirty(False)
            win2._dirty = False
            win2.close()

        rep_path, total = win.export_comments_summary(tmp_path / "word_summary.md")
        assert total >= 2
        txt = rep_path.read_text(encoding="utf-8")
        assert "Duyệt bảng giá" in txt and "lowerRoman" in txt
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_ppoint_slide_comments_and_transition_dir_roundtrip(qapp, tmp_path: Path) -> None:
    win = PPointMainWindow()
    try:
        win._cur_slide()["transition"] = "wipe"
        assert win.set_slide_transition_dir("r") == "r"
        cm = win.add_slide_comment("Cần bổ sung số liệu Quý 4", author="Sáng HMS", x_pt=140.0, y_pt=95.0)
        assert cm["initials"] == "SH"
        assert len(win.list_slide_comments()) == 1

        out_pptx = tmp_path / "r18_deck.pptx"
        win.on_save_file(out_pptx)
        with zipfile.ZipFile(out_pptx) as zf:
            names = set(zf.namelist())
            assert "ppt/commentAuthors.xml" in names
            assert "ppt/comments/comment1.xml" in names
            assert "docProps/thumbnail.jpeg" in names
            s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
            assert '<p:wipe dir="r"/>' in s1

        win2 = PPointMainWindow()
        try:
            win2.on_load_file(out_pptx)
            assert win2._cur_slide().get("transition") == "wipe"
            assert win2._cur_slide().get("transition_dir") == "r"
            cms = win2.list_slide_comments()
            assert len(cms) == 1 and cms[0]["text"] == "Cần bổ sung số liệu Quý 4"
            assert win2.delete_slide_comment(0) is True
            assert len(win2.list_slide_comments()) == 0
        finally:
            win2.set_dirty(False)
            win2._dirty = False
            win2.close()
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_publi_qr_frame_rust_preflight_and_csv_mail_merge(qapp, tmp_path: Path) -> None:
    win = PubliMainWindow()
    try:
        # Clear starter frames and add template text + QR frame + bad image frame
        win._pub_doc["pages"][0]["frames"] = [
            {
                "id": "hdr1",
                "kind": "text",
                "x_mm": 15.0,
                "y_mm": 15.0,
                "w_mm": 120.0,
                "h_mm": 24.0,
                "text": "Kính gửi {{TenKH}} - Mã {{MaKH}}",
                "font_size_pt": 14.0,
            }
        ]
        qr = win.insert_qr_frame("https://hms.pro.vn/kh/{{MaKH}}", x_mm=150.0, y_mm=15.0, size_mm=36.0)
        assert qr["kind"] == "qrcode"

        # Save & reload .hpub + verify SVG
        hpub = tmp_path / "r18_pub.hpub"
        win.on_save_file(hpub)
        svg = hms_office_core.publi_page_svg(json.dumps(win._pub_doc, ensure_ascii=False), 0)
        assert 'data-qr-frame="true"' in svg

        # Rust preflight detects empty QR + missing image
        win._pub_doc["pages"][0]["frames"].append(
            {"id": "bad_qr", "kind": "qrcode", "x_mm": 15.0, "y_mm": 60.0, "w_mm": 25.0, "h_mm": 25.0, "qr_data": ""}
        )
        issues = win.run_rust_preflight()
        assert any(i["code"] == "EMPTY_QR" for i in issues)

        # Mail merge from CSV
        csv_p = tmp_path / "clients.csv"
        csv_p.write_text("MaKH,TenKH\nKH01,Công ty Alpha\nKH02,Tập đoàn Beta\n", encoding="utf-8")
        outs = win.mail_merge_from_csv(csv_p, tmp_path / "merged_out", fmt="svg")
        assert len(outs) == 2
        assert "Công ty Alpha" in outs[0].read_text(encoding="utf-8")
        assert "Tập đoàn Beta" in outs[1].read_text(encoding="utf-8")
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_axess_explain_plan_find_duplicates_and_find_unmatched(qapp) -> None:
    win = AxessMainWindow()
    try:
        # Insert duplicate customer & customer without orders
        win.db.execute_sql("INSERT INTO KhachHang(TenKH, Email, DienThoai) VALUES ('Công ty HMS', 'dup@hms.local', '0900')")
        win.db.execute_sql("INSERT INTO KhachHang(TenKH, Email, DienThoai) VALUES ('Khách chưa mua', 'none@hms.local', '0999')")

        plan = win.analyze_query_plan("SELECT * FROM DonHang WHERE SanPham = 'Pro'")
        assert len(plan["steps"]) >= 1
        assert "DonHang" in plan["full_table_scans"]
        assert plan["index_hints"]

        d_cols, d_rows = win.run_find_duplicates("KhachHang", ["TenKH"])
        assert "SoLanTrung" in d_cols
        assert any(r[0] == "Công ty HMS" and int(r[1]) >= 2 for r in d_rows)

        u_cols, u_rows = win.run_find_unmatched("KhachHang", "MaKH", "DonHang", "MaKH")
        assert "TenKH" in u_cols
        assert any("Khách chưa mua" in [str(x) for x in r] for r in u_rows)
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_outlok_conversation_grouping_scheduled_send_and_quick_steps(qapp, tmp_path: Path) -> None:
    rt = SuiteRuntimePaths(
        app_key="email",
        install_dir=Path(__file__).resolve().parents[2],
        resource_root=Path(__file__).resolve().parents[2],
        data_dir=tmp_path / "email_data",
        portable=False,
    )
    win = OutlokMainWindow(runtime_paths=rt)
    try:
        assert hms_office_core.outlok_normalize_thread_subject("Re: [EXT] Fwd: Trl: Kế hoạch Q4") == "Kế hoạch Q4"
        m1 = win.store.add_message(folder="Inbox", subject="Kế hoạch Q4", sender="a@hms.local", recipients="me@hms.local", body="Bản 1", is_read=0)
        m2 = win.store.add_message(folder="Inbox", subject="Re: [EXT] Kế hoạch Q4", sender="b@hms.local", recipients="me@hms.local", body="Bản 2", is_read=0)
        assert m1 > 0 and m2 > 0

        win.set_conversation_grouping(False)
        flat_count = win.msg_list.count()
        win.set_conversation_grouping(True)
        grouped_count = win.msg_list.count()
        assert grouped_count == flat_count - 1
        assert any("(2)" in win.msg_list.item(i).text() for i in range(win.msg_list.count()))

        # Scheduled send Outbox -> Sent
        sid = win.schedule_send_message(
            subject="Gửi hẹn giờ R18",
            recipients="boss@hms.local",
            body="Nội dung gửi tự động",
            send_at_iso="2026-12-05 08:00",
        )
        assert len(win.store.list_scheduled_messages()) == 1
        assert win.process_due_scheduled("2026-12-05 07:30") == []
        delivered = win.process_due_scheduled("2026-12-05 08:05")
        assert delivered == [sid]
        assert len(win.store.list_scheduled_messages()) == 0
        assert any(m["id"] == sid for m in win.store.list_messages("Sent"))

        # Quick Steps macro
        win.save_quick_step("DoneArchive", {"mark_read": True, "flag": True, "category": "Dự án", "move_folder": "Archive"})
        applied = win.run_quick_step("DoneArchive", m2)
        assert applied["move_folder"] == "Archive" and applied["category"] == "Dự án"
        arch = [m for m in win.store.list_messages("Archive") if m["id"] == m2]
        assert arch and arch[0]["is_read"] == 1 and arch[0]["flagged"] == 1
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()


def test_r18_onote_audio_note_tag_summary_and_notebook_pdf(qapp, tmp_path: Path) -> None:
    win = ONoteMainWindow()
    try:
        wav_p = _write_sample_wav(tmp_path / "voice_memo.wav", duration_sec=3.0)
        blk = win.attach_audio_note(wav_p, title="Ghi âm cuộc họp")
        assert blk["audio_name"] == "voice_memo.wav"
        assert blk["audio_duration_sec"] == 3
        assert "voice_memo.wav" in win._nb["media"]

        # Persist & reload .hnote
        hnote = tmp_path / "r18_nb.hnote"
        win.on_save_file(hnote)
        parsed = json.loads(hms_office_core.onote_read_hnote_json(str(hnote)))
        all_blks = [b for s in parsed["sections"] for p in s["pages"] for b in p["blocks"]]
        assert any(b.get("audio_name") == "voice_memo.wav" and b.get("audio_duration_sec") == 3 for b in all_blks)

        # Tag Summary Page
        win._cur_page()["blocks"].append(
            {"id": "tg1", "x": 40, "y": 240, "w": 300, "title": "Chốt thiết kế R18", "body": "Hoàn thành kiểm thử", "tag": "todo"}
        )
        win._cur_page()["blocks"].append(
            {"id": "tg2", "x": 40, "y": 360, "w": 300, "title": "Cảnh báo hiệu năng", "body": "Kiểm tra RAM", "tag": "important"}
        )
        hits = win.build_tag_summary()
        assert any(h["tag"] == "todo" and "Chốt thiết kế R18" in h["title"] for h in hits)
        md_files = win.export_markdown_vault(tmp_path / "md_vault")
        assert len(md_files) >= 1
        assert any("voice_memo.wav" in f.read_text(encoding="utf-8") for f in md_files)

        # Export full notebook to multi-page PDF
        win.add_canvas_shape("rect", 10, 10, 120, 60)
        out_pdf = tmp_path / "notebook_full.pdf"
        n_pages = win.export_notebook_pdf(out_pdf)
        assert n_pages >= 1 and out_pdf.is_file() and out_pdf.stat().st_size > 2000
        pdf_doc = fitz.open(str(out_pdf))
        try:
            assert pdf_doc.page_count >= 1
            full_txt = "\n".join(pdf_doc[i].get_text("text") for i in range(pdf_doc.page_count))
            assert "Chốt thiết kế R18" in full_txt
            assert "voice_memo.wav" in full_txt
        finally:
            pdf_doc.close()
    finally:
        win.set_dirty(False)
        win._dirty = False
        win.close()
