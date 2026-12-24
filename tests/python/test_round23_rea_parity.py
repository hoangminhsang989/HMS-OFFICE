"""Round 23 REA-driven Office 16 & Acrobat Pro parity tests across OS Capabilities and all 7 HMS-ESUITE apps."""

from __future__ import annotations

import json
import sys
import zipfile
from pathlib import Path

import fitz
import pytest

from hms_office.axess.app import AxessMainWindow
from hms_office.common.os_integration import (
    _delete_tree_safe,
    register_suite_file_associations,
    unregister_suite_file_associations,
)
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.epdf.app import EPdfMainWindow
from hms_office.onote.app import ONoteMainWindow
from hms_office.outlok.app import OutlokMainWindow
from hms_office.ppoint.app import PPointMainWindow
from hms_office.publi.app import PubliMainWindow
from hms_office.werd.app import WerdMainWindow


def test_r23_os_integration_default_apps_capabilities() -> None:
    if sys.platform != "win32":
        pytest.skip("Windows Registry test")
    import winreg

    prefix = r"Software\HMSEsuiteTestR23Capabilities"
    try:
        reg = register_suite_file_associations(class_prefix=prefix)
        assert reg["apps"] >= 7
        assert reg["capabilities"] >= 7
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{prefix}\\_Software\\RegisteredApplications") as rk:
            edoc_cap, _ = winreg.QueryValueEx(rk, "HMS-EDOC")
            epdf_cap, _ = winreg.QueryValueEx(rk, "HMS-EPDF")
            assert edoc_cap.endswith(r"HMS-EDOC\Capabilities")
            assert epdf_cap.endswith(r"HMS-EPDF\Capabilities")
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"{epdf_cap}\\FileAssociations") as fak:
            pdf_pid, _ = winreg.QueryValueEx(fak, ".pdf")
            assert "PDF" in pdf_pid

        unreg = unregister_suite_file_associations(class_prefix=prefix)
        assert unreg["capabilities"] >= 7
        with pytest.raises(OSError):
            winreg.OpenKey(winreg.HKEY_CURRENT_USER, epdf_cap)
    finally:
        _delete_tree_safe(winreg.HKEY_CURRENT_USER, prefix)


def test_r23_epdf_pdfa2b_blank_pages_reorder_and_visual_diff(qapp, tmp_path: Path) -> None:
    src_a = tmp_path / "doc_a.pdf"
    src_b = tmp_path / "doc_b.pdf"
    d1 = fitz.open()
    p0 = d1.new_page(width=595, height=842)
    p0.insert_text((72, 96), "Page One: Engineering Specification R23", fontsize=14)
    d1.new_page(width=595, height=842)  # Blank page (index 1)
    p2 = d1.new_page(width=595, height=842)
    p2.insert_text((72, 96), "Page Three: Final Signoff", fontsize=14)
    d1.save(str(src_a))
    d1.close()

    d2 = fitz.open()
    q0 = d2.new_page(width=595, height=842)
    q0.insert_text((72, 96), "Page Three: MODIFIED Signoff REV 2", fontsize=14)
    q1 = d2.new_page(width=595, height=842)
    q1.insert_text((72, 96), "Page One: Engineering Specification R23", fontsize=14)
    d2.save(str(src_b))
    d2.close()

    win = EPdfMainWindow()
    try:
        win.open_path(src_a)
        blanks = win.detect_blank_pages()
        assert blanks == [1]
        removed = win.remove_blank_pages()
        assert removed == [1]
        assert win.engine.page_count == 2

        rev = win.reverse_pages()
        assert rev == [1, 0]
        assert "Final Signoff" in win.engine.extract_page_text(0)

        pdfa_out = tmp_path / "archival_a2b.pdf"
        res_a = win.convert_to_pdfa2b(pdfa_out, title="Archival Contract R23")
        assert res_a["pdfa_2b_compliant"] is True
        assert res_a["has_xmp_pdfaid"] is True
        assert res_a["has_output_intent"] is True

        diff_out = tmp_path / "visual_diff.pdf"
        res_d = win.create_visual_diff_pdf(src_b, diff_out, dpi=72)
        assert res_d["compared_pages"] == 2
        assert res_d["changed_pages"] >= 1
        assert res_d["pages"][0]["diff_pixels"] > 0
        assert diff_out.is_file()
    finally:
        win.close()


def test_r23_werd_scale_emboss_imprint_rtl_diag_border_hyphen_tabstop_roundtrip(qapp, tmp_path: Path) -> None:
    docx_p = tmp_path / "werd_r23.docx"
    win = WerdMainWindow()
    try:
        win.editor.setPlainText("Scaled Emboss Paragraph")
        win.set_run_scale_and_relief(scale_pct=125, emboss=True)
        win.set_paragraph_rtl(True)
        win.set_hyphenation_and_tabs(auto_hyphenation=True, hyphenation_zone_twips=420, default_tab_stop_twips=576)
        win._page_setup["columns"] = 2
        win.set_column_spacing(480)
        cur = win.editor.textCursor()
        cur.movePosition(cur.MoveOperation.End)
        cur.insertBlock()
        tbl = cur.insertTable(2, 2)
        tbl.cellAt(0, 0).firstCursorPosition().insertText("Item / Month")
        tbl.cellAt(0, 1).firstCursorPosition().insertText("Upward")
        win.set_table_cell_diagonal_border("tl2br", row=0, col=0)
        win.set_table_cell_diagonal_border("tr2bl", row=0, col=1)
        win.on_save_file(docx_p)
    finally:
        win.close()

    win2 = WerdMainWindow()
    try:
        win2.on_load_file(docx_p)
        model = win2.to_document_model()
        assert model["auto_hyphenation"] is True
        assert model["hyphenation_zone_twips"] == 420
        assert model["default_tab_stop_twips"] == 576
        assert model["page_setup"]["column_space_twips"] == 480
        p0 = next(b for b in model["blocks"] if b["kind"] == "paragraph" and any("Scaled" in r["text"] for r in b["runs"]))
        assert p0["rtl"] is True
        assert p0["runs"][0]["scale_pct"] == 125
        assert p0["runs"][0]["emboss"] is True
        t0 = next(b for b in model["blocks"] if b["kind"] == "table")
        assert t0["rows"][0][0]["diagonal_border"] == "tl2br"
        assert t0["rows"][0][1]["diagonal_border"] == "tr2bl"
    finally:
        win2.close()


def test_r23_ppoint_area_stacked_line_markers_axis_titles_soft_edge_reflection_custom_shows(qapp, tmp_path: Path) -> None:
    pptx_p = tmp_path / "eshow_r23.pptx"
    win = PPointMainWindow()
    try:
        win._on_command("ppt.new_slide")
        win._cur_idx = 0
        win._refresh_all()
        el = win._deck["slides"][0]["elements"][0]
        el["fill_color"] = "#185ABD"
        el["text_color"] = "#FFFFFF"
        win._selected_el = el
        eff = win.set_element_soft_edge_and_reflection(soft_edge_pt=5.0, reflection=True)
        assert eff["soft_edge_pt"] == 5.0 and eff["reflection"] is True

        win.insert_chart(
            chart_type="area_stacked",
            title="Stacked Revenue",
            categories=["Q1", "Q2", "Q3"],
            series=[
                {"name": "Core", "values": [20.0, 32.0, 45.0], "color": "#185ABD"},
                {"name": "Cloud", "values": [12.0, 24.0, 38.0], "color": "#107C41"},
            ],
            cat_axis_title="Quarters",
            val_axis_title="USD (M)",
            x_pt=40.0,
            y_pt=170.0,
            w_pt=420.0,
            h_pt=280.0,
        )
        win.insert_chart(
            chart_type="line_markers",
            title="Quality Index",
            categories=["M1", "M2", "M3"],
            series=[{"name": "NPS", "values": [72.0, 81.0, 89.0], "color": "#C43E1C"}],
            show_data_labels=True,
            cat_axis_title="Month",
            val_axis_title="Index",
            x_pt=490.0,
            y_pt=170.0,
            w_pt=420.0,
            h_pt=280.0,
        )
        win.set_show_without_animation(True)
        cs = win.define_custom_show("Executive Summary", [0, 1])
        assert cs["name"] == "Executive Summary"
        assert win.record_slide_timing(6.5, slide_idx=0) == 6500
        win.on_save_file(pptx_p)
    finally:
        win.close()

    win2 = PPointMainWindow()
    try:
        win2.on_load_file(pptx_p)
        assert win2._deck["show_without_animation"] is True
        shows = win2.list_custom_shows()
        assert len(shows) == 1 and shows[0]["name"] == "Executive Summary" and shows[0]["slide_indices"] == [0, 1]
        s0 = win2._deck["slides"][0]
        assert s0["advance_after_ms"] == 6500
        assert any(bool(e.get("reflection")) and abs(float(e.get("soft_edge_pt", 0)) - 5.0) < 0.2 for e in s0["elements"])
        charts = [e["chart"] for e in s0["elements"] if e.get("kind") == "chart"]
        assert {c["chart_type"] for c in charts} == {"area_stacked", "line_markers"}
        assert any(c["cat_axis_title"] == "Quarters" and c["val_axis_title"] == "USD (M)" for c in charts)
        assert any(c["cat_axis_title"] == "Month" and c["val_axis_title"] == "Index" for c in charts)
    finally:
        win2.close()


def test_r23_publi_slug_area_text_stroke_ink_coverage_and_pack_and_go_zip(qapp, tmp_path: Path) -> None:
    zip_p = tmp_path / "pack_and_go_r23.zip"
    win = PubliMainWindow()
    try:
        assert win.set_slug_area(8.0) == 8.0
        win._on_command("pub.add_text")
        fr = win._cur_page()["frames"][-1]
        fr["text"] = "HMS PREPRESS R23"
        fr["fill_color"] = "#00AEEF"
        fr["text_color"] = "#FFFFFF"
        win._selected_frame = fr
        st = win.set_frame_text_stroke("#0F172A", 0.5)
        assert st["text_stroke_color"] == "#0F172A"
        cov = win.audit_ink_coverage()
        assert len(cov) >= 1 and cov[0]["cyan_pct"] > 0.0
        pkg = win.package_for_print_zip(zip_p)
        assert zip_p.is_file()
        with zipfile.ZipFile(zip_p) as zf:
            names = set(zf.namelist())
            assert {"publication.hpub", "print_ready.pdf", "svg/page_01.svg", "prepress_report.json"}.issubset(names)
            svg_txt = zf.read("svg/page_01.svg").decode("utf-8")
            assert 'data-slug-area="true"' in svg_txt
            assert 'paint-order="stroke fill"' in svg_txt
            rep = json.loads(zf.read("prepress_report.json").decode("utf-8"))
            assert rep["slug_mm"] == 8.0
            assert len(rep["ink_coverage"]) >= 1
        assert pkg["page_count"] >= 1
    finally:
        win.close()


def test_r23_axess_crosstab_referential_integrity_and_data_dictionary(qapp, tmp_path: Path) -> None:
    db_p = tmp_path / "axess_r23.hdb"
    win = AxessMainWindow(db_path=db_p)
    try:
        win.db.create_table("Departments", [("id", "INTEGER PRIMARY KEY"), ("name", "TEXT")])
        win.db.create_table("SalesR23", [("id", "INTEGER PRIMARY KEY"), ("region", "TEXT"), ("quarter", "TEXT"), ("amount", "REAL"), ("dept_id", "INTEGER")])
        win.db.add_foreign_key("SalesR23", "dept_id", "Departments", "id")
        win.db.conn.execute("INSERT INTO Departments(id, name) VALUES (1, 'Eng'), (2, 'Sales')")
        win.db.conn.execute(
            "INSERT INTO SalesR23(id, region, quarter, amount, dept_id) VALUES "
            "(1, 'North', 'Q1', 100.0, 1), (2, 'North', 'Q2', 150.0, 1), (3, 'South', 'Q1', 80.0, 2), (4, 'South', 'Q2', 120.0, 2)"
        )
        win.db.conn.commit()

        ct = win.run_crosstab_pivot_report("SalesR23", "region", "quarter", "amount", agg="SUM")
        assert ct["headers"] == ["region", "Q1", "Q2", "Total"]
        row_map = {r[0]: r[1:] for r in ct["rows"]}
        assert row_map["North"] == [100.0, 150.0, 250.0]
        assert row_map["South"] == [80.0, 120.0, 200.0]

        ri_ok = win.audit_referential_integrity()
        assert ri_ok["healthy"] is True and ri_ok["checked_foreign_keys"] >= 1

        # Inject orphan with FK check temporarily off to prove detector catches it
        win.db.conn.execute("PRAGMA foreign_keys = OFF")
        win.db.conn.execute("INSERT INTO SalesR23(id, region, quarter, amount, dept_id) VALUES (5, 'West', 'Q1', 50.0, 999)")
        win.db.conn.commit()
        win.db.conn.execute("PRAGMA foreign_keys = ON")
        ri_bad = win.audit_referential_integrity()
        assert ri_bad["healthy"] is False and ri_bad["violation_count"] >= 1

        md = win.generate_data_dictionary("markdown")
        assert "## Table `SalesR23`" in md and "`Departments.id`" in md
        html_doc = win.generate_data_dictionary("html")
        assert "<h1>Database Data Dictionary" in html_doc and "SalesR23" in html_doc
    finally:
        win.close()


def test_r23_outlok_cleanup_conversation_ics_rrule_valarm_and_recall_scheduled(qapp, tmp_path: Path) -> None:
    rp = SuiteRuntimePaths(
        app_key="email",
        install_dir=tmp_path,
        resource_root=Path(__file__).resolve().parents[2] / "resources",
        data_dir=tmp_path / "outlok_data",
        portable=True,
    )
    win = OutlokMainWindow(runtime_paths=rp)
    try:
        m1 = win.store.add_message(
            folder="Inbox",
            subject="Dự án R23",
            sender="a@hms.vn",
            recipients="team@hms.vn",
            sent_at="2026-12-01T08:00:00",
            body="Xin gửi bản thiết kế sơ bộ V1.",
        )
        m2 = win.store.add_message(
            folder="Inbox",
            subject="Re: Dự án R23",
            sender="b@hms.vn",
            recipients="team@hms.vn",
            sent_at="2026-12-01T09:30:00",
            body="Đã duyệt bản thiết kế.\n> Xin gửi bản thiết kế sơ bộ V1.",
        )
        res_clean = win.cleanup_redundant_messages("Inbox")
        assert m1 in res_clean["cleaned_ids"]
        assert m2 not in res_clean["cleaned_ids"]

        win.store.add_event(
            summary="Sprint Sync R23",
            dtstart="2026-12-07T09:00:00",
            dtend="2026-12-07T09:30:00",
            location="Room A",
            description="Weekly alignment",
            rrule="FREQ=WEEKLY;COUNT=4",
            reminder_min=15,
        )
        ics_p = tmp_path / "cal_r23.ics"
        exp = win.export_calendar_ics(ics_p)
        assert exp["exported_count"] >= 1
        ics_txt = ics_p.read_text(encoding="utf-8")
        assert "RRULE:FREQ=WEEKLY;COUNT=4" in ics_txt
        assert "TRIGGER:-PT15M" in ics_txt

        # Round-trip import into a second isolated mailbox
        rp2 = SuiteRuntimePaths(
            app_key="email",
            install_dir=tmp_path,
            resource_root=Path(__file__).resolve().parents[2] / "resources",
            data_dir=tmp_path / "outlok_data2",
            portable=True,
        )
        win2 = OutlokMainWindow(runtime_paths=rp2)
        try:
            imp_cnt = win2.import_calendar_ics(ics_p)
            assert imp_cnt >= 1
            evs = win2.expand_recurring_events("2026-12-01", "2027-01-10")
            assert [e["dtstart"] for e in evs if e["summary"] == "Sprint Sync R23"] == [
                "2026-12-07T09:00:00",
                "2026-12-14T09:00:00",
                "2026-12-21T09:00:00",
                "2026-12-28T09:00:00",
            ]
        finally:
            win2.close()

        sched_id = win.store.schedule_send_message(
            subject="Báo cáo hẹn giờ",
            sender="me@hms.vn",
            recipients="boss@hms.vn",
            body="Nội dung gửi sau",
            send_at_iso="2026-12-20T08:00:00",
        )
        assert win.recall_scheduled_message(sched_id) is True
        drafts = win.store.list_messages(folder="Drafts")
        assert any(int(m["id"]) == sched_id for m in drafts)
    finally:
        win.close()


def test_r23_onote_section_aes_gcm_lock_unlock_page_versions_and_attachment(qapp, tmp_path: Path) -> None:
    att_file = tmp_path / "spec_r23.txt"
    att_file.write_text("HMS-ENOTE Attachment Spec R23", encoding="utf-8")
    hnote_p = tmp_path / "notebook_r23.hnote"

    win = ONoteMainWindow()
    try:
        pg = win._cur_page()
        pg["title"] = "Secret Architecture Plan"
        blk = win.insert_attachment_block(att_file, title="Tài liệu kỹ thuật R23")
        assert blk["attachment_name"] == "spec_r23.txt"
        assert blk["attachment_bytes"] == len("HMS-ENOTE Attachment Spec R23")

        snap = win.snapshot_page_version("Before Edit")
        assert len(win.list_page_versions()) == 1
        pg["title"] = "Modified Title"
        assert win.restore_page_version(snap["version_id"]) is True
        assert win._cur_page()["title"] == "Secret Architecture Plan"

        assert win.lock_section("TopSecret!2026", sec_idx=0) is True
        assert win.is_section_locked(0) is True
        assert win._cur_page()["title"] != "Secret Architecture Plan"

        win.on_save_file(hnote_p)
    finally:
        win.close()

    win2 = ONoteMainWindow()
    try:
        win2.on_load_file(hnote_p)
        assert win2.is_section_locked(0) is True
        assert win2.unlock_section("WrongPassword", sec_idx=0) is False
        assert win2.is_section_locked(0) is True
        assert win2.unlock_section("TopSecret!2026", sec_idx=0) is True
        assert win2.is_section_locked(0) is False
        assert win2._cur_page()["title"] == "Secret Architecture Plan"
        assert any(b.get("attachment_name") == "spec_r23.txt" for b in win2._cur_page().get("blocks") or [])
    finally:
        win2.close()
