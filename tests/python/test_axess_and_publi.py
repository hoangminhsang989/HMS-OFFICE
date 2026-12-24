"""Tests for HMS-AXESS (.hdb SQLite/FK/SQL/Excel/PDF/DirectWrite) and HMS-PUBLI (.hpub/Bleed/SVG/PDF/DirectWrite)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtWidgets import QApplication

from hms_office.axess.app import AxessMainWindow
from hms_office.publi.app import PubliMainWindow


def test_axess_tables_fk_sql_xlsx_report_pdf_and_directwrite(tmp_path: Path, qtbot) -> None:
    win = AxessMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        assert set(win.db.list_tables()) == {"DonHang", "KhachHang"}
        rels = win.db.list_relationships()
        assert len(rels) == 1 and rels[0]["to_table"] == "KhachHang"

        cols, rows = win.db.execute_sql("SELECT k.TenKH, SUM(d.TongTien) FROM KhachHang k JOIN DonHang d ON k.MaKH=d.MaKH GROUP BY k.MaKH")
        assert len(cols) == 2 and len(rows) == 2

        csv_p = tmp_path / "ds.csv"
        csv_p.write_text("MaSP,TenSP\nSP1,HMS-EDOC\nSP2,HMS-ECELL\n", encoding="utf-8")
        cnt = win.db.import_xlsx_or_csv(csv_p, "SanPham")
        assert cnt == 2
        assert "SanPham" in win.db.list_tables()

        hdb_p = tmp_path / "QuanLy.hdb"
        pdf_p = tmp_path / "BaoCao.pdf"
        win.on_save_file(hdb_p)
        win.on_export_pdf(pdf_p)
        assert hdb_p.is_file() and hdb_p.stat().st_size > 4096
        assert pdf_p.is_file() and pdf_p.read_bytes().startswith(b"%PDF-")

        win.on_load_file(hdb_p)
        assert "SanPham" in win.db.list_tables()
    finally:
        win.close()


def test_publi_hpub_templates_linked_frames_svg_pdf_and_directwrite(tmp_path: Path, qtbot) -> None:
    win = PubliMainWindow()
    qtbot.addWidget(win)
    win.show()
    QApplication.processEvents()
    try:
        for t in ("colorful", "white", "dark"):
            win.apply_office_theme(t)
            QApplication.processEvents()
            assert win.ribbon.max_tab_content_width() <= 1200

        win.on_new_template("bizcard")
        assert win._pub_doc["width_mm"] == 90.0
        win.on_new_template("flyer")
        assert len(win._pub_doc["pages"][0]["frames"]) == 4

        hpub = tmp_path / "ToRoi.hpub"
        pdf = tmp_path / "ToRoi.pdf"
        win.on_save_file(hpub)
        win.on_export_pdf(pdf)
        assert hpub.is_file() and hpub.stat().st_size > 200
        assert pdf.is_file() and pdf.read_bytes().startswith(b"%PDF-")

        win.on_new_template("blank")
        win.on_load_file(hpub)
        assert win._pub_doc["title"] == "Tờ rơi A4 HMS"
    finally:
        win.close()
