"""HMS-AXESS desktop database UI: Datasheet, Table Design, Relationships, SQL, Forms & Reports."""

from __future__ import annotations

from collections.abc import Callable
import datetime as _dt
import html as _html
from pathlib import Path
from typing import Any

from PySide6.QtCore import QPoint, QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QKeySequence, QPageLayout, QPainter, QPen, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemDelegate,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from hms_office.common.base_window import OfficeAppMainWindow
from hms_office.common.i18n import get_suite_language, tr
from hms_office.common.printing import PrintPages, TablePages
from hms_office.common.ribbon import RibbonCommandDef, RibbonGroupDef, RibbonTabDef
from hms_office.common.runtime_paths import SuiteRuntimePaths
from hms_office.common.safe_files import UserFileError
from hms_office.axess import extras
from hms_office.axess.extras import AxessExtras
from hms_office.axess.db_engine import AxessDatabase, file_stamp, safe_ident

_RAW = Qt.ItemDataRole.UserRole + 1  # the value in the database, where a cell shows it formatted
_GRID_ROWS = 5000  # a table shows this many rows first: every cell is an object of its own


def _shown(value: Any) -> str:
    """A value as grids and reports show it."""
    if value is None:
        return ""
    if isinstance(value, bytes):
        return f"[{len(value):,} byte]"
    if isinstance(value, float) and value.is_integer() and abs(value) >= 1000:
        return f"{int(value):,}"
    if isinstance(value, int) and abs(value) >= 10000:
        return f"{value:,}"
    return str(value)


def _sort_key(value: Any) -> tuple[int, Any]:
    """The order SQLite uses: empty, numbers, text, binary."""
    if value is None:
        return 0, 0
    if isinstance(value, (int, float)):
        return 1, value
    return (3, value) if isinstance(value, bytes) else (2, str(value).casefold())


class _RelationshipsCanvas(QWidget):
    def __init__(self, db_fn, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._db_fn = db_fn
        self._bg_col = QColor("#F8FAFC")
        self._card_col = QColor("#FFFFFF")
        self._fg_col = QColor("#1F1F1F")
        self._accent_col = QColor("#8B1A87")
        self.setMinimumSize(640, 420)

    def set_palette_colors(self, bg_hex: str, card_hex: str, fg_hex: str, accent_hex: str) -> None:
        self._bg_col = QColor(bg_hex)
        self._card_col = QColor(card_hex)
        self._fg_col = QColor(fg_hex)
        self._accent_col = QColor(accent_hex)
        self.update()

    def paintEvent(self, event: object) -> None:
        p = QPainter(self)
        p.fillRect(self.rect(), self._bg_col)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        db: AxessDatabase = self._db_fn()
        tables = db.list_tables()
        rects: dict[str, QRectF] = {}
        for idx, t in enumerate(tables):
            x = 40 + (idx % 3) * 230
            y = 40 + (idx // 3) * 200
            cols = db.table_columns(t)
            h = 34 + len(cols) * 20
            r = QRectF(x, y, 185, h)
            rects[t] = r
            p.fillRect(r, self._card_col)
            p.setPen(QPen(self._accent_col, 1.5))
            p.drawRect(r)
            p.fillRect(QRectF(x, y, 185, 26), self._accent_col)
            p.setPen(QColor("#FFFFFF"))
            p.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
            p.drawText(QRectF(x + 8, y, 170, 26), Qt.AlignmentFlag.AlignVCenter, t)
            p.setPen(self._fg_col)
            p.setFont(QFont("Segoe UI", 8))
            for ci, c in enumerate(cols):
                pk = "🔑 " if c["pk"] else ""
                p.drawText(QRectF(x + 8, y + 30 + ci * 20, 170, 20), Qt.AlignmentFlag.AlignVCenter, f"{pk}{c['name']} ({c['type']})")

        p.setPen(QPen(self._accent_col, 2.0))
        p.setFont(QFont("Segoe UI", 8, QFont.Weight.Bold))
        for rel in db.list_relationships():
            r1 = rects.get(rel["from_table"])
            r2 = rects.get(rel["to_table"])
            if r1 and r2:
                # Orthogonal Access-style 1-to-many elbow connector
                p1 = QPointF(r1.right(), r1.top() + 38.0)
                p2 = QPointF(r2.left(), r2.top() + 38.0)
                if r1.left() > r2.right():
                    p1 = QPointF(r1.left(), r1.top() + 38.0)
                    p2 = QPointF(r2.right(), r2.top() + 38.0)
                mid_x = (p1.x() + p2.x()) * 0.5
                p.drawLine(p1, QPointF(mid_x, p1.y()))
                p.drawLine(QPointF(mid_x, p1.y()), QPointF(mid_x, p2.y()))
                p.drawLine(QPointF(mid_x, p2.y()), p2)
                p.drawText(QPointF(p1.x() + (6 if p2.x() > p1.x() else -16), p1.y() - 5), "∞")
                p.drawText(QPointF(p2.x() + (-14 if p2.x() > p1.x() else 6), p2.y() - 5), "1")
        p.end()


class AxessMainWindow(AxessExtras, OfficeAppMainWindow):
    """HMS-EDATA database designer, SQL runner, Form runner & PDF Report generator."""

    def __init__(self, runtime_paths: SuiteRuntimePaths | None = None, *, db_path: Path | None = None) -> None:
        lang = get_suite_language(runtime_paths)
        tabs, qat = self.build_ribbon_defs(lang)
        super().__init__("edata", tabs, qat_commands=qat, runtime_paths=runtime_paths, support_lan=False)
        # The window works on a copy; the user's file is read when it is opened and written by Save, never in between
        self.db = AxessDatabase(load_from=db_path) if db_path and Path(db_path).is_file() else AxessDatabase()
        self._current_path = Path(db_path) if db_path else None
        self._file_stamp = file_stamp(self._current_path) if self._current_path else None
        self._cur_table = self.db.list_tables()[0] if self.db.list_tables() else ""
        self._cur_table_stats: tuple[str, int, int] | None = None
        self._ds_loading = False
        self._show_totals = False
        self._ds_pk_cols: set[str] = set()
        self._ds_sort_col: str = ""
        self._ds_sort_desc: bool = False
        self._form_rows: list[list[Any]] = []
        self._form_rowids: list[int | None] = []
        self._form_cols: list[str] = []
        self._form_inputs: dict[str, QLineEdit | QComboBox] = {}
        self._form_table = ""
        self._form_before: dict[str, str] = {}
        self._grid_limit = _GRID_ROWS
        self._report_name = ""
        self._closed = False
        self._form_idx = 0

        self._build_workspace()
        self._install_axess_shortcuts()
        self.ribbon.command_triggered.connect(self._on_command)
        self.ribbon.command_toggled.connect(self._on_toggled)
        self._saved_mark = self.db.change_mark()
        self._refresh_objects()
        self._refresh_title()

    def build_ribbon_defs(self, lang: str) -> tuple[tuple[RibbonTabDef, ...], tuple[RibbonCommandDef, ...]]:
        tabs = (
            RibbonTabDef(
                "home",
                tr("Trang chủ", "Home", "홈", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Chế độ xem", "Views", "보기", lang=lang),
                        (
                            RibbonCommandDef("ax.datasheet", tr("Xem Bảng", "Datasheet", "데이터시트", lang=lang), "db_table", large=True),
                            RibbonCommandDef("ax.design", tr("Thiết kế", "Design View", "디자인 보기", lang=lang), "design_layout", large=True),
                            RibbonCommandDef("ax.form", tr("Biểu mẫu", "Form View", "폼 보기", lang=lang), "db_form", large=True),
                            RibbonCommandDef("ax.report", tr("Báo cáo", "Report", "보고서", lang=lang), "db_report", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Sắp xếp & Lọc", "Sort & Filter", "정렬 및 필터", lang=lang),
                        (
                            RibbonCommandDef("ax.sort_asc", tr("Tăng dần", "Ascending", "오름차순", lang=lang), "sort_az", tooltip=tr("Xếp theo cột đang chọn", "Sorts by the selected column", "선택한 열 기준 정렬", lang=lang)),
                            RibbonCommandDef("ax.sort_desc", tr("Giảm dần", "Descending", "내림차순", lang=lang), "sort_za", tooltip=tr("Xếp theo cột đang chọn", "Sorts by the selected column", "선택한 열 기준 정렬", lang=lang)),
                            RibbonCommandDef("ax.clear_filter", tr("Bỏ lọc", "Clear Filter", "필터 해제", lang=lang), "filter_clear"),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Bản ghi", "Records", "레코드", lang=lang),
                        (
                            RibbonCommandDef("ax.add_row", tr("Thêm dòng", "New Row", "행 추가", lang=lang), "add_row", large=True),
                            RibbonCommandDef("ax.dup_row", tr("Nhân bản dòng", "Duplicate Row", "행 복제", lang=lang), "duplicate_row"),
                            RibbonCommandDef("ax.refresh", tr("Làm mới", "Refresh", "새로 고침", lang=lang), "sync_mail"),
                            RibbonCommandDef("ax.totals", tr("Tổng cộng", "Totals", "합계", lang=lang), "totals_sigma", checkable=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Tìm", "Find", "찾기", lang=lang),
                        (
                            RibbonCommandDef("ax.find_replace", tr("Tìm & Thay", "Find & Replace", "찾기 및 바꾸기", lang=lang), "replace", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Truy vấn", "Query", "쿼리", lang=lang),
                        (
                            RibbonCommandDef("ax.sql", tr("Truy vấn SQL", "SQL Query", "SQL 쿼리", lang=lang), "db_query"),
                            RibbonCommandDef("ax.run_sql", tr("Chạy SQL", "Run SQL", "SQL 실행", lang=lang), "run_sql"),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "create",
                tr("Tạo", "Create", "만들기", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Bảng", "Tables", "테이블", lang=lang),
                        (
                            RibbonCommandDef("ax.new_table", tr("Bảng mới", "New Table", "새 테이블", lang=lang), "new_table", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Truy vấn", "Queries", "쿼리", lang=lang),
                        (
                            RibbonCommandDef("ax.sql", tr("Truy vấn SQL", "SQL Query", "SQL 쿼리", lang=lang), "db_query", large=True),
                            RibbonCommandDef("ax.crosstab", tr("Truy vấn chéo", "Crosstab", "크로스탭", lang=lang), "pivot", large=True),
                        ),
                    ),
                    extras.wizard_group(lang),
                    RibbonGroupDef(
                        tr("Biểu mẫu & Báo cáo", "Forms & Reports", "폼 및 보고서", lang=lang),
                        (
                            RibbonCommandDef("ax.form", tr("Biểu mẫu", "Form View", "폼 보기", lang=lang), "db_form", large=True),
                            RibbonCommandDef("ax.report", tr("Báo cáo", "Report", "보고서", lang=lang), "db_report", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "external",
                tr("Dữ liệu ngoài", "External Data", "외부 데이터", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Nhập", "Import", "가져오기", lang=lang),
                        (
                            RibbonCommandDef("ax.import_xlsx", tr("Nhập Excel/CSV", "Import Excel/CSV", "가져오기", lang=lang), "import_table", large=True),
                            RibbonCommandDef("ax.import_json", tr("Nhập JSON", "Import JSON", "JSON 가져오기", lang=lang), "file_json", large=True),
                            RibbonCommandDef("ax.import_sql", tr("Nhập SQL", "Import SQL", "SQL 가져오기", lang=lang), "file_sql", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("Xuất", "Export", "내보내기", lang=lang),
                        (
                            RibbonCommandDef("ax.export_xlsx", tr("Xuất Excel", "Export Excel", "Excel 내보내기", lang=lang), "export_table", large=True),
                            RibbonCommandDef("ax.export_csv", tr("Xuất CSV", "Export CSV", "CSV 내보내기", lang=lang), "file_csv", large=True),
                            RibbonCommandDef("ax.export_json", tr("Xuất JSON", "Export JSON", "JSON 내보내기", lang=lang), "file_json", large=True),
                            RibbonCommandDef("ax.export_sql", tr("Xuất SQL", "Export SQL", "SQL 내보내기", lang=lang), "file_sql", large=True),
                            RibbonCommandDef("ax.export_pdf", tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=lang), "export_pdf", large=True),
                        ),
                    ),
                ),
            ),
            RibbonTabDef(
                "tools",
                tr("Công cụ CSDL", "Database Tools", "데이터베이스 도구", lang=lang),
                (
                    RibbonGroupDef(
                        tr("Quan hệ", "Relationships", "관계", lang=lang),
                        (
                            RibbonCommandDef("ax.relations", tr("Quan hệ FK", "Relations", "관계 (FK)", lang=lang), "db_relation", large=True),
                        ),
                    ),
                    extras.rules_group(lang),
                    RibbonGroupDef(
                        tr("Kiểm tra & Bảo trì", "Check & Maintain", "검사 및 유지 관리", lang=lang),
                        (
                            RibbonCommandDef("ax.integrity", tr("Kiểm tra toàn vẹn", "Integrity Check", "무결성 검사", lang=lang), "db_check", large=True),
                            RibbonCommandDef("ax.compact", tr("Nén / Sửa DB", "Compact / Repair", "압축 및 복구", lang=lang), "compact_db", large=True),
                            RibbonCommandDef("ax.documenter", tr("Tài liệu CSDL", "Documenter", "데이터베이스 문서화", lang=lang), "db_documenter", large=True),
                        ),
                    ),
                    RibbonGroupDef(
                        tr("SQL", "SQL", "SQL", lang=lang),
                        (
                            RibbonCommandDef("ax.run_sql", tr("Chạy SQL", "Run SQL", "SQL 실행", lang=lang), "run_sql", large=True),
                        ),
                    ),
                ),
            ),
        )
        qat = (
            RibbonCommandDef("ax.save", tr("Lưu CSDL (.hdb)", "Save DB (.hdb)", "DB 저장 (.hdb)", lang=lang), "save"),
            RibbonCommandDef("ax.run_sql", tr("Chạy SQL", "Run SQL", "SQL 실행", lang=lang), "run_sql"),
            RibbonCommandDef("ax.export_pdf", tr("Xuất PDF", "Export PDF", "PDF 내보내기", lang=lang), "export_pdf"),
        )
        return tabs, qat

    def retranslate_workspace(self, lang: str) -> None:
        self._install_status_views(lang)
        self._nav_title.setText(tr("Tất cả đối tượng Access", "All Access Objects", "모든 Access 개체", lang=lang))
        self._tables_hdr.setText(tr("BẢNG DỮ LIỆU", "TABLES", "테이블", lang=lang))
        self._queries_hdr.setText(tr("TRUY VẤN", "QUERIES", "쿼리", lang=lang))
        self._reports_hdr.setText(tr("BÁO CÁO", "REPORTS", "보고서", lang=lang))
        self._add_row_btn.setText(tr("+ Thêm dòng", "+ Add Row", "+ 행 추가", lang=lang))
        if hasattr(self, "_dup_row_btn"):
            self._dup_row_btn.setText(tr("Nhân bản", "Duplicate", "복제", lang=lang))
        if hasattr(self, "_find_rep_btn"):
            self._find_rep_btn.setText(tr("Tìm/Thay", "Find/Repl", "찾기/바꾸기", lang=lang))
        if hasattr(self, "_del_row_btn"):
            self._del_row_btn.setText(tr("Xóa dòng", "Delete Row", "행 삭제", lang=lang))
            self.ds_filter_in.setPlaceholderText(tr("Lọc nhanh bản ghi (Ctrl+F)...", "Quick filter records (Ctrl+F)...", "레코드 빠른 필터 (Ctrl+F)...", lang=lang))
        self._run_sql_btn.setText(tr("▶ Chạy Truy vấn SQL", "▶ Run SQL Query", "▶ SQL 쿼리 실행", lang=lang))
        self._save_query_btn.setText(tr("Lưu thành Query...", "Save Query...", "쿼리 저장...", lang=lang))
        if hasattr(self, "_save_report_btn"):
            self._save_report_btn.setText(tr("Lưu Báo cáo...", "Save Report...", "보고서 저장...", lang=lang))
        if hasattr(self, "sql_tpl_cb"):
            self.sql_tpl_cb.setItemText(0, tr("Mẫu SQL nhanh...", "SQL Templates...", "SQL 템플릿...", lang=lang))
        if hasattr(self, "_export_sql_btn"):
            self._export_sql_btn.setText(tr("Xuất kết quả...", "Export Results...", "결과 내보내기...", lang=lang))
        if hasattr(self, "_add_rel_btn"):
            self._add_rel_btn.setText(tr("+ Tạo quan hệ Khóa ngoại (FK)...", "+ Create Foreign Key Relationship...", "+ 외래 키(FK) 관계 만들기...", lang=lang))
        if hasattr(self, "_del_rel_btn"):
            self._del_rel_btn.setText(tr("- Xóa quan hệ FK...", "- Delete FK Relationship...", "- FK 관계 삭제...", lang=lang))
        self.form_hdr.setText(tr("<b>Biểu mẫu nhập liệu</b>", "<b>Data Entry Form</b>", "<b>데이터 입력 폼</b>", lang=lang))
        self._prev_form_btn.setText(tr("< Trước", "< Prev", "< 이전", lang=lang))
        self._next_form_btn.setText(tr("Tiếp >", "Next >", "다음 >", lang=lang))
        if hasattr(self, "_save_form_btn"):
            self._save_form_btn.setText(tr("Lưu thay đổi", "Save Changes", "변경 저장", lang=lang))
            self._new_form_btn.setText(tr("+ Mới", "+ New", "+ 새로 만들기", lang=lang))
            self._del_form_btn.setText(tr("Xóa bản ghi", "Delete Record", "레코드 삭제", lang=lang))
        if hasattr(self, "_save_form_def_btn"):
            self._save_form_def_btn.setText(tr("Lưu Biểu mẫu...", "Save Form...", "폼 저장...", lang=lang))
        if hasattr(self, "_save_view_btn"):
            self._save_view_btn.setText(tr("Lưu View...", "Save View...", "뷰 저장...", lang=lang))
        if hasattr(self, "_views_hdr"):
            self._views_hdr.setText(tr("SQL VIEWS", "SQL VIEWS", "SQL 뷰", lang=lang))
        if hasattr(self, "_forms_hdr"):
            self._forms_hdr.setText(tr("BIỂU MẪU", "FORMS", "폼", lang=lang))
        if hasattr(self, "form_search_in"):
            self.form_search_in.setPlaceholderText(tr("Tìm nhanh trong biểu mẫu...", "Quick search form records...", "폼 레코드 빠른 검색...", lang=lang))
        if tb := self.ribbon.button("ax.totals"):
            tb.blockSignals(True)
            tb.setChecked(self._show_totals)
            tb.blockSignals(False)
        if hasattr(self, "_rep_print_btn"):
            self._rep_print_btn.setText(tr("Xuất PDF Báo cáo", "Export Report PDF", "보고서 PDF 내보내기", lang=lang))
        if hasattr(self, "_des_add_btn"):
            self._des_add_btn.setText(tr("+ Thêm trường", "+ Add Field", "+ 필드 추가", lang=lang))
            self._des_lbl.setText(tr("Tên cột mới:", "New Field:", "새 필드:", lang=lang))
            if hasattr(self, "_des_ren_btn"):
                self._des_ren_btn.setText(tr("Đổi tên trường...", "Rename Field...", "필드 이름 바꾸기...", lang=lang))
                self._des_del_btn.setText(tr("Xóa trường", "Delete Field", "필드 삭제", lang=lang))
                self._des_idx_btn.setText(tr("Tạo Index", "Create Index", "인덱스 만들기", lang=lang))
            if hasattr(self, "_des_unique_chk"):
                self._des_unique_chk.setText(tr("Duy nhất", "UNIQUE", "고유", lang=lang))
            if hasattr(self, "_des_drop_idx_btn"):
                self._des_drop_idx_btn.setText(tr("Xóa Index...", "Drop Index...", "인덱스 삭제...", lang=lang))
            if self.work_stack.currentIndex() == 5:
                self._open_design_view()
            elif self.work_stack.currentIndex() == 4:
                self._show_report()
        self._update_datasheet_labels()

    def _install_status_views(self, lang: str) -> None:
        cur = self.work_stack.currentIndex() if hasattr(self, "work_stack") else 0
        key = {0: "ds", 1: "sql", 2: "form", 3: "rel", 4: "rep", 5: "design"}.get(cur, "ds")
        self.set_status_view_buttons(
            (
                ("ds", "db_table", tr("Chế độ Bảng", "Datasheet View", "데이터시트 보기", lang=lang)),
                ("design", "design_layout", tr("Thiết kế Bảng", "Design View", "디자인 보기", lang=lang)),
                ("sql", "db_query", tr("Truy vấn SQL", "SQL View", "SQL 보기", lang=lang)),
                ("form", "db_form", tr("Biểu mẫu", "Form View", "폼 보기", lang=lang)),
                ("rel", "db_relation", tr("Quan hệ", "Relationships", "관계", lang=lang)),
            ),
            key,
            self._on_status_view_pick,
        )

    def _on_status_view_pick(self, key: str) -> None:
        cmd_map = {"ds": "ax.datasheet", "design": "ax.design", "sql": "ax.sql", "form": "ax.form", "rel": "ax.relations"}
        if key in cmd_map:
            self._on_command(cmd_map[key])

    def _update_datasheet_labels(self) -> None:
        if not self._cur_table_stats:
            self.ds_title.setText(tr("Bảng: —", "Table: —", "테이블: —", lang=self._lang))
            self._more_rows_btn.hide()
            return
        table, nrows, ncols = self._cur_table_stats
        self._more_rows_btn.setVisible(nrows > self._grid_limit)
        self._more_rows_btn.setText(
            tr(
                f"Đang hiện {self._grid_limit:,} dòng đầu — hiện tất cả",
                f"Showing the first {self._grid_limit:,} rows — show all",
                f"처음 {self._grid_limit:,}행 표시 중 — 모두 표시",
                lang=self._lang,
            )
        )
        self.ds_title.setText(
            tr(
                f"Bảng: {table} ({nrows} bản ghi)",
                f"Table: {table} ({nrows} records)",
                f"테이블: {table} ({nrows}개 레코드)",
                lang=self._lang,
            )
        )
        self.status_metrics.setText(
            tr(
                f"{table}: {nrows} dòng × {ncols} cột",
                f"{table}: {nrows} rows × {ncols} cols",
                f"{table}: {nrows}행 × {ncols}열",
                lang=self._lang,
            )
        )

    def _build_workspace(self) -> None:
        split = QSplitter(Qt.Orientation.Horizontal, self.content_host)

        # Left Database Objects Navigation Pane (Access style)
        left = QFrame(split)
        left.setFixedWidth(236)
        self._nav_pane = left
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 0, 6)
        ll.setSpacing(4)
        self._nav_title = QLabel(tr("Tất cả đối tượng Access", "All Access Objects", "모든 Access 개체", lang=self._lang), left)
        self._nav_title.setStyleSheet("background: #8B1A87; color: #FFFFFF; font-weight: 600; padding: 6px 10px; border: none;")
        ll.addWidget(self._nav_title)

        inner_nav = QVBoxLayout()
        inner_nav.setContentsMargins(8, 6, 8, 4)
        inner_nav.setSpacing(4)
        self._tables_hdr = QLabel(tr("BẢNG DỮ LIỆU", "TABLES", "테이블", lang=self._lang), left)
        inner_nav.addWidget(self._tables_hdr)
        self.obj_tables = QListWidget(left)
        self.obj_tables.currentTextChanged.connect(self._on_table_pick)
        self.obj_tables.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.obj_tables.customContextMenuRequested.connect(self._show_table_context_menu)
        inner_nav.addWidget(self.obj_tables, 1)
        self._queries_hdr = QLabel(tr("TRUY VẤN", "QUERIES", "쿼리", lang=self._lang), left)
        inner_nav.addWidget(self._queries_hdr)
        self.obj_queries = QListWidget(left)
        self.obj_queries.itemDoubleClicked.connect(self._run_saved_query)
        self.obj_queries.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.obj_queries.customContextMenuRequested.connect(self._show_query_context_menu)
        inner_nav.addWidget(self.obj_queries)
        self._views_hdr = QLabel(tr("SQL VIEWS", "SQL VIEWS", "SQL 뷰", lang=self._lang), left)
        inner_nav.addWidget(self._views_hdr)
        self.obj_views = QListWidget(left)
        self.obj_views.setMaximumHeight(82)
        self.obj_views.itemDoubleClicked.connect(self._open_saved_view)
        self.obj_views.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.obj_views.customContextMenuRequested.connect(self._show_view_context_menu)
        inner_nav.addWidget(self.obj_views)
        self._forms_hdr = QLabel(tr("BIỂU MẪU", "FORMS", "폼", lang=self._lang), left)
        inner_nav.addWidget(self._forms_hdr)
        self.obj_forms = QListWidget(left)
        self.obj_forms.setMaximumHeight(82)
        self.obj_forms.itemDoubleClicked.connect(lambda it: self.open_saved_form(it.text()))
        self.obj_forms.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.obj_forms.customContextMenuRequested.connect(self._show_form_context_menu)
        inner_nav.addWidget(self.obj_forms)
        self._reports_hdr = QLabel(tr("BÁO CÁO", "REPORTS", "보고서", lang=self._lang), left)
        inner_nav.addWidget(self._reports_hdr)
        self.obj_reports = QListWidget(left)
        self.obj_reports.itemDoubleClicked.connect(self._open_saved_report)
        self.obj_reports.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.obj_reports.customContextMenuRequested.connect(self._show_report_context_menu)
        inner_nav.addWidget(self.obj_reports)
        ll.addLayout(inner_nav, 1)

        self.work_stack = QStackedWidget(split)

        # Page 0: Datasheet
        ds_page = QWidget()
        dl = QVBoxLayout(ds_page)
        drow = QHBoxLayout()
        self.ds_title = QLabel(tr("Bảng: —", "Table: —", "테이블: —", lang=self._lang), ds_page)
        self.ds_filter_in = QLineEdit(ds_page)
        self.ds_filter_in.setPlaceholderText(tr("Lọc nhanh bản ghi (Ctrl+F)...", "Quick filter records (Ctrl+F)...", "레코드 빠른 필터 (Ctrl+F)...", lang=self._lang))
        self.ds_filter_in.setMinimumWidth(120)
        self.ds_filter_in.setMaximumWidth(210)
        self.ds_filter_in.textChanged.connect(lambda _t: self._load_table_datasheet(self._cur_table) if self._cur_table else None)
        self._sort_asc_btn = QPushButton("A→Z", ds_page)
        self._sort_asc_btn.setToolTip(tr("Sắp xếp cột đang chọn tăng dần", "Sort active column ascending", "선택 열 오름차순 정렬", lang=self._lang))
        self._sort_asc_btn.clicked.connect(lambda: self.sort_datasheet_column(desc=False))
        self._sort_desc_btn = QPushButton("Z→A", ds_page)
        self._sort_desc_btn.setToolTip(tr("Sắp xếp cột đang chọn giảm dần", "Sort active column descending", "선택 열 내림차순 정렬", lang=self._lang))
        self._sort_desc_btn.clicked.connect(lambda: self.sort_datasheet_column(desc=True))
        self._add_row_btn = QPushButton(tr("+ Thêm dòng", "+ Add Row", "+ 행 추가", lang=self._lang), ds_page)
        self._add_row_btn.setProperty("accent", True)
        self._add_row_btn.clicked.connect(self._add_row_dialog)
        self._dup_row_btn = QPushButton(tr("Nhân bản", "Duplicate", "복제", lang=self._lang), ds_page)
        self._dup_row_btn.clicked.connect(self.duplicate_selected_ds_row)
        self._find_rep_btn = QPushButton(tr("Tìm/Thay", "Find/Repl", "찾기/바꾸기", lang=self._lang), ds_page)
        self._find_rep_btn.setToolTip(tr("Tìm & Thay thế hàng loạt trong bảng (Ctrl+H)", "Bulk Find & Replace in table (Ctrl+H)", "테이블 일괄 찾기/바꾸기 (Ctrl+H)", lang=self._lang))
        self._find_rep_btn.clicked.connect(self._find_replace_table_dialog)
        self._del_row_btn = QPushButton(tr("Xóa dòng", "Delete Row", "행 삭제", lang=self._lang), ds_page)
        self._del_row_btn.clicked.connect(self._delete_selected_ds_row)
        drow.addWidget(self.ds_title, 1)
        drow.addWidget(self.ds_filter_in, 1)
        drow.addWidget(self._sort_asc_btn)
        drow.addWidget(self._sort_desc_btn)
        drow.addWidget(self._add_row_btn)
        drow.addWidget(self._dup_row_btn)
        drow.addWidget(self._find_rep_btn)
        drow.addWidget(self._del_row_btn)
        self.ds_table = QTableWidget(0, 0, ds_page)
        self.ds_table.itemChanged.connect(self._on_ds_cell_edited)
        self.ds_table.currentCellChanged.connect(self._on_ds_current_cell_changed)
        self.ds_table.horizontalHeader().sectionClicked.connect(self._on_ds_header_clicked)
        self.ds_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.ds_table.customContextMenuRequested.connect(self._show_ds_cell_context_menu)
        self._ds_sel_filter: tuple[str, Any, bool] | None = None
        self._more_rows_btn = QPushButton("", ds_page)
        self._more_rows_btn.clicked.connect(self._show_all_rows)
        self._more_rows_btn.hide()
        dl.addLayout(drow)
        dl.addWidget(self.ds_table, 3)
        dl.addWidget(self._more_rows_btn)
        # Access 16 Subdatasheet preview panel (auto-shows related child FK rows for selected parent record)
        self.subds_panel = QFrame(ds_page)
        sub_lay = QVBoxLayout(self.subds_panel)
        sub_lay.setContentsMargins(0, 4, 0, 0)
        sub_lay.setSpacing(3)
        self.subds_hdr = QLabel("", self.subds_panel)
        self.subds_hdr.setFont(QFont("Segoe UI", 9, QFont.Weight.Bold))
        self.subds_table = QTableWidget(0, 0, self.subds_panel)
        self.subds_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.subds_table.setMaximumHeight(160)
        sub_lay.addWidget(self.subds_hdr)
        sub_lay.addWidget(self.subds_table, 1)
        self.subds_panel.setVisible(False)
        dl.addWidget(self.subds_panel, 1)
        self.work_stack.addWidget(ds_page)

        # Page 1: SQL Console
        sql_page = QWidget()
        sl = QVBoxLayout(sql_page)
        self.sql_edit = QPlainTextEdit("SELECT * FROM KhachHang;", sql_page)
        self.sql_edit.setFixedHeight(120)
        sbar = QHBoxLayout()
        self._run_sql_btn = QPushButton(tr("▶ Chạy Truy vấn SQL", "▶ Run SQL Query", "▶ SQL 쿼리 실행", lang=self._lang), sql_page)
        self._run_sql_btn.setProperty("accent", True)
        self._run_sql_btn.clicked.connect(self._exec_sql_box)
        self._save_query_btn = QPushButton(tr("Lưu thành Query...", "Save Query...", "쿼리 저장...", lang=self._lang), sql_page)
        self._save_query_btn.clicked.connect(self._save_query_prompt)
        self._save_view_btn = QPushButton(tr("Lưu View...", "Save View...", "뷰 저장...", lang=self._lang), sql_page)
        self._save_view_btn.clicked.connect(self._save_view_prompt)
        self._save_report_btn = QPushButton(tr("Lưu Báo cáo...", "Save Report...", "보고서 저장...", lang=self._lang), sql_page)
        self._save_report_btn.clicked.connect(self._save_report_prompt)
        self._export_sql_btn = QPushButton(tr("Xuất kết quả...", "Export Results...", "결과 내보내기...", lang=self._lang), sql_page)
        self._export_sql_btn.clicked.connect(self._export_sql_results_dialog)
        self.sql_tpl_cb = QComboBox(sql_page)
        self.sql_tpl_cb.addItem(tr("Mẫu SQL nhanh...", "SQL Templates...", "SQL 템플릿...", lang=self._lang), "")
        self.sql_tpl_cb.addItem("SELECT *", "select")
        self.sql_tpl_cb.addItem("GROUP BY / COUNT", "group")
        self.sql_tpl_cb.addItem("INNER JOIN (FK)", "join")
        self.sql_tpl_cb.addItem("INSERT INTO", "insert")
        self.sql_tpl_cb.addItem("UPDATE SET", "update")
        self.sql_tpl_cb.addItem("WHERE [Param]", "param")
        self.sql_tpl_cb.currentIndexChanged.connect(self._apply_sql_template_choice)
        self._last_sql_cols: list[str] = []
        self._last_sql_rows: list[list[Any]] = []
        sbar.addWidget(self._run_sql_btn)
        sbar.addWidget(self._save_query_btn)
        sbar.addWidget(self._save_view_btn)
        sbar.addWidget(self._save_report_btn)
        sbar.addWidget(self._export_sql_btn)
        sbar.addWidget(self.sql_tpl_cb)
        self._vqd_btn = QPushButton(tr("Thiết kế Truy vấn...", "Visual Query...", "시각적 쿼리...", lang=self._lang), sql_page)
        self._vqd_btn.setToolTip(tr("Access 16 Visual Query Designer — tạo câu truy vấn không cần gõ SQL", "Visual Query Designer (no-code SQL builder)", "노코드 시각적 쿼리 디자이너", lang=self._lang))
        self._vqd_btn.clicked.connect(self._open_visual_query_designer)
        sbar.addWidget(self._vqd_btn)
        sbar.addStretch(1)
        self.sql_result = QTableWidget(0, 0, sql_page)
        self.sql_result.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.sql_result.horizontalHeader().sectionClicked.connect(self._sort_sql_result)
        sl.addWidget(self.sql_edit)
        sl.addLayout(sbar)
        sl.addWidget(self.sql_result, 1)
        self.work_stack.addWidget(sql_page)

        # Page 2: Form Runner (styled Access Card)
        frm_page = QWidget()
        fl_wrap = QVBoxLayout(frm_page)
        fl_wrap.setContentsMargins(16, 14, 16, 14)
        fl_wrap.setSpacing(10)
        fhdr_row = QHBoxLayout()
        self.form_hdr = QLabel(tr("<b>Biểu mẫu nhập liệu</b>", "<b>Data Entry Form</b>", "<b>데이터 입력 폼</b>", lang=self._lang), frm_page)
        self.form_search_in = QLineEdit(frm_page)
        self.form_search_in.setPlaceholderText(tr("Tìm nhanh trong biểu mẫu...", "Quick search form records...", "폼 레코드 빠른 검색...", lang=self._lang))
        self.form_search_in.setFixedWidth(220)
        self.form_search_in.textChanged.connect(self._on_form_search)
        fhdr_row.addWidget(self.form_hdr)
        fhdr_row.addStretch(1)
        fhdr_row.addWidget(self.form_search_in)
        fl_wrap.addLayout(fhdr_row)
        self.form_card = QFrame(frm_page)
        fc_lay = QVBoxLayout(self.form_card)
        fc_lay.setContentsMargins(14, 14, 14, 14)
        self.form_area = QWidget(self.form_card)
        self.form_layout = QFormLayout(self.form_area)
        self.form_layout.setSpacing(8)
        fc_lay.addWidget(self.form_area)
        fl_wrap.addWidget(self.form_card)
        nav = QHBoxLayout()
        self._first_form_btn = QPushButton("|<", frm_page)
        self._first_form_btn.setFixedWidth(34)
        self._first_form_btn.setStyleSheet("QPushButton { padding: 0px; }")
        self._first_form_btn.clicked.connect(lambda: self._jump_form(0))
        self._prev_form_btn = QPushButton(tr("< Trước", "< Prev", "< 이전", lang=self._lang), frm_page)
        self._prev_form_btn.clicked.connect(lambda: self._step_form(-1))
        self._next_form_btn = QPushButton(tr("Tiếp >", "Next >", "다음 >", lang=self._lang), frm_page)
        self._next_form_btn.clicked.connect(lambda: self._step_form(1))
        self._last_form_btn = QPushButton(">|", frm_page)
        self._last_form_btn.setFixedWidth(34)
        self._last_form_btn.setStyleSheet("QPushButton { padding: 0px; }")
        self._last_form_btn.clicked.connect(lambda: self._jump_form(max(0, len(self._form_rows) - 1)))
        self.form_pos_lbl = QLabel("0 / 0", frm_page)
        self._save_form_btn = QPushButton(tr("Lưu thay đổi", "Save Changes", "변경 저장", lang=self._lang), frm_page)
        self._save_form_btn.setProperty("accent", True)
        self._save_form_btn.clicked.connect(self._save_current_form_record)
        self._new_form_btn = QPushButton(tr("+ Mới", "+ New", "+ 새로 만들기", lang=self._lang), frm_page)
        self._new_form_btn.clicked.connect(self._add_row_dialog)
        self._del_form_btn = QPushButton(tr("Xóa bản ghi", "Delete Record", "레코드 삭제", lang=self._lang), frm_page)
        self._del_form_btn.clicked.connect(self._delete_current_form_record)
        self._save_form_def_btn = QPushButton(tr("Lưu Biểu mẫu...", "Save Form...", "폼 저장...", lang=self._lang), frm_page)
        self._save_form_def_btn.clicked.connect(self._save_form_prompt)
        for b in (self._first_form_btn, self._prev_form_btn, self.form_pos_lbl, self._next_form_btn, self._last_form_btn):
            nav.addWidget(b)
        nav.addStretch(1)
        fl_wrap.addLayout(nav)
        edit_row = QHBoxLayout()
        for b in (self._save_form_btn, self._new_form_btn, self._del_form_btn, self._save_form_def_btn):
            edit_row.addWidget(b)
        edit_row.addStretch(1)
        fl_wrap.addLayout(edit_row)
        fl_wrap.addStretch(1)
        self.work_stack.addWidget(frm_page)

        # Page 3: Relationships (with visual FK creator toolbar)
        rel_page = QWidget()
        rel_l = QVBoxLayout(rel_page)
        rel_l.setContentsMargins(0, 0, 0, 0)
        rel_l.setSpacing(0)
        rel_bar = QHBoxLayout()
        rel_bar.setContentsMargins(10, 6, 10, 6)
        self._add_rel_btn = QPushButton(
            tr("+ Tạo quan hệ Khóa ngoại (FK)...", "+ Create Foreign Key Relationship...", "+ 외래 키(FK) 관계 만들기...", lang=self._lang),
            rel_page,
        )
        self._add_rel_btn.setProperty("accent", True)
        self._add_rel_btn.clicked.connect(self._create_relationship_dialog)
        self._del_rel_btn = QPushButton(
            tr("- Xóa quan hệ FK...", "- Delete FK Relationship...", "- FK 관계 삭제...", lang=self._lang),
            rel_page,
        )
        self._del_rel_btn.clicked.connect(self._delete_relationship_dialog)
        rel_bar.addWidget(self._add_rel_btn)
        rel_bar.addWidget(self._del_rel_btn)
        rel_bar.addStretch(1)
        rel_l.addLayout(rel_bar)
        self.rel_canvas = _RelationshipsCanvas(lambda: self.db, rel_page)
        rel_l.addWidget(self.rel_canvas, 1)
        self.work_stack.addWidget(rel_page)

        # Page 4: Report Preview (Styled HTML Report)
        rep_page = QWidget()
        rl_wrap = QVBoxLayout(rep_page)
        rep_bar = QHBoxLayout()
        self._rep_print_btn = QPushButton(tr("Xuất PDF Báo cáo", "Export Report PDF", "보고서 PDF 내보내기", lang=self._lang), rep_page)
        self._rep_print_btn.setProperty("accent", True)
        self._rep_print_btn.clicked.connect(self.export_pdf_dialog)
        rep_bar.addStretch(1)
        rep_bar.addWidget(self._rep_print_btn)
        self.report_view = QTextBrowser(rep_page)
        self.report_view.setReadOnly(True)
        rl_wrap.addLayout(rep_bar)
        rl_wrap.addWidget(self.report_view, 1)
        self.work_stack.addWidget(rep_page)

        # Page 5: Table Design View (Schema + Add Column)
        des_page = QWidget()
        dl_des = QVBoxLayout(des_page)
        self.design_hdr = QLabel(tr("Thiết kế cấu trúc bảng", "Table Design View", "테이블 디자인 보기", lang=self._lang), des_page)
        dl_des.addWidget(self.design_hdr)
        self.design_table = QTableWidget(0, 6, des_page)
        self.design_table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        dl_des.addWidget(self.design_table, 1)
        add_col_bar = QHBoxLayout()
        self._des_lbl = QLabel(tr("Tên cột mới:", "New Field:", "새 필드:", lang=self._lang), des_page)
        self.des_name_in = QLineEdit(des_page)
        self.des_name_in.setPlaceholderText("GhiChuMoi")
        self.des_type_combo = QComboBox(des_page)
        self.des_type_combo.addItems(["TEXT", "INTEGER", "REAL", "NUMERIC", "DATE"])
        self.des_notnull_chk = QCheckBox("NOT NULL", des_page)
        self.des_default_in = QLineEdit(des_page)
        self.des_default_in.setPlaceholderText(tr("Mặc định", "Default", "기본값", lang=self._lang))
        self.des_default_in.setFixedWidth(84)
        self._des_add_btn = QPushButton(tr("+ Thêm trường", "+ Add Field", "+ 필드 추가", lang=self._lang), des_page)
        self._des_add_btn.setProperty("accent", True)
        self._des_add_btn.clicked.connect(self._on_add_design_column)
        self._des_ren_btn = QPushButton(tr("Đổi tên trường...", "Rename Field...", "필드 이름 바꾸기...", lang=self._lang), des_page)
        self._des_ren_btn.clicked.connect(self._on_rename_design_column)
        self._des_del_btn = QPushButton(tr("Xóa trường", "Delete Field", "필드 삭제", lang=self._lang), des_page)
        self._des_del_btn.clicked.connect(self._on_drop_design_column)
        self._des_unique_chk = QCheckBox(tr("Duy nhất", "UNIQUE", "고유", lang=self._lang), des_page)
        self._des_idx_btn = QPushButton(tr("Tạo Index", "Create Index", "인덱스 만들기", lang=self._lang), des_page)
        self._des_idx_btn.clicked.connect(self._on_index_design_column)
        self._des_drop_idx_btn = QPushButton(tr("Xóa Index...", "Drop Index...", "인덱스 삭제...", lang=self._lang), des_page)
        self._des_drop_idx_btn.clicked.connect(self._on_drop_design_index)
        add_col_bar.addWidget(self._des_lbl)
        add_col_bar.addWidget(self.des_name_in, 1)
        add_col_bar.addWidget(self.des_type_combo)
        add_col_bar.addWidget(self.des_notnull_chk)
        add_col_bar.addWidget(self.des_default_in)
        add_col_bar.addWidget(self._des_add_btn)
        add_col_bar.addWidget(self._des_ren_btn)
        add_col_bar.addWidget(self._des_del_btn)
        add_col_bar.addWidget(self._des_unique_chk)
        add_col_bar.addWidget(self._des_idx_btn)
        add_col_bar.addWidget(self._des_drop_idx_btn)
        dl_des.addLayout(add_col_bar)
        self.design_indexes_lbl = QLabel("", des_page)
        self.design_indexes_lbl.setWordWrap(True)
        dl_des.addWidget(self.design_indexes_lbl)
        self.work_stack.addWidget(des_page)

        split.setSizes([230, 970])
        self.content_layout.addWidget(split, 1)
        self._install_status_views(self._lang)
        self._apply_edata_styles()

    def _refresh_objects(self) -> None:
        self.obj_tables.blockSignals(True)
        try:
            self.obj_tables.clear()
            for t in self.db.list_tables():
                self.obj_tables.addItem(t)
            if self._cur_table in self.db.list_tables():
                self.obj_tables.setCurrentRow(self.db.list_tables().index(self._cur_table))
        finally:
            self.obj_tables.blockSignals(False)
        self.obj_queries.clear()
        for q in self.db.list_saved("queries"):
            self.obj_queries.addItem(str(q["name"]))
        if hasattr(self, "obj_views"):
            self.obj_views.clear()
            for vw in self.db.list_views():
                self.obj_views.addItem(vw)
        if hasattr(self, "obj_forms"):
            self.obj_forms.clear()
            for fm in self.db.list_saved("forms"):
                self.obj_forms.addItem(str(fm["name"]))
        self.obj_reports.clear()
        for r in self.db.list_saved("reports"):
            self.obj_reports.addItem(str(r["name"]))
        if self._cur_table:
            self._load_table_datasheet(self._cur_table)
        else:
            self._cur_table_stats = None
            self.ds_table.clear()
            self.ds_table.setRowCount(0)
            self.ds_table.setColumnCount(0)
            self._update_datasheet_labels()
        self.rel_canvas.update()
        self._notice_changes()

    def _notice_changes(self) -> None:
        """Mark the document as changed after anything that changed it, also SQL, imports and macros."""
        if not self._dirty and self.db.change_mark() != self._saved_mark:
            super().set_dirty(True)

    def set_dirty(self, dirty: bool = True) -> None:
        if not dirty:
            self._saved_mark = self.db.change_mark()
        super().set_dirty(dirty)

    def _finish_typing(self) -> bool:
        """Take over what is still being typed in a cell or form. ``False`` if it was refused."""
        for editor in self.ds_table.viewport().findChildren(QLineEdit):
            if editor.isVisible():
                self.ds_table.commitData(editor)
                self.ds_table.closeEditor(editor, QAbstractItemDelegate.EndEditHint.NoHint)
        return self._keep_form_edits()

    def _on_table_pick(self, name: str) -> None:
        if not name:
            return
        if not self._keep_form_edits():
            tables = self.db.list_tables()
            self.obj_tables.blockSignals(True)
            self.obj_tables.setCurrentRow(tables.index(self._form_table) if self._form_table in tables else -1)
            self.obj_tables.blockSignals(False)
            return
        self._cur_table = name
        self._ds_sort_col = ""
        self._ds_sort_desc = False
        self._ds_sel_filter = None
        self._grid_limit = _GRID_ROWS
        self._load_table_datasheet(name)
        # The form and design pages must not go on showing the table before this one
        if self.work_stack.currentIndex() == 2:
            self._form_idx = 0
            self._open_form_view()
        elif self.work_stack.currentIndex() == 5:
            self._open_design_view()

    def _show_all_rows(self) -> None:
        self._grid_limit = max(_GRID_ROWS, self._cur_table_stats[1] if self._cur_table_stats else 0)
        self._load_table_datasheet(self._cur_table)

    def sort_datasheet_column(self, col_name: str = "", *, desc: bool = False) -> None:
        """Sort active Datasheet by ``col_name`` (or currently focused column / first column)."""
        if not self._cur_table:
            return
        if not col_name:
            ci = self.ds_table.currentColumn()
            if ci < 0 and self.ds_table.columnCount() > 0:
                ci = 0
            hdr = self.ds_table.horizontalHeaderItem(ci) if ci >= 0 else None
            col_name = hdr.text() if hdr is not None else ""
        if not col_name:
            return
        self._ds_sort_col = col_name
        self._ds_sort_desc = bool(desc)
        self._load_table_datasheet(self._cur_table)
        arrow = "Z→A" if desc else "A→Z"
        self.status_left.setText(
            tr(f"Đã sắp xếp {self._cur_table}.{col_name} ({arrow})", f"Sorted {self._cur_table}.{col_name} ({arrow})", f"{self._cur_table}.{col_name} 정렬됨 ({arrow})", lang=self._lang)
        )

    def _table_rows(self) -> tuple[list[str], list[int | None], list[list[Any]]]:
        """The current table, filtered and sorted as the user asked."""
        table = self._cur_table
        flt = self.ds_filter_in.text()
        order = {"sort_col": self._ds_sort_col, "sort_desc": self._ds_sort_desc}
        if self._ds_sel_filter is not None and not flt.strip():
            col, val, exclude = self._ds_sel_filter
            if col in {str(c["name"]) for c in self.db.table_columns(table)}:
                return self.db.filter_by_selection(table, col, val, exclude=exclude, **order)
            self._ds_sel_filter = None
        return self.db.select_table_with_rowid(table, flt, **order)

    def _load_table_datasheet(self, table: str) -> None:
        if not table:
            return
        self._cur_table = table
        cols, rowids, rows = self._table_rows()
        self._ds_pk_cols = {
            str(c["name"])
            for c in self.db.table_columns(table)
            if c["pk"] and "INT" in str(c["type"]).upper()
        }
        self._cur_table_stats = (table, len(rows), len(cols))
        self._update_datasheet_labels()
        self._ds_loading = True
        try:
            self._populate_grid(
                self.ds_table,
                cols,
                rows[: self._grid_limit],
                rowids=rowids,
                editable_pk_lock=self._ds_pk_cols,
            )
            if self._ds_sort_col and self._ds_sort_col in cols:
                s_idx = cols.index(self._ds_sort_col)
                order = Qt.SortOrder.DescendingOrder if self._ds_sort_desc else Qt.SortOrder.AscendingOrder
                self.ds_table.horizontalHeader().setSortIndicatorShown(True)
                self.ds_table.horizontalHeader().setSortIndicator(s_idx, order)
            if self._show_totals and cols:
                totals = self.db.table_column_totals(table, shown=(cols, rows))
                r_idx = self.ds_table.rowCount()
                self.ds_table.insertRow(r_idx)
                bg_tot = QColor("#3A2426" if self._palette.is_dark else "#FDF2F2")
                fg_tot = QColor("#FCA5A5" if self._palette.is_dark else "#8E282B")
                for ci, txt in enumerate(totals):
                    it = QTableWidgetItem(txt)
                    it.setFlags(it.flags() & ~Qt.ItemFlag.ItemIsEditable)
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                    it.setBackground(bg_tot)
                    it.setForeground(fg_tot)
                    if ci > 0 and txt:
                        it.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    self.ds_table.setItem(r_idx, ci, it)
        finally:
            self._ds_loading = False

    def _on_toggled(self, cmd_id: str, checked: bool) -> None:
        if cmd_id == "ax.totals":
            self._show_totals = bool(checked)
            if self._cur_table:
                self._load_table_datasheet(self._cur_table)

    def _table_qss(self) -> str:
        pal = self._palette
        alt = "#2F3238" if pal.is_dark else "#FAF9F8"
        grid = pal.control_border
        return (
            f"QHeaderView::section {{ background: {pal.ribbon_body_bg}; color: {pal.text_primary}; font-weight: 600; border: 1px solid {pal.control_border}; padding: 4px 8px; }}"
            f"QTableWidget {{ background: {pal.page_bg}; color: {pal.text_primary}; alternate-background-color: {alt}; gridline-color: {grid}; }}"
        )

    def _apply_edata_styles(self) -> None:
        pal = self._palette
        hdr_col = "#F0ABFC" if pal.is_dark else "#8B1A87"
        nav_bg = pal.ribbon_body_bg if pal.is_dark else "#F8F9FA"
        if hasattr(self, "_nav_pane"):
            self._nav_pane.setStyleSheet(f"QFrame {{ background: {nav_bg}; border-right: 1px solid {pal.control_border}; }}")
            self._tables_hdr.setStyleSheet(f"color: {hdr_col}; font-weight: 700; font-size: 8pt; border: none;")
            self._queries_hdr.setStyleSheet(f"color: {hdr_col}; font-weight: 700; font-size: 8pt; border: none; padding-top: 4px;")
            if hasattr(self, "_views_hdr"):
                self._views_hdr.setStyleSheet(f"color: {hdr_col}; font-weight: 700; font-size: 8pt; border: none; padding-top: 4px;")
            if hasattr(self, "_forms_hdr"):
                self._forms_hdr.setStyleSheet(f"color: {hdr_col}; font-weight: 700; font-size: 8pt; border: none; padding-top: 4px;")
            self._reports_hdr.setStyleSheet(f"color: {hdr_col}; font-weight: 700; font-size: 8pt; border: none; padding-top: 4px;")
            card_bg = "#2B2D31" if pal.is_dark else "#FFFFFF"
            self.form_card.setStyleSheet(f"QFrame {{ background: {card_bg}; border: 1px solid {pal.control_border}; border-radius: 6px; }}")
            tbl_qss = self._table_qss()
            self.ds_table.setStyleSheet(tbl_qss)
            self.sql_result.setStyleSheet(tbl_qss)
            self.design_table.setStyleSheet(tbl_qss)
            self.rel_canvas.set_palette_colors(pal.canvas_bg, card_bg, pal.text_primary, "#D946EF" if pal.is_dark else "#8B1A87")

    def apply_office_theme(self, theme_name: str) -> None:
        super().apply_office_theme(theme_name)
        self._apply_edata_styles()
        if hasattr(self, "work_stack") and self.work_stack.currentIndex() == 4:
            self._show_report()

    def _populate_grid(
        self,
        tbl: QTableWidget,
        cols: list[str],
        rows: list[list[Any]],
        *,
        rowids: list[int] | None = None,
        editable_pk_lock: set[str] | None = None,
    ) -> None:
        """Fill a grid in the order given. Qt does not sort it: it only knows the texts, and 10,000 < 9."""
        if tbl is self.sql_result:
            self._last_sql_cols, self._last_sql_rows = list(cols), [list(r) for r in rows]
        tbl.horizontalHeader().setSortIndicatorShown(False)
        tbl.setAlternatingRowColors(True)
        tbl.setStyleSheet(self._table_qss())
        tbl.clear()
        tbl.setColumnCount(len(cols))
        tbl.setHorizontalHeaderLabels(cols)
        tbl.setRowCount(len(rows))
        for ri, row in enumerate(rows):
            rid = rowids[ri] if rowids and ri < len(rowids) else None
            for ci, val in enumerate(row):
                item = QTableWidgetItem(_shown(val))
                if rid is not None:
                    item.setData(Qt.ItemDataRole.UserRole, rid)
                if rowids is not None:
                    item.setData(_RAW, None if isinstance(val, bytes) else (val,))
                if (
                    (rowids is not None and rid is None)
                    or isinstance(val, bytes)
                    or (editable_pk_lock is not None and ci < len(cols) and cols[ci] in editable_pk_lock)
                ):
                    item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                if isinstance(val, (int, float)):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                tbl.setItem(ri, ci, item)
        tbl.resizeColumnsToContents()
        for ci in range(tbl.columnCount()):
            tbl.setColumnWidth(ci, max(80, min(320, tbl.columnWidth(ci) + 18)))

    def _sort_sql_result(self, col: int) -> None:
        head = self.sql_result.horizontalHeader()
        ascending = Qt.SortOrder.AscendingOrder
        again = head.isSortIndicatorShown() and head.sortIndicatorSection() == col and head.sortIndicatorOrder() == ascending
        rows = sorted(self._last_sql_rows, key=lambda r: _sort_key(r[col]), reverse=again)
        self._populate_grid(self.sql_result, self._last_sql_cols, rows)
        head.setSortIndicator(col, Qt.SortOrder.DescendingOrder if again else ascending)
        head.setSortIndicatorShown(True)

    def _on_ds_current_cell_changed(self, row: int, col: int, _pr: int, _pc: int) -> None:
        if self._ds_loading or not self._cur_table or col < 0:
            return
        hdr = self.ds_table.horizontalHeaderItem(col)
        if hdr is not None:
            self.update_column_quick_stats(hdr.text())
        if row >= 0:
            self.refresh_subdatasheet_for_row(row)

    def refresh_subdatasheet_for_row(self, row: int) -> list[dict[str, Any]]:
        """Populate Access 16 Subdatasheet pane with FK-linked child rows for the selected parent row."""
        if not hasattr(self, "subds_panel") or not self._cur_table or row < 0 or row >= self.ds_table.rowCount():
            return []
        cols_meta = self.db.table_columns(self._cur_table)
        pk_idx = 0
        for ci, c in enumerate(cols_meta):
            if c.get("pk"):
                pk_idx = ci
                break
        it = self.ds_table.item(row, pk_idx)
        if it is None:
            self.subds_panel.setVisible(False)
            return []
        raw_val: Any = (it.data(_RAW) or (it.text(),))[0]
        child_groups = self.db.query_child_records(self._cur_table, raw_val)
        if not child_groups:
            self.subds_panel.setVisible(False)
            return []
        grp = child_groups[0]
        self.subds_hdr.setText(
            tr(
                f"↳ Bảng con liên kết ({grp['child_table']} • {grp['fk_col']} = {raw_val}): {len(grp['rows'])} bản ghi",
                f"↳ Subdatasheet ({grp['child_table']} • {grp['fk_col']} = {raw_val}): {len(grp['rows'])} row(s)",
                f"↳ 하위 데이터시트 ({grp['child_table']} • {grp['fk_col']} = {raw_val}): {len(grp['rows'])}행",
                lang=self._lang,
            )
        )
        self.subds_table.setColumnCount(len(grp["cols"]))
        self.subds_table.setHorizontalHeaderLabels([str(c) for c in grp["cols"]])
        self.subds_table.setRowCount(len(grp["rows"]))
        for ri, rdata in enumerate(grp["rows"]):
            for ci, val in enumerate(rdata):
                self.subds_table.setItem(ri, ci, QTableWidgetItem("" if val is None else str(val)))
        self.subds_table.resizeColumnsToContents()
        self.subds_panel.setVisible(True)
        return child_groups

    def _on_ds_header_clicked(self, col: int) -> None:
        if not self._cur_table or col < 0:
            return
        hdr = self.ds_table.horizontalHeaderItem(col)
        if hdr is None:
            return
        cname = hdr.text()
        if self._ds_sort_col == cname:
            self._ds_sort_desc = not self._ds_sort_desc
        else:
            self._ds_sort_col = cname
            self._ds_sort_desc = False
        self._load_table_datasheet(self._cur_table)
        self.update_column_quick_stats(cname)

    def update_column_quick_stats(self, col_name: str) -> dict[str, Any]:
        """Compute & display live Access-style column quick summary in status bar."""
        if not self._cur_table or not col_name:
            return {}
        flt = self.ds_filter_in.text().strip() if hasattr(self, "ds_filter_in") else ""
        st = self.db.column_quick_stats(self._cur_table, col_name, flt)
        if "sum" in st:
            s_val = int(st["sum"]) if float(st["sum"]).is_integer() else round(float(st["sum"]), 2)
            a_val = int(st["avg"]) if float(st["avg"]).is_integer() else round(float(st["avg"]), 2)
            self.status_left.setText(
                tr(
                    f"Cột {col_name}: Đếm {st['non_null']} | Khác nhau {st['distinct']} | Tổng {s_val:,} | TB {a_val:,}",
                    f"Col {col_name}: Count {st['non_null']} | Distinct {st['distinct']} | Sum {s_val:,} | Avg {a_val:,}",
                    f"{col_name} 열: 개수 {st['non_null']} | 고유 {st['distinct']} | 합계 {s_val:,} | 평균 {a_val:,}",
                    lang=self._lang,
                )
            )
        else:
            self.status_left.setText(
                tr(
                    f"Cột {col_name}: Đếm {st['non_null']} | Giá trị duy nhất {st['distinct']}",
                    f"Col {col_name}: Count {st['non_null']} | Distinct {st['distinct']}",
                    f"{col_name} 열: 개수 {st['non_null']} | 고유값 {st['distinct']}",
                    lang=self._lang,
                )
            )
        return st

    def _on_ds_cell_edited(self, item: QTableWidgetItem) -> None:
        if self._ds_loading or not self._cur_table:
            return
        rid = item.data(Qt.ItemDataRole.UserRole)
        hdr = self.ds_table.horizontalHeaderItem(item.column())
        if not isinstance(rid, int) or hdr is None:
            return
        col_name = hdr.text()
        try:
            self.db.update_cell(self._cur_table, rid, col_name, item.text())
            self.set_dirty(True)
            # Show what was stored: "12,5" is now 12.5, and a trigger may have changed other columns
            self._ds_loading = True
            try:
                for ci, val in enumerate(self.db.fetch_row(self._cur_table, rid).values()):
                    cell = self.ds_table.item(item.row(), ci)
                    cell.setText(_shown(val))
                    cell.setData(_RAW, None if isinstance(val, bytes) else (val,))
            finally:
                self._ds_loading = False
            self.status_left.setText(
                tr(
                    f"Đã cập nhật {self._cur_table}.{col_name}",
                    f"Updated {self._cur_table}.{col_name}",
                    f"{self._cur_table}.{col_name} 업데이트됨",
                    lang=self._lang,
                )
            )
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))
            self._load_table_datasheet(self._cur_table)

    def duplicate_selected_ds_row(self) -> int | None:
        """Duplicate the currently selected datasheet row in SQLite and refresh view."""
        if not self._cur_table:
            return None
        row = self.ds_table.currentRow()
        if row < 0 and self.ds_table.rowCount() > 0:
            row = 0
        if row < 0:
            return None
        it = self.ds_table.item(row, 0)
        rid = it.data(Qt.ItemDataRole.UserRole) if it is not None else None
        if not isinstance(rid, int):
            return None
        try:
            new_rid = self.db.duplicate_row(self._cur_table, rid)
            self._load_table_datasheet(self._cur_table)
            self.set_dirty(True)
            self.status_left.setText(
                tr(f"Đã nhân bản dòng #{rid} → #{new_rid}", f"Duplicated row #{rid} → #{new_rid}", f"행 #{rid} → #{new_rid} 복제됨", lang=self._lang)
            )
            return new_rid
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))
            return None

    def apply_sql_template(self, kind: str) -> str:
        """Generate and populate a starter SQL statement for the active table."""
        tbl = self._cur_table or (self.db.list_tables()[0] if self.db.list_tables() else "KhachHang")
        cols = self.db.table_columns(tbl) if tbl in self.db.list_tables() else []
        col_names = [str(c["name"]) for c in cols]
        non_pk = [str(c["name"]) for c in cols if not c["pk"]]
        first_c = non_pk[0] if non_pk else (col_names[0] if col_names else "id")
        pk_c = next((str(c["name"]) for c in cols if c["pk"]), col_names[0] if col_names else "id")
        if kind == "group":
            sql = f'SELECT "{first_c}", COUNT(*) AS SoLuong FROM "{tbl}" GROUP BY "{first_c}" ORDER BY SoLuong DESC;'
        elif kind == "join":
            rels = self.db.list_relationships()
            if rels:
                r0 = rels[0]
                sql = (
                    f'SELECT a.*, b.*\nFROM "{r0["from_table"]}" a\n'
                    f'INNER JOIN "{r0["to_table"]}" b ON a."{r0["from_col"]}" = b."{r0["to_col"]}";'
                )
            else:
                sql = f'SELECT * FROM "{tbl}" LIMIT 50;'
        elif kind == "insert":
            ins_cols = non_pk or col_names
            c_csv = ", ".join(f'"{c}"' for c in ins_cols)
            v_csv = ", ".join("'...'" for _ in ins_cols)
            sql = f'INSERT INTO "{tbl}" ({c_csv}) VALUES ({v_csv});'
        elif kind == "update":
            sql = f'UPDATE "{tbl}" SET "{first_c}" = \'...\' WHERE "{pk_c}" = 1;'
        elif kind == "param":
            sql = f'SELECT * FROM "{tbl}" WHERE "{first_c}" = [GiaTriCanTim];'
        else:
            sql = f'SELECT * FROM "{tbl}" ORDER BY "{pk_c}" DESC LIMIT 50;'
        self.sql_edit.setPlainText(sql)
        return sql

    def _apply_sql_template_choice(self, idx: int) -> None:
        if idx <= 0:
            return
        kind = str(self.sql_tpl_cb.itemData(idx) or "")
        if kind:
            self.apply_sql_template(kind)
        self.sql_tpl_cb.blockSignals(True)
        self.sql_tpl_cb.setCurrentIndex(0)
        self.sql_tpl_cb.blockSignals(False)

    def _ask(self, text: str) -> bool:
        if not self._is_interactive():
            return True
        yes, no = QMessageBox.StandardButton.Yes, QMessageBox.StandardButton.No
        return QMessageBox.question(self, "HMS-EDATA", text, yes | no, no) == yes

    def _ask_delete_row(self, table: str, rowid: int) -> bool:
        linked = self.db.count_linked_rows(table, rowid)
        if linked:
            return self._ask(
                tr(
                    f"Xóa bản ghi này cùng {linked} dòng liên kết ở bảng khác?",
                    f"Delete this record together with {linked} linked row(s) in other tables?",
                    f"이 레코드와 다른 테이블의 연결된 {linked}개 행을 함께 삭제할까요?",
                    lang=self._lang,
                )
            )
        return self._ask(tr("Xóa bản ghi này?", "Delete this record?", "이 레코드를 삭제할까요?", lang=self._lang))

    def _delete_selected_ds_row(self) -> None:
        if not self._cur_table:
            return
        row = self.ds_table.currentRow()
        if row < 0:
            return
        it = self.ds_table.item(row, 0)
        rid = it.data(Qt.ItemDataRole.UserRole) if it is not None else None
        if isinstance(rid, int):
            try:
                if not self._ask_delete_row(self._cur_table, rid):
                    return
                self.db.delete_row(self._cur_table, rid)
                self._load_table_datasheet(self._cur_table)
                if self.work_stack.currentIndex() == 2:
                    self._open_form_view()
                    self._jump_form(max(0, len(self._form_rows) - 1))
                self.set_dirty(True)
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _install_axess_shortcuts(self) -> None:
        self._ax_shortcuts: list[QShortcut] = []

        def _sc(seq: str, cb) -> None:
            s = QShortcut(QKeySequence(seq), self)
            s.activated.connect(cb)
            self._ax_shortcuts.append(s)

        _sc("F5", self._on_f5_shortcut)
        _sc("F9", self._refresh_from_file)
        _sc("Ctrl+F", self._focus_ds_filter)
        _sc("Ctrl+H", self._find_replace_table_dialog)
        _sc("Ctrl+Return", lambda: self._exec_sql_box() if self.work_stack.currentIndex() == 1 else None)

    def _on_f5_shortcut(self) -> None:
        if self.work_stack.currentIndex() == 1:
            self._exec_sql_box()
        else:
            self._refresh_from_file()

    def _focus_ds_filter(self) -> None:
        self.work_stack.setCurrentIndex(0)
        self.set_active_status_view("ds")
        self.ds_filter_in.setFocus()
        self.ds_filter_in.selectAll()

    def apply_selection_filter(self, column: str, value: Any, *, exclude: bool = False) -> int:
        """Apply Access 16 Filter by Selection (=) or Filter Excluding Selection (!=) on active table."""
        if not self._cur_table:
            return 0
        self.ds_filter_in.blockSignals(True)
        self.ds_filter_in.clear()
        self.ds_filter_in.blockSignals(False)
        self._ds_sel_filter = (column, value, bool(exclude))
        self._load_table_datasheet(self._cur_table)
        op = "≠" if exclude else "="
        cnt = self._cur_table_stats[1]
        self.status_left.setText(
            tr(
                f"Đã lọc {self._cur_table}: {column} {op} '{value}' ({cnt} bản ghi)",
                f"Filtered {self._cur_table}: {column} {op} '{value}' ({cnt} rows)",
                f"필터 적용: {column} {op} '{value}' ({cnt}행)",
                lang=self._lang,
            )
        )
        return cnt

    def clear_selection_filter(self) -> None:
        self._ds_sel_filter = None
        if hasattr(self, "ds_filter_in"):
            self.ds_filter_in.clear()
        if self._cur_table:
            self._load_table_datasheet(self._cur_table)

    def _show_ds_cell_context_menu(self, pos: QPoint) -> None:
        if not self._cur_table:
            return
        it = self.ds_table.itemAt(pos)
        l = self._lang
        menu = QMenu(self)
        act_eq = act_ne = None
        col_name = ""
        cell_val = ""
        raw_val: Any = ""
        if it is not None:
            hdr = self.ds_table.horizontalHeaderItem(it.column())
            col_name = hdr.text() if hdr is not None else ""
            cell_val = it.text()
            raw_val = (it.data(_RAW) or (cell_val,))[0]
            if col_name:
                act_eq = menu.addAction(tr(f"Lọc bằng '{cell_val[:24]}' (=)", f"Filter Equals '{cell_val[:24]}'", f"'{cell_val[:24]}' 일치 필터", lang=l))
                act_ne = menu.addAction(tr(f"Loại trừ '{cell_val[:24]}' (≠)", f"Filter Excluding '{cell_val[:24]}'", f"'{cell_val[:24]}' 제외 필터", lang=l))
        act_clr = menu.addAction(tr("Xóa tất cả bộ lọc", "Clear All Filters", "모든 필터 지우기", lang=l))
        menu.addSeparator()
        act_ct = menu.addAction(tr("Truy vấn chéo (Crosstab Pivot)...", "Crosstab Pivot Query...", "크로스탭 피벗 쿼리...", lang=l))
        act_int = menu.addAction(tr("Kiểm tra toàn vẹn & Khóa ngoại", "Check Integrity & Foreign Keys", "무결성 및 외래 키 검사", lang=l))
        act_doc = menu.addAction(tr("Tài liệu hóa CSDL (Database Documenter)", "Database Documenter", "데이터베이스 문서화 도구", lang=l))
        chosen = menu.exec(self.ds_table.viewport().mapToGlobal(pos))
        if chosen is not None and chosen is act_eq and col_name:
            self.apply_selection_filter(col_name, raw_val, exclude=False)
        elif chosen is not None and chosen is act_ne and col_name:
            self.apply_selection_filter(col_name, raw_val, exclude=True)
        elif chosen is act_clr:
            self.clear_selection_filter()
        elif chosen is act_ct:
            self._crosstab_dialog()
        elif chosen is act_int:
            self._integrity_dialog()
        elif chosen is act_doc:
            self.open_database_documenter()

    def _integrity_dialog(self) -> None:
        res = self.run_integrity_check()
        QMessageBox.information(
            self,
            tr("Kiểm tra Toàn vẹn CSDL — HMS-EDATA", "Database Integrity Check — HMS-EDATA", "데이터베이스 무결성 검사", lang=self._lang),
            tr(
                f"Kết quả: {'HỢP LỆ (OK)' if res['ok'] else 'PHÁT HIỆN LỖI'}\nPRAGMA integrity_check: {', '.join(res['integrity'])}\nVi phạm khóa ngoại: {len(res['fk_violations'])}",
                f"Result: {'OK' if res['ok'] else 'ISSUES FOUND'}\nintegrity_check: {', '.join(res['integrity'])}\nForeign key violations: {len(res['fk_violations'])}",
                f"결과: {'정상' if res['ok'] else '오류 발견'}\n외래 키 위반: {len(res['fk_violations'])}",
                lang=self._lang,
            ),
        )

    def run_integrity_check(self) -> dict[str, Any]:
        """Run Access 16 integrity & foreign-key check and report status."""
        res = self.db.check_integrity()
        self.status_left.setText(
            tr(
                f"Toàn vẹn CSDL: {'OK' if res['ok'] else 'LỖI'} (vi phạm FK: {len(res['fk_violations'])})",
                f"Integrity check: {'OK' if res['ok'] else 'FAILED'} (FK violations: {len(res['fk_violations'])})",
                f"무결성 검사: {'정상' if res['ok'] else '실패'}",
                lang=self._lang,
            )
        )
        return res

    def run_crosstab_query(
        self,
        table: str,
        row_col: str,
        col_col: str,
        val_col: str,
        agg: str = "SUM",
    ) -> tuple[list[str], list[list[Any]]]:
        """Execute an Access 16 Crosstab Pivot query and display it in the SQL results grid."""
        cols, rows = self.db.crosstab_summary(table, row_col, col_col, val_col, agg=agg)
        self.work_stack.setCurrentIndex(1)
        self.set_active_status_view("sql")
        self._populate_grid(self.sql_result, cols, rows)
        self.status_left.setText(
            tr(
                f"Crosstab {table} ({row_col} × {col_col}, {agg}({val_col})): {len(rows)} dòng",
                f"Crosstab {table} ({row_col} × {col_col}, {agg}({val_col})): {len(rows)} rows",
                f"크로스탭 {table}: {len(rows)}행",
                lang=self._lang,
            )
        )
        return cols, rows

    def _crosstab_dialog(self) -> None:
        if not self._cur_table:
            return
        cols = [str(c["name"]) for c in self.db.table_columns(self._cur_table)]
        if len(cols) < 2:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Truy vấn chéo (Crosstab Pivot) — HMS-EDATA", "Crosstab Query — HMS-EDATA", "크로스탭 쿼리", lang=l))
        dlg.resize(380, 190)
        fl = QFormLayout(dlg)
        cb_row = QComboBox(dlg)
        cb_col = QComboBox(dlg)
        cb_val = QComboBox(dlg)
        cb_agg = QComboBox(dlg)
        cb_row.addItems(cols)
        cb_col.addItems(cols)
        cb_val.addItems(cols)
        if len(cols) >= 2:
            cb_col.setCurrentIndex(1)
        if len(cols) >= 3:
            cb_val.setCurrentIndex(len(cols) - 1)
        cb_agg.addItems(["SUM", "COUNT", "AVG", "MIN", "MAX"])
        fl.addRow(tr("Tiêu đề hàng (Row):", "Row Heading:", "행 머리글:", lang=l), cb_row)
        fl.addRow(tr("Tiêu đề cột (Col):", "Column Heading:", "열 머리글:", lang=l), cb_col)
        fl.addRow(tr("Cột giá trị (Value):", "Value Column:", "값 열:", lang=l), cb_val)
        fl.addRow(tr("Hàm tổng hợp:", "Aggregate:", "집계 함수:", lang=l), cb_agg)
        ok_btn = QPushButton(tr("Chạy Crosstab", "Run Crosstab", "실행", lang=l), dlg)
        ok_btn.setProperty("accent", True)
        ok_btn.clicked.connect(dlg.accept)
        fl.addRow(ok_btn)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.run_crosstab_query(self._cur_table, cb_row.currentText(), cb_col.currentText(), cb_val.currentText(), cb_agg.currentText())

    def open_database_documenter(self) -> str:
        """Open Access 16 Database Documenter showing structured Markdown schema specification."""
        md = self.db.generate_schema_documenter()
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Tài liệu hóa CSDL (Database Documenter) — HMS-EDATA", "Database Documenter — HMS-EDATA", "데이터베이스 문서화", lang=self._lang))
        dlg.resize(620, 440)
        lay = QVBoxLayout(dlg)
        view = QPlainTextEdit(md, dlg)
        view.setReadOnly(True)
        lay.addWidget(view, 1)
        close_btn = QPushButton(tr("Đóng", "Close", "닫기", lang=self._lang), dlg)
        close_btn.clicked.connect(dlg.accept)
        lay.addWidget(close_btn)
        if not getattr(self, "_headless_documenter", False):
            dlg.exec()
        return md

    def _show_table_context_menu(self, pos: QPoint) -> None:
        it = self.obj_tables.itemAt(pos)
        if it is None:
            return
        tname = it.text()
        self.obj_tables.setCurrentItem(it)
        self._cur_table = tname
        l = self._lang
        menu = QMenu(self)
        act_ds = menu.addAction(tr("Mở Bảng (Datasheet)", "Open Datasheet", "데이터시트 열기", lang=l))
        act_des = menu.addAction(tr("Thiết kế cấu trúc (Design)", "Design View", "디자인 보기", lang=l))
        act_frm = menu.addAction(tr("Mở Biểu mẫu (Form)", "Open Form", "폼 열기", lang=l))
        act_xlsx = menu.addAction(tr("Xuất Excel (.xlsx)...", "Export Excel (.xlsx)...", "Excel 내보내기 (.xlsx)...", lang=l))
        act_csv = menu.addAction(tr("Xuất CSV...", "Export CSV...", "CSV 내보내기...", lang=l))
        act_json = menu.addAction(tr("Xuất JSON...", "Export JSON...", "JSON 내보내기...", lang=l))
        act_dup_tbl = menu.addAction(tr("Nhân bản bảng...", "Duplicate Table...", "테이블 복제...", lang=l))
        act_ren = menu.addAction(tr("Đổi tên bảng...", "Rename Table...", "테이블 이름 바꾸기...", lang=l))
        act_doc = menu.addAction(tr("Tài liệu hóa CSDL (Documenter)...", "Database Documenter...", "데이터베이스 문서화...", lang=l))
        menu.addSeparator()
        act_drop = menu.addAction(tr("Xóa bảng...", "Delete Table...", "테이블 삭제...", lang=l))
        chosen = menu.exec(self.obj_tables.mapToGlobal(pos))
        if chosen is act_ds:
            self._on_command("ax.datasheet")
            self._load_table_datasheet(tname)
        elif chosen is act_des:
            self._on_command("ax.design")
        elif chosen is act_frm:
            self._on_command("ax.form")
        elif chosen is act_xlsx:
            self._on_command("ax.export_xlsx")
        elif chosen is act_csv:
            self._on_command("ax.export_csv")
        elif chosen is act_json:
            self._on_command("ax.export_json")
        elif chosen is act_dup_tbl:
            dst_n, ok = QInputDialog.getText(
                self,
                tr("Nhân bản bảng", "Duplicate Table", "테이블 복제", lang=l),
                tr("Tên bảng bản sao:", "Copy table name:", "복사본 테이블 이름:", lang=l),
                text=f"{tname}_BanSao",
            )
            if ok and dst_n.strip():
                try:
                    cnt = self.db.duplicate_table(tname, dst_n.strip())
                    self._cur_table = dst_n.strip()
                    self._refresh_objects()
                    self.set_dirty(True)
                    self.status_left.setText(
                        tr(f"Đã nhân bản {tname} → {dst_n.strip()} ({cnt} dòng)", f"Duplicated {tname} → {dst_n.strip()} ({cnt} rows)", f"{tname} → {dst_n.strip()} 복제 완료 ({cnt}행)", lang=l)
                    )
                except Exception as exc:
                    QMessageBox.warning(self, "HMS-EDATA", str(exc))
        elif chosen is act_ren:
            new_n, ok = QInputDialog.getText(self, tr("Đổi tên bảng", "Rename Table", "테이블 이름 바꾸기", lang=l), tr("Tên mới:", "New name:", "새 이름:", lang=l), text=tname)
            if ok and new_n.strip() and new_n.strip() != tname:
                try:
                    self.db.rename_table(tname, new_n.strip())
                    self._cur_table = new_n.strip()
                    self._refresh_objects()
                    self.set_dirty(True)
                except Exception as exc:
                    QMessageBox.warning(self, "HMS-EDATA", str(exc))
        elif chosen is act_doc:
            self.open_database_documenter()
        elif chosen is act_drop and (children := self.db.tables_referring_to(tname)):
            QMessageBox.information(
                self,
                "HMS-EDATA",
                tr(
                    f"Bảng {', '.join(children)} đang liên kết tới '{tname}'. Hãy xóa quan hệ đó trước.",
                    f"{', '.join(children)} is linked to '{tname}'. Delete that relationship first.",
                    f"{', '.join(children)} 테이블이 '{tname}'에 연결되어 있습니다. 먼저 관계를 삭제하세요.",
                    lang=l,
                ),
            )
        elif chosen is act_drop:
            ans = QMessageBox.question(
                self,
                "HMS-EDATA",
                tr(f"Xóa vĩnh viễn bảng '{tname}'?", f"Permanently delete table '{tname}'?", f"테이블 '{tname}'을(를) 영구 삭제할까요?", lang=l),
            )
            if ans == QMessageBox.StandardButton.Yes:
                self.db.drop_table(tname)
                rem = self.db.list_tables()
                self._cur_table = rem[0] if rem else ""
                self._refresh_objects()
                self.set_dirty(True)

    def _add_row_dialog(self) -> None:
        if not self._cur_table:
            return
        cols = self.db.table_columns(self._cur_table)
        insert_cols = [c for c in cols if not (c["pk"] and "INT" in str(c["type"]).upper())]
        if not insert_cols:
            insert_cols = cols
        dlg = QDialog(self)
        dlg.setWindowTitle(
            tr(
                f"Thêm bản ghi vào {self._cur_table}",
                f"Add Record to {self._cur_table}",
                f"{self._cur_table}에 레코드 추가",
                lang=self._lang,
            )
        )
        fl = QFormLayout(dlg)
        inputs: dict[str, QLineEdit] = {}
        for c in insert_cols:
            ed = QLineEdit(dlg)
            fl.addRow(f"{c['name']} ({c['type']}):", ed)
            inputs[c["name"]] = ed
        ok = QPushButton(tr("Thêm", "Add", "추가", lang=self._lang), dlg)
        ok.setProperty("accent", True)

        def _add() -> bool:
            try:
                self.db.insert_row(self._cur_table, {k: v.text() for k, v in inputs.items()})
                self.set_dirty(True)
                self._load_table_datasheet(self._cur_table)
                if self.work_stack.currentIndex() == 2:
                    self._open_form_view()
                    self._jump_form(max(0, len(self._form_rows) - 1))
                return True
            except Exception as exc:
                QMessageBox.warning(
                    self,
                    "HMS-EDATA",
                    tr(f"Lỗi ràng buộc dữ liệu: {exc}", f"Constraint error: {exc}", f"제약 조건 오류: {exc}", lang=self._lang),
                )
                return False

        fl.addRow(ok)
        self._run_dialog(dlg, ok, _add)

    @staticmethod
    def _run_dialog(dlg: QDialog, ok: QPushButton, action: Callable[[], bool]) -> None:
        """Close the dialog only after ``action`` worked, so that nothing typed is lost by a mistake in one field."""
        done: list[bool] = []

        def _try() -> None:
            if action():
                done.append(True)
                dlg.accept()

        ok.clicked.connect(_try)
        if dlg.exec() == QDialog.DialogCode.Accepted and not done:
            action()

    def run_sql_with_params(self, sql_text: str, params: dict[str, Any] | None = None) -> tuple[list[str], list[list[Any]]]:
        """Run regular or Access-style ``[Param]`` SQL query and display results in SQL grid."""
        if params is not None:
            cols, rows = self.db.execute_parameterized_sql(sql_text, params)
        else:
            cols, rows = self.db.execute_sql(sql_text)
        self._populate_grid(self.sql_result, cols, rows)
        self._refresh_objects()
        self.status_left.setText(
            tr(f"SQL thành công: {len(rows)} kết quả", f"SQL succeeded: {len(rows)} rows", f"SQL 성공: {len(rows)}행", lang=self._lang)
        )
        return cols, rows

    def _exec_sql_box(self) -> None:
        sql = self.sql_edit.toPlainText()
        try:
            pnames = self.db.extract_sql_parameters(sql)
            if pnames:
                l = self._lang
                dlg = QDialog(self)
                dlg.setWindowTitle(tr("Nhập tham số truy vấn SQL", "Enter Parameter Values", "매개 변수 값 입력", lang=l))
                fl = QFormLayout(dlg)
                eds: dict[str, QLineEdit] = {}
                for pn in pnames:
                    ed = QLineEdit(dlg)
                    fl.addRow(f"[{pn}]:", ed)
                    eds[pn] = ed
                ok_b = QPushButton(tr("Chạy truy vấn", "Run Query", "쿼리 실행", lang=l), dlg)
                ok_b.setProperty("accent", True)
                ok_b.clicked.connect(dlg.accept)
                fl.addRow(ok_b)
                if dlg.exec() != QDialog.DialogCode.Accepted:
                    return
                self.run_sql_with_params(sql, {k: v.text() for k, v in eds.items()})
            else:
                self.run_sql_with_params(sql)
        except Exception as exc:
            QMessageBox.warning(self, tr("Lỗi SQL", "SQL Error", "SQL 오류", lang=self._lang), str(exc))

    def export_sql_results(self, dest: Path) -> int:
        if not self._last_sql_cols:
            cols, rows = self.db.execute_sql(self.sql_edit.toPlainText())
            self._populate_grid(self.sql_result, cols, rows)
        if dest.suffix.lower() == ".csv":
            return self.db.export_rows_to_csv(self._last_sql_cols, self._last_sql_rows, dest)
        return self.db.export_rows_to_xlsx(self._last_sql_cols, self._last_sql_rows, dest, sheet_name="QueryResult")

    def _export_sql_results_dialog(self) -> None:
        p, _ = QFileDialog.getSaveFileName(
            self,
            tr("Xuất kết quả truy vấn SQL", "Export SQL Query Results", "SQL 쿼리 결과 내보내기", lang=self._lang),
            "QueryResult.xlsx",
            "Excel (*.xlsx);;CSV (*.csv)",
        )
        if not p:
            return
        try:
            n = self.export_sql_results(Path(p))
            self.status_left.setText(
                tr(f"Đã xuất {n} dòng kết quả SQL", f"Exported {n} SQL result row(s)", f"SQL 결과 {n}행 내보냄", lang=self._lang)
            )
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _show_query_context_menu(self, pos: QPoint) -> None:
        it = self.obj_queries.itemAt(pos)
        if it is None:
            return
        qname = it.text()
        self.obj_queries.setCurrentItem(it)
        l = self._lang
        menu = QMenu(self)
        act_run = menu.addAction(tr("Chạy Truy vấn", "Run Query", "쿼리 실행", lang=l))
        act_edit = menu.addAction(tr("Mở sửa trong SQL Console", "Edit in SQL Console", "SQL 콘솔에서 편집", lang=l))
        act_ren = menu.addAction(tr("Đổi tên Truy vấn...", "Rename Query...", "쿼리 이름 바꾸기...", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa Truy vấn", "Delete Query", "쿼리 삭제", lang=l))
        chosen = menu.exec(self.obj_queries.mapToGlobal(pos))
        if chosen is act_run:
            self._run_saved_query(it)
        elif chosen is act_edit:
            hit = next((q for q in self.db.list_saved("queries") if q["name"] == qname), None)
            if hit is not None:
                self.sql_edit.setPlainText(str(hit.get("sql_text") or ""))
                self.work_stack.setCurrentIndex(1)
        elif chosen is act_ren:
            new_n, ok = QInputDialog.getText(
                self,
                tr("Đổi tên Truy vấn", "Rename Query", "쿼리 이름 바꾸기", lang=l),
                tr("Tên mới:", "New name:", "새 이름:", lang=l),
                text=qname,
            )
            if ok and new_n.strip() and self.db.rename_saved_query(qname, new_n.strip()):
                self._refresh_objects()
                self.set_dirty(True)
        elif chosen is act_del:
            if self.db.delete_saved_query(qname):
                self._refresh_objects()
                self.set_dirty(True)

    def _save_query_prompt(self) -> None:
        name, ok = QInputDialog.getText(
            self,
            tr("Lưu truy vấn", "Save Query", "쿼리 저장", lang=self._lang),
            tr("Tên Query:", "Query Name:", "쿼리 이름:", lang=self._lang),
        )
        if ok and name.strip():
            self.db.save_query(name.strip(), self.sql_edit.toPlainText())
            self._refresh_objects()
            self.set_dirty(True)

    def create_sql_view(self, name: str, select_sql: str) -> str:
        """Create a persistent SQLite VIEW and refresh the Navigation Pane."""
        vname = self.db.create_view(name, select_sql)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(tr(f"Đã tạo SQL View: {vname}", f"Created SQL View: {vname}", f"SQL 뷰 생성됨: {vname}", lang=self._lang))
        return vname

    def _save_view_prompt(self) -> None:
        name, ok = QInputDialog.getText(
            self,
            tr("Lưu thành SQL View", "Save as SQL View", "SQL 뷰로 저장", lang=self._lang),
            tr("Tên View:", "View name:", "뷰 이름:", lang=self._lang),
            text=f"v_{self._cur_table or 'Summary'}",
        )
        if ok and name.strip():
            try:
                self.create_sql_view(name.strip(), self.sql_edit.toPlainText())
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _open_saved_view(self, item: Any) -> None:
        if item is None:
            return
        vname = item.text().strip()
        if not vname:
            return
        self.sql_edit.setPlainText(f"SELECT * FROM {safe_ident(vname)};")
        self.work_stack.setCurrentIndex(1)
        self._exec_sql_box()

    def _show_view_context_menu(self, pos: QPoint) -> None:
        it = self.obj_views.itemAt(pos)
        if it is None:
            return
        vname = it.text()
        self.obj_views.setCurrentItem(it)
        l = self._lang
        menu = QMenu(self)
        act_open = menu.addAction(tr("Xem dữ liệu View", "Preview View Data", "뷰 데이터 미리보기", lang=l))
        act_edit = menu.addAction(tr("Sửa định nghĩa View...", "Edit View SQL...", "뷰 SQL 수정...", lang=l))
        act_ddl = menu.addAction(tr("Mở định nghĩa SQL", "Open View SQL", "뷰 SQL 열기", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa View", "Drop View", "뷰 삭제", lang=l))
        chosen = menu.exec(self.obj_views.mapToGlobal(pos))
        if chosen is act_open:
            self._open_saved_view(it)
        elif chosen is act_edit:
            self.edit_saved_view_dialog(vname)
        elif chosen is act_ddl:
            ddl = self.db.get_view_sql(vname)
            if ddl:
                self.sql_edit.setPlainText(ddl + ";")
                self.work_stack.setCurrentIndex(1)
        elif chosen is act_del:
            if self.db.drop_view(vname):
                self._refresh_objects()
                self.set_dirty(True)

    def edit_saved_view_dialog(self, view_name: str) -> bool:
        ddl = self.db.get_view_sql(view_name)
        sql_txt, ok = QInputDialog.getMultiLineText(
            self,
            tr(f"Sửa View: {view_name}", f"Edit View: {view_name}", f"뷰 수정: {view_name}", lang=self._lang),
            "SELECT SQL:",
            ddl,
        )
        if ok and sql_txt.strip():
            try:
                self.db.update_view(view_name, sql_txt.strip())
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))
                return False
            self._refresh_objects()
            self.set_dirty(True)
            return True
        return False

    def save_current_form(self, name: str, *, title: str = "") -> dict[str, Any]:
        """Persist current Form layout for ``self._cur_table`` into _hms_forms."""
        if not self._cur_table:
            raise ValueError("No active table selected for form")
        layout = {
            "title": title.strip() or f"Biểu mẫu: {self._cur_table}",
            "fields": list(self._form_cols or [str(c["name"]) for c in self.db.table_columns(self._cur_table)]),
        }
        self.db.save_form(name.strip(), self._cur_table, layout)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(tr(f"Đã lưu biểu mẫu: {name.strip()}", f"Saved form: {name.strip()}", f"폼 저장됨: {name.strip()}", lang=self._lang))
        return self.db.get_form(name.strip()) or {}

    def open_saved_form(self, name: str) -> bool:
        """Open a saved Form definition from _hms_forms and switch to Form View."""
        fdef = self.db.get_form(name)
        if fdef is None:
            return False
        src = str(fdef.get("source_table") or "")
        if src not in self.db.list_tables():
            return False
        self._cur_table = src
        self._open_form_view()
        custom_title = str((fdef.get("layout") or {}).get("title") or "").strip()
        if custom_title:
            self.form_hdr.setText(f"<b>{_html.escape(custom_title)}</b> ({_html.escape(src)})")
        self.status_left.setText(tr(f"Đang mở biểu mẫu: {fdef['name']}", f"Opened form: {fdef['name']}", f"폼 열림: {fdef['name']}", lang=self._lang))
        return True

    def _save_form_prompt(self) -> None:
        if not self._cur_table:
            return
        name, ok = QInputDialog.getText(
            self,
            tr("Lưu Biểu mẫu nhập liệu", "Save Data Entry Form", "데이터 입력 폼 저장", lang=self._lang),
            tr("Tên Biểu mẫu:", "Form Name:", "폼 이름:", lang=self._lang),
            text=f"Form_{self._cur_table}",
        )
        if ok and name.strip():
            try:
                self.save_current_form(name.strip())
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _show_form_context_menu(self, pos: QPoint) -> None:
        it = self.obj_forms.itemAt(pos)
        if it is None:
            return
        fname = it.text()
        self.obj_forms.setCurrentItem(it)
        l = self._lang
        menu = QMenu(self)
        act_open = menu.addAction(tr("Mở Biểu mẫu", "Open Form", "폼 열기", lang=l))
        act_ren = menu.addAction(tr("Đổi tên Biểu mẫu...", "Rename Form...", "폼 이름 바꾸기...", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa Biểu mẫu", "Delete Form", "폼 삭제", lang=l))
        chosen = menu.exec(self.obj_forms.mapToGlobal(pos))
        if chosen is act_open:
            self.open_saved_form(fname)
        elif chosen is act_ren:
            new_n, ok = QInputDialog.getText(
                self,
                tr("Đổi tên Biểu mẫu", "Rename Form", "폼 이름 바꾸기", lang=l),
                tr("Tên mới:", "New name:", "새 이름:", lang=l),
                text=fname,
            )
            if ok and new_n.strip() and self.db.rename_saved_form(fname, new_n.strip()):
                self._refresh_objects()
                self.set_dirty(True)
        elif chosen is act_del:
            if self.db.delete_saved_form(fname):
                self._refresh_objects()
                self.set_dirty(True)

    def _save_report_prompt(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Lưu thành Báo cáo — HMS-EDATA", "Save as Report — HMS-EDATA", "보고서로 저장 — HMS-EDATA", lang=l))
        fl = QFormLayout(dlg)
        name_in = QLineEdit(f"BaoCao_{self._cur_table or 'Moi'}", dlg)
        title_in = QLineEdit(tr(f"BÁO CÁO {(self._cur_table or 'DỮ LIỆU').upper()}", f"{(self._cur_table or 'DATA').upper()} REPORT", f"{(self._cur_table or '데이터').upper()} 보고서", lang=l), dlg)
        fl.addRow(tr("Tên đối tượng:", "Report Name:", "보고서 이름:", lang=l), name_in)
        fl.addRow(tr("Tiêu đề in:", "Report Title:", "보고서 제목:", lang=l), title_in)
        ok_b = QPushButton(tr("Lưu Báo cáo", "Save Report", "보고서 저장", lang=l), dlg)
        ok_b.setProperty("accent", True)
        ok_b.clicked.connect(dlg.accept)
        fl.addRow(ok_b)
        if dlg.exec() == QDialog.DialogCode.Accepted and name_in.text().strip():
            self.db.save_report(name_in.text().strip(), self.sql_edit.toPlainText(), title_in.text().strip())
            self._refresh_objects()
            self.set_dirty(True)

    def _show_report_context_menu(self, pos: QPoint) -> None:
        it = self.obj_reports.itemAt(pos)
        if it is None:
            return
        rname = it.text()
        self.obj_reports.setCurrentItem(it)
        l = self._lang
        menu = QMenu(self)
        act_open = menu.addAction(tr("Mở Báo cáo", "Open Report", "보고서 열기", lang=l))
        act_ren = menu.addAction(tr("Đổi tên Báo cáo...", "Rename Report...", "보고서 이름 바꾸기...", lang=l))
        menu.addSeparator()
        act_del = menu.addAction(tr("Xóa Báo cáo", "Delete Report", "보고서 삭제", lang=l))
        chosen = menu.exec(self.obj_reports.mapToGlobal(pos))
        if chosen is act_open:
            self._open_saved_report(it)
        elif chosen is act_ren:
            new_n, ok = QInputDialog.getText(
                self,
                tr("Đổi tên Báo cáo", "Rename Report", "보고서 이름 바꾸기", lang=l),
                tr("Tên mới:", "New name:", "새 이름:", lang=l),
                text=rname,
            )
            if ok and new_n.strip() and self.db.rename_saved_report(rname, new_n.strip()):
                self._refresh_objects()
                self.set_dirty(True)
        elif chosen is act_del:
            if self.db.delete_saved_report(rname):
                self._refresh_objects()
                self.set_dirty(True)

    def _find_replace_table_dialog(self) -> None:
        if not self._cur_table:
            return
        cols = [str(c["name"]) for c in self.db.table_columns(self._cur_table) if not (c["pk"] and "INT" in str(c["type"]).upper())]
        if not cols:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr(f"Tìm & Thay thế — {self._cur_table}", f"Find & Replace — {self._cur_table}", f"찾기 및 바꾸기 — {self._cur_table}", lang=l))
        fl = QFormLayout(dlg)
        cb_col = QComboBox(dlg)
        cb_col.addItems(cols)
        find_in = QLineEdit(dlg)
        rep_in = QLineEdit(dlg)
        fl.addRow(tr("Cột dữ liệu:", "Column:", "열:", lang=l), cb_col)
        fl.addRow(tr("Tìm chuỗi:", "Find:", "찾을 내용:", lang=l), find_in)
        fl.addRow(tr("Thay bằng:", "Replace with:", "바꿀 내용:", lang=l), rep_in)
        ok_b = QPushButton(tr("Thay tất cả", "Replace All", "모두 바꾸기", lang=l), dlg)
        ok_b.setProperty("accent", True)
        ok_b.clicked.connect(dlg.accept)
        fl.addRow(ok_b)
        if dlg.exec() == QDialog.DialogCode.Accepted and find_in.text():
            try:
                cnt = self.db.find_replace_in_table(self._cur_table, cb_col.currentText(), find_in.text(), rep_in.text())
                self._load_table_datasheet(self._cur_table)
                if cnt > 0:
                    self.set_dirty(True)
                self.status_left.setText(
                    tr(f"Đã thay thế trong {cnt} bản ghi.", f"Updated {cnt} record(s).", f"{cnt}개 레코드가 업데이트됨.", lang=l)
                )
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _run_saved_query(self, item: Any) -> None:
        name = item.text()
        for q in self.db.list_saved("queries"):
            if q["name"] == name:
                self.sql_edit.setPlainText(q["sql_text"])
                self.work_stack.setCurrentIndex(1)
                self._exec_sql_box()
                break

    def _open_form_view(self) -> None:
        if not self._cur_table or not self._keep_form_edits():
            return
        self._form_table = self._cur_table
        self._form_cols, self._form_rowids, self._form_rows = self.db.select_table_with_rowid(self._cur_table)
        self._form_idx = max(0, min(self._form_idx, max(0, len(self._form_rows) - 1)))
        self._render_form_record()
        self.work_stack.setCurrentIndex(2)

    def _render_form_record(self) -> None:
        while self.form_layout.count():
            item = self.form_layout.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        self._form_inputs.clear()
        self._form_before.clear()
        name = _html.escape(self._form_table)
        self.form_hdr.setText(
            tr(
                f"<b>Biểu mẫu nhập liệu: {name}</b>",
                f"<b>Data Entry Form: {name}</b>",
                f"<b>데이터 입력 폼: {name}</b>",
                lang=self._lang,
            )
        )
        if not self._form_rows:
            self.form_pos_lbl.setText("0 / 0")
            return
        pk_cols = {
            str(c["name"])
            for c in self.db.table_columns(self._form_table)
            if c["pk"] and "INT" in str(c["type"]).upper()
        }
        fk_map = self.db.table_foreign_keys(self._form_table)
        rec = self._form_rows[self._form_idx]
        can_edit = self._form_rowids[self._form_idx] is not None
        for cname, val in zip(self._form_cols, rec):
            if cname in fk_map and cname not in pk_cols:
                p_tbl, p_col = fk_map[cname]
                cb = QComboBox(self.form_area)
                cb.setEditable(True)
                opts = self.db.fk_lookup_options(p_tbl, p_col)
                matched_idx = -1
                val_s = "" if val is None else str(val)
                for oi, (oval, olabel) in enumerate(opts):
                    cb.addItem(olabel, str(oval))
                    if str(oval) == val_s:
                        matched_idx = oi
                if matched_idx >= 0:
                    cb.setCurrentIndex(matched_idx)
                else:
                    cb.setEditText(val_s)
                cb.setToolTip(f"FK → {p_tbl}.{p_col}")
                self.form_layout.addRow(f"{cname} (🔗 {p_tbl}):", cb)
                self._form_inputs[cname] = cb  # type: ignore[assignment]
            else:
                ed = QLineEdit(_shown(val) if isinstance(val, bytes) else str("" if val is None else val), self.form_area)
                if cname in pk_cols or isinstance(val, bytes) or not can_edit:
                    ed.setReadOnly(True)
                self.form_layout.addRow(f"{cname}:", ed)
                self._form_inputs[cname] = ed
        self._form_before = {c: self._form_text(w) for c, w in self._form_inputs.items()}
        self.form_pos_lbl.setText(f"{self._form_idx + 1} / {len(self._form_rows)}")

    @staticmethod
    def _form_text(w: QLineEdit | QComboBox) -> str:
        """What a field of the form stands for; a list shows "1 — Công ty HMS" and means 1."""
        if not isinstance(w, QComboBox):
            return w.text()
        idx = w.currentIndex()
        txt = w.currentText().strip()
        if idx >= 0 and w.itemText(idx).strip() == txt and w.itemData(idx) is not None:
            return str(w.itemData(idx))
        return txt.split(" — ", 1)[0].strip()

    def _keep_form_edits(self) -> bool:
        """Store the fields changed in the form, and only those. ``False`` if the database refuses them."""
        changed = {c: text for c, w in self._form_inputs.items() if (text := self._form_text(w)) != self._form_before.get(c)}
        if not changed or not 0 <= self._form_idx < len(self._form_rowids):
            return True
        rid = self._form_rowids[self._form_idx]
        try:
            self.db.update_row(self._form_table, rid, changed)
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))
            return False
        self._form_before.update(changed)
        self._form_rows[self._form_idx] = list(self.db.fetch_row(self._form_table, rid).values())
        self.set_dirty(True)
        return True

    def _on_form_search(self, needle: str) -> None:
        q = needle.strip().lower()
        if not q or not self._form_rows:
            return
        for idx, row in enumerate(self._form_rows):
            if any(q in str("" if v is None else v).lower() for v in row):
                self._jump_form(idx)
                return

    def _jump_form(self, idx: int) -> None:
        if self._form_rows and self._keep_form_edits():
            self._form_idx = max(0, min(len(self._form_rows) - 1, idx))
            self._render_form_record()

    def _save_current_form_record(self) -> None:
        if not self._form_table or not self._form_rowids or not self._keep_form_edits():
            return
        self._open_form_view()
        self._load_table_datasheet(self._form_table)
        self.status_left.setText(tr("Đã lưu bản ghi biểu mẫu", "Form record saved", "폼 레코드 저장됨", lang=self._lang))

    def _delete_current_form_record(self) -> None:
        if not self._form_table or not (0 <= self._form_idx < len(self._form_rowids)):
            return
        rid = self._form_rowids[self._form_idx]
        try:
            if rid is None or not self._ask_delete_row(self._form_table, rid):
                return
            self.db.delete_row(self._form_table, rid)
            self.set_dirty(True)
            self._form_inputs.clear()
            self._open_form_view()
            self._load_table_datasheet(self._form_table)
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _step_form(self, delta: int) -> None:
        self._jump_form(self._form_idx + delta)

    def _open_design_view(self) -> None:
        if not self._cur_table:
            return
        cols = self.db.table_columns(self._cur_table)
        self.design_hdr.setText(
            tr(
                f"Thiết kế cấu trúc bảng: {self._cur_table}",
                f"Table Design View: {self._cur_table}",
                f"테이블 디자인 보기: {self._cur_table}",
                lang=self._lang,
            )
        )
        hdrs = [
            "STT",
            tr("Tên trường", "Field Name", "필드 이름", lang=self._lang),
            tr("Kiểu dữ liệu", "Data Type", "데이터 형식", lang=self._lang),
            tr("Khóa chính", "Primary Key", "기본 키", lang=self._lang),
            tr("Bắt buộc", "Required", "필수", lang=self._lang),
            tr("Giá trị mặc định", "Default Value", "기본값", lang=self._lang),
        ]
        rows_out = [
            [
                c["cid"] + 1,
                c["name"],
                c["type"],
                "🔑 PK" if c["pk"] else "",
                tr("Có", "Yes", "예", lang=self._lang) if c["notnull"] else tr("Không", "No", "아니오", lang=self._lang),
                "" if c["dflt_value"] is None else str(c["dflt_value"]),
            ]
            for c in cols
        ]
        self._populate_grid(self.design_table, hdrs, rows_out)
        self.design_table.horizontalHeader().setStretchLastSection(True)
        self._refresh_design_indexes_label()
        self.work_stack.setCurrentIndex(5)
        self._install_status_views(self._lang)

    def _refresh_design_indexes_label(self) -> None:
        if not hasattr(self, "design_indexes_lbl") or not self._cur_table:
            return
        idxs = [i for i in self.db.list_indexes(self._cur_table) if not i.startswith("sqlite_autoindex_")]
        if idxs:
            txt = tr(
                f"Chỉ mục đang hoạt động ({len(idxs)}): {', '.join(idxs)}",
                f"Active Indexes ({len(idxs)}): {', '.join(idxs)}",
                f"활성 인덱스 ({len(idxs)}): {', '.join(idxs)}",
                lang=self._lang,
            )
        else:
            txt = tr("Chỉ mục tùy chỉnh: (Chưa có)", "Custom Indexes: (None)", "사용자 인덱스: (없음)", lang=self._lang)
        self.design_indexes_lbl.setText(txt)

    def _on_add_design_column(self) -> None:
        if not self._cur_table:
            return
        cname = self.des_name_in.text().strip()
        if not cname:
            return
        ctype = self.des_type_combo.currentText()
        nn = bool(self.des_notnull_chk.isChecked()) if hasattr(self, "des_notnull_chk") else False
        dflt = self.des_default_in.text().strip() if hasattr(self, "des_default_in") else ""
        try:
            self.db.add_column(self._cur_table, cname, ctype, not_null=nn, default_val=(dflt if dflt else None))
            self.des_name_in.clear()
            if hasattr(self, "des_default_in"):
                self.des_default_in.clear()
            if hasattr(self, "des_notnull_chk"):
                self.des_notnull_chk.setChecked(False)
            self._open_design_view()
            self.set_dirty(True)
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def run_visual_query(
        self,
        table: str,
        columns: list[str] | None = None,
        *,
        where_col: str = "",
        where_op: str = "=",
        where_val: str = "",
        order_col: str = "",
        order_desc: bool = False,
        limit: int = 100,
    ) -> tuple[str, list[str], list[list[Any]]]:
        """Generate SQL via Access 16 Visual Query Designer and execute it into SQL View."""
        sql = self.db.build_visual_query_sql(
            table,
            columns,
            where_col=where_col,
            where_op=where_op,
            where_val=where_val,
            order_col=order_col,
            order_desc=order_desc,
            limit=limit,
        )
        self.sql_edit.setPlainText(sql)
        self.work_stack.setCurrentIndex(1)
        cols, rows = self.db.execute_sql(sql)
        self._populate_grid(self.sql_result, cols, rows)
        self.status_left.setText(
            tr(f"Visual Query: {len(rows)} dòng", f"Visual Query: {len(rows)} row(s)", f"시각적 쿼리: {len(rows)}행", lang=self._lang)
        )
        return sql, cols, rows

    def _open_visual_query_designer(self) -> None:
        tables = self.db.list_tables()
        if not tables:
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Trình thiết kế Truy vấn Trực quan (Visual Query Designer)", "Visual Query Designer", "시각적 쿼리 디자이너", lang=l))
        dlg.resize(520, 420)
        vl = QVBoxLayout(dlg)
        fl = QFormLayout()
        cb_tbl = QComboBox(dlg)
        cb_tbl.addItems(tables)
        if self._cur_table in tables:
            cb_tbl.setCurrentText(self._cur_table)
        col_list = QListWidget(dlg)
        col_list.setMaximumHeight(110)
        cb_wcol = QComboBox(dlg)
        cb_wop = QComboBox(dlg)
        cb_wop.addItems(["=", "!=", ">", ">=", "<", "<=", "LIKE", "IS NULL", "IS NOT NULL"])
        ed_wval = QLineEdit(dlg)
        cb_ocol = QComboBox(dlg)
        chk_desc = QCheckBox(tr("Giảm dần (DESC)", "Descending (DESC)", "내림차순 (DESC)", lang=l), dlg)
        sp_lim = QSpinBox(dlg)
        sp_lim.setRange(1, 5000)
        sp_lim.setValue(100)

        def _populate_cols(tname: str) -> None:
            col_list.clear()
            cb_wcol.clear()
            cb_ocol.clear()
            cb_wcol.addItem(tr("(Không lọc)", "(No filter)", "(필터 없음)", lang=l), "")
            cb_ocol.addItem(tr("(Không sắp xếp)", "(No sort)", "(정렬 없음)", lang=l), "")
            for c in self.db.table_columns(tname):
                cn = str(c["name"])
                it = QListWidgetItem(cn)
                it.setFlags(it.flags() | Qt.ItemFlag.ItemIsUserCheckable)
                it.setCheckState(Qt.CheckState.Checked)
                col_list.addItem(it)
                cb_wcol.addItem(cn, cn)
                cb_ocol.addItem(cn, cn)

        _populate_cols(cb_tbl.currentText())
        cb_tbl.currentTextChanged.connect(_populate_cols)
        fl.addRow(tr("Bảng nguồn:", "Source Table:", "원본 테이블:", lang=l), cb_tbl)
        fl.addRow(tr("Chọn cột hiển thị:", "Select Columns:", "표시할 열:", lang=l), col_list)
        wrow = QHBoxLayout()
        wrow.addWidget(cb_wcol, 2)
        wrow.addWidget(cb_wop, 1)
        wrow.addWidget(ed_wval, 2)
        fl.addRow(tr("Điều kiện WHERE:", "WHERE Filter:", "WHERE 조건:", lang=l), wrow)
        orow = QHBoxLayout()
        orow.addWidget(cb_ocol, 2)
        orow.addWidget(chk_desc)
        orow.addWidget(sp_lim)
        fl.addRow(tr("Sắp xếp / Giới hạn:", "Sort / Limit:", "정렬 / 제한:", lang=l), orow)
        vl.addLayout(fl)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel, dlg)
        bb.accepted.connect(dlg.accept)
        bb.rejected.connect(dlg.reject)
        vl.addWidget(bb)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            sel_cols = [
                col_list.item(i).text()
                for i in range(col_list.count())
                if col_list.item(i).checkState() == Qt.CheckState.Checked
            ]
            try:
                self.run_visual_query(
                    cb_tbl.currentText(),
                    sel_cols,
                    where_col=str(cb_wcol.currentData() or ""),
                    where_op=cb_wop.currentText(),
                    where_val=ed_wval.text(),
                    order_col=str(cb_ocol.currentData() or ""),
                    order_desc=chk_desc.isChecked(),
                    limit=sp_lim.value(),
                )
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _selected_design_col_name(self) -> str:
        row = self.design_table.currentRow()
        if row < 0:
            return ""
        it = self.design_table.item(row, 1)
        return it.text().strip() if it is not None else ""

    def _on_rename_design_column(self) -> None:
        col = self._selected_design_col_name()
        if not self._cur_table or not col:
            return
        new_name, ok = QInputDialog.getText(
            self,
            tr("Đổi tên trường", "Rename Field", "필드 이름 바꾸기", lang=self._lang),
            tr(f"Tên mới cho cột '{col}':", f"New name for '{col}':", f"'{col}'의 새 이름:", lang=self._lang),
            text=col,
        )
        if ok and new_name.strip() and new_name.strip() != col:
            try:
                self.db.rename_column(self._cur_table, col, new_name.strip())
                self._open_design_view()
                self._load_table_datasheet(self._cur_table)
                self.set_dirty(True)
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _on_drop_design_column(self) -> None:
        col = self._selected_design_col_name()
        if not self._cur_table or not col:
            return
        question = tr(
            f"Xóa trường '{col}' cùng toàn bộ dữ liệu của nó?",
            f"Delete field '{col}' and all its data?",
            f"'{col}' 필드와 모든 데이터를 삭제할까요?",
            lang=self._lang,
        )
        try:
            if not self._ask(question):
                return
            self.db.drop_column(self._cur_table, col)
            self._open_design_view()
            self._load_table_datasheet(self._cur_table)
            self.set_dirty(True)
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _on_index_design_column(self) -> None:
        col = self._selected_design_col_name()
        if not self._cur_table or not col:
            return
        is_uniq = bool(getattr(self, "_des_unique_chk", None) and self._des_unique_chk.isChecked())
        try:
            idx_name = self.db.create_index(self._cur_table, col, unique=is_uniq)
            self.set_dirty(True)
            self._refresh_design_indexes_label()
            utag = " (UNIQUE)" if is_uniq else ""
            self.status_left.setText(
                tr(f"Đã tạo chỉ mục {idx_name}{utag}", f"Created index {idx_name}{utag}", f"인덱스 생성됨: {idx_name}{utag}", lang=self._lang)
            )
        except Exception as exc:
            QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _on_drop_design_index(self) -> None:
        if not self._cur_table:
            return
        idxs = [i for i in self.db.list_indexes(self._cur_table) if not i.startswith("sqlite_autoindex_")]
        if not idxs:
            QMessageBox.information(
                self,
                "HMS-EDATA",
                tr("Bảng này chưa có chỉ mục tùy chỉnh nào để xóa.", "No custom indexes on this table.", "삭제할 사용자 인덱스가 없습니다.", lang=self._lang),
            )
            return
        chosen, ok = QInputDialog.getItem(
            self,
            tr("Xóa Chỉ mục (Drop Index)", "Drop Index", "인덱스 삭제", lang=self._lang),
            tr("Chọn chỉ mục cần xóa:", "Select index to drop:", "삭제할 인덱스 선택:", lang=self._lang),
            idxs,
            0,
            False,
        )
        if ok and chosen:
            try:
                if self.db.drop_index(chosen):
                    self.set_dirty(True)
                    self._refresh_design_indexes_label()
                    self.status_left.setText(
                        tr(f"Đã xóa chỉ mục {chosen}", f"Dropped index {chosen}", f"인덱스 삭제됨: {chosen}", lang=self._lang)
                    )
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _open_saved_report(self, item: Any = None) -> None:
        """Show the report picked in the list, or the first one."""
        names = [str(r["name"]) for r in self.db.list_saved("reports")]
        self._report_name = item.text() if item is not None else (names[0] if names else "")
        self._show_report()

    def _show_report(self) -> None:
        try:
            title, cols, rows = self._report_data(4)
        except Exception as exc:
            QMessageBox.warning(self, tr("Lỗi báo cáo", "Report Error", "보고서 오류", lang=self._lang), str(exc))
            return
        self.report_view.setHtml(self._report_html(title, cols, rows, dark=self._palette.is_dark))
        self.work_stack.setCurrentIndex(4)
        self._install_status_views(self._lang)

    def _report_data(self, page: int) -> tuple[str, list[str], list[list[Any]]]:
        """Title and rows for paper, taken from what this page of the window shows."""
        if page == 4:
            rep = next((r for r in self.db.list_saved("reports") if r["name"] == self._report_name), None)
            if rep is not None:
                return (str(rep["title"]), *self.db.read_sql(str(rep["source_sql"])))
        if page == 1 and self._last_sql_cols:
            return tr("KẾT QUẢ TRUY VẤN", "QUERY RESULT", "쿼리 결과", lang=self._lang), self._last_sql_cols, self._last_sql_rows
        table = self._cur_table
        if not table:
            raise UserFileError(tr("Chưa có bảng nào để in.", "There is no table to print.", "인쇄할 테이블이 없습니다.", lang=self._lang))
        title = tr(f"BÁO CÁO BẢNG {table}", f"TABLE {table}", f"{table} 테이블", lang=self._lang)
        return title, *self._table_rows()[::2]

    def _report_html(self, title: str, cols: list[str], rows: list[list[Any]], *, dark: bool = False) -> str:
        bg = "#26282C" if dark else "#FFFFFF"
        fg = "#F1F5F9" if dark else "#1F1F1F"
        alt = "#2F3238" if dark else "#FAF9F8"
        bdr = "#4B4E56" if dark else "#E1DFDD"
        sub = "#A3ACB9" if dark else "#605E5C"
        th_bg = "#4A2326" if dark else "#F3E8E8"
        th_fg = "#FECACA" if dark else "#7B2629"
        wide = len(cols) > 8
        ths = "".join(f"<th>{_html.escape(str(c))}</th>" for c in cols)
        trs = []
        for idx, row in enumerate(rows):
            row_bg = alt if idx % 2 else bg
            tds = []
            for v in row:
                cls = " style='text-align:right'" if isinstance(v, (int, float)) else ""
                tds.append(f"<td{cls}>{_html.escape(_shown(v))}</td>")
            trs.append(f"<tr style='background:{row_bg}'>{''.join(tds)}</tr>")
        return (
            f"<html><body style='background:{bg};color:{fg};font-family:Segoe UI,Arial,sans-serif;margin:18px'>"
            f"<div style='background:#8B1A87;color:#FFFFFF;padding:12px 16px;border-radius:4px'>"
            f"<div style='font-size:15pt;font-weight:700'>{_html.escape(title)}</div>"
            f"<div style='font-size:9pt;opacity:0.9;margin-top:2px'>{self._report_note(len(rows))}</div>"
            f"</div>"
            f"<table width='100%' cellspacing='0' cellpadding='{2 if wide else 6}' style='font-size:{7 if wide else 10}pt;border-collapse:collapse;margin-top:14px;border:1px solid {bdr}'>"
            f"<thead><tr style='background:{th_bg};color:{th_fg};text-align:left;border-bottom:2px solid #8B1A87'>{ths}</tr></thead>"
            f"{''.join(trs)}"
            f"</table>"
            f"<div style='margin-top:12px;font-size:8.5pt;color:{sub};text-align:right'>HMS-EDATA Report Engine</div>"
            f"</body></html>"
        )

    def print_pages(self, layout: QPageLayout, settings: dict[str, Any]) -> PrintPages:
        """What the window shows, always in light colours."""
        title, cols, rows = self._report_data(self.work_stack.currentIndex())
        return TablePages(layout, title, cols, rows, note=self._report_note(len(rows)), shown=_shown)

    def _report_note(self, count: int) -> str:
        generated = tr("Ngày lập", "Generated", "생성 일시", lang=self._lang)
        records = tr("Tổng số bản ghi", "Total records", "총 레코드", lang=self._lang)
        return f"{generated}: {_dt.datetime.now():%d/%m/%Y %H:%M}  |  {records}: {count}"

    def document_paper_mm(self) -> tuple[float, float]:
        """A4, lying for many columns."""
        try:
            wide = len(self._report_data(self.work_stack.currentIndex())[1]) > 8
        except Exception:
            wide = False
        return (297.0, 210.0) if wide else (210.0, 297.0)

    def _ribbon_actions(self) -> dict[str, Callable[[], object]]:
        """Buttons that call one function each; the longer ones are in the command function below."""
        return {
            **self._extra_actions(),
            "ax.sort_asc": self.sort_datasheet_column,
            "ax.sort_desc": lambda: self.sort_datasheet_column(desc=True),
            "ax.clear_filter": self.clear_selection_filter,
            "ax.dup_row": self.duplicate_selected_ds_row,
            "ax.find_replace": self._find_replace_table_dialog,
            "ax.crosstab": self._crosstab_dialog,
            "ax.integrity": self._integrity_dialog,
            "ax.documenter": self.open_database_documenter,
        }

    def _on_command(self, cmd_id: str) -> None:
        if (action := self._ribbon_actions().get(cmd_id)) is not None:
            action()
            return
        if cmd_id == "ax.save":
            self.save_document()
        elif cmd_id == "ax.datasheet":
            self.work_stack.setCurrentIndex(0)
            self.set_active_status_view("ds")
        elif cmd_id == "ax.design" and self._cur_table:
            self._open_design_view()
            self.set_active_status_view("design")
        elif cmd_id == "ax.add_row":
            self._add_row_dialog()
        elif cmd_id == "ax.refresh":
            self._refresh_from_file()
        elif cmd_id == "ax.sql":
            self.work_stack.setCurrentIndex(1)
            self.set_active_status_view("sql")
        elif cmd_id == "ax.run_sql":
            self.work_stack.setCurrentIndex(1)
            self.set_active_status_view("sql")
            self._exec_sql_box()
        elif cmd_id == "ax.form":
            self._open_form_view()
            self.set_active_status_view("form")
        elif cmd_id == "ax.report":
            self._open_saved_report()
            self.set_active_status_view("ds")
        elif cmd_id == "ax.relations":
            self.rel_canvas.update()
            self.work_stack.setCurrentIndex(3)
            self.set_active_status_view("rel")
        elif cmd_id == "ax.compact":
            res = self.db.compact_and_repair()
            self._refresh_objects()
            self.status_left.setText(
                tr(f"Nén & Sửa CSDL hoàn tất: {res}", f"Compact & Repair complete: {res}", f"압축 및 복구 완료: {res}", lang=self._lang)
            )
        elif cmd_id == "ax.export_xlsx" and self._cur_table:
            self._export_to(
                tr("Xuất Excel (.xlsx)", "Export Excel (.xlsx)", "Excel 내보내기 (.xlsx)", lang=self._lang),
                f"{self._cur_table}.xlsx",
                "Excel (*.xlsx)",
                lambda p: self.db.export_table_xlsx(self._cur_table, p),
            )
        elif cmd_id == "ax.export_csv" and self._cur_table:
            self._export_to(
                tr("Xuất CSV", "Export CSV", "CSV 내보내기", lang=self._lang),
                f"{self._cur_table}.csv",
                "CSV (*.csv)",
                lambda p: self.db.export_rows_to_csv(*self.db.execute_sql(f"SELECT * FROM {safe_ident(self._cur_table)}"), p),
            )
        elif cmd_id == "ax.export_json" and self._cur_table:
            self._export_to(
                tr("Xuất JSON (.json)", "Export JSON (.json)", "JSON 내보내기 (.json)", lang=self._lang),
                f"{self._cur_table}.json",
                "JSON (*.json)",
                lambda p: self.db.export_table_json(self._cur_table, p),
            )
        elif cmd_id == "ax.export_sql":
            self._export_to(
                tr("Xuất toàn bộ CSDL ra kịch bản SQL (.sql)", "Export Database SQL Dump (.sql)", "SQL 덤프 내보내기 (.sql)", lang=self._lang),
                "database_dump.sql",
                "SQL Script (*.sql)",
                self.db.export_sql_dump,
            )
        elif cmd_id == "ax.import_json":
            self._import_table(tr("Nhập JSON vào Bảng", "Import JSON to Table", "JSON 테이블 가져오기", lang=self._lang), "JSON (*.json)")
        elif cmd_id == "ax.import_xlsx":
            self._import_table(
                tr("Nhập Excel/CSV vào Bảng", "Import Excel/CSV to Table", "Excel/CSV 테이블 가져오기", lang=self._lang),
                tr("Bảng (*.xlsx *.csv)", "Tables (*.xlsx *.csv)", "테이블 (*.xlsx *.csv)", lang=self._lang),
            )
        elif cmd_id == "ax.import_sql":
            self._import_sql()
        elif cmd_id == "ax.new_table":
            self._new_table_dialog()
        elif cmd_id == "ax.export_pdf":
            self.export_pdf_dialog()

    def _export_to(self, title: str, name: str, kinds: str, write: Callable[[Path], int]) -> None:
        chosen, _ = QFileDialog.getSaveFileName(self, title, name, kinds)
        if not chosen:
            return
        path = Path(chosen)
        self.status_left.clear()
        try:
            count = write(path)
        except Exception as exc:
            self._report_file_error(tr("CHƯA XUẤT ĐƯỢC tệp", "The file was NOT EXPORTED", "파일을 내보내지 못했습니다", lang=self._lang), path, exc)
            return
        self.status_left.setText(tr(f"Đã xuất {count} dòng ra {path.name}", f"Exported {count} row(s) to {path.name}", f"{path.name}에 {count}행 내보냄", lang=self._lang))

    def _import_table(self, title: str, kinds: str) -> None:
        """Import a file into a table named after it. A table that is there already is never lost without asking."""
        chosen, _ = QFileDialog.getOpenFileName(self, title, "", kinds)
        if not chosen:
            return
        path = Path(chosen)
        table = path.stem.strip() or "ImportedTable"
        append = False
        existing = {t.casefold(): t for t in self.db.list_tables()}
        if table.casefold() in existing:
            table = existing[table.casefold()]
            n = 2
            while f"{table}_{n}".casefold() in existing:
                n += 1
            ways = [
                tr(f"Tạo bảng mới '{table}_{n}'", f"Create a new table '{table}_{n}'", f"새 테이블 '{table}_{n}' 만들기", lang=self._lang),
                tr(f"Thêm vào cuối bảng '{table}'", f"Add to the end of '{table}'", f"'{table}' 끝에 추가", lang=self._lang),
                tr(f"Xóa bảng '{table}' cũ và thay bằng tệp này", f"Delete the old '{table}' and use this file", f"기존 '{table}'을(를) 삭제하고 이 파일로 바꾸기", lang=self._lang),
            ]
            way, ok = QInputDialog.getItem(
                self,
                title,
                tr(f"Bảng '{table}' đã có. Bạn muốn làm gì?", f"Table '{table}' exists. What do you want to do?", f"'{table}' 테이블이 이미 있습니다. 어떻게 할까요?", lang=self._lang),
                ways,
                0,
                False,
            )
            if not ok or way not in ways:
                return
            append = way == ways[1]
            if way == ways[0]:
                table = f"{table}_{n}"
        try:
            read = self.db.import_json_table if path.suffix.lower() == ".json" else self.db.import_xlsx_or_csv
            count = read(path, table, append=append)
        except Exception as exc:
            self._report_file_error(tr("CHƯA NHẬP ĐƯỢC tệp", "The file was NOT IMPORTED", "파일을 가져오지 못했습니다", lang=self._lang), path, exc)
            return
        if table in self.db.list_tables():
            self._ds_sel_filter = None
            self._cur_table = table
        self._refresh_objects()
        self.status_left.setText(tr(f"Đã nhập {count} dòng vào bảng {table}", f"Imported {count} rows into {table}", f"{table}에 {count}행 가져옴", lang=self._lang))

    def _import_sql(self) -> None:
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            tr("Nhập kịch bản SQL (.sql)", "Import SQL Script (.sql)", "SQL 스크립트 가져오기 (.sql)", lang=self._lang),
            "",
            "SQL Script (*.sql)",
        )
        if not chosen or not self._finish_typing():
            return
        path = Path(chosen)
        self._notice_changes()
        # A new database only has the sample tables, which would be in the way of a backup made from it
        untouched = self._current_path is None and self._recovered_from is None and not self._dirty
        db = AxessDatabase(seed=False) if untouched else self.db
        try:
            count = db.import_sql_script(path)
        except Exception as exc:
            if db is not self.db:
                db.close()
            elif not self._dirty:
                self._saved_mark = self.db.change_mark()  # everything was undone
            self._report_file_error(tr("CHƯA NHẬP ĐƯỢC tệp", "The file was NOT IMPORTED", "파일을 가져오지 못했습니다", lang=self._lang), path, exc)
            return
        if db is not self.db:
            self._show_database(db)
            self.set_dirty(True)
        self._refresh_objects()
        self.status_left.setText(tr(f"Đã thực thi {count} lệnh từ {path.name}", f"Executed {count} SQL statement(s) from {path.name}", f"{path.name}에서 SQL {count}개 실행됨", lang=self._lang))

    def _new_table_dialog(self) -> None:
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Thiết kế Bảng mới — HMS-EDATA", "Create New Table — HMS-EDATA", "새 테이블 만들기 — HMS-EDATA", lang=l))
        dlg.resize(520, 340)
        vl = QVBoxLayout(dlg)
        fl = QFormLayout()
        tname_in = QLineEdit("NhanVien", dlg)
        fl.addRow(tr("Tên bảng:", "Table Name:", "테이블 이름:", lang=l), tname_in)
        vl.addLayout(fl)

        grid = QTableWidget(3, 3, dlg)
        grid.setHorizontalHeaderLabels([
            tr("Tên cột", "Column Name", "열 이름", lang=l),
            tr("Kiểu dữ liệu", "Data Type", "데이터 형식", lang=l),
            tr("Ràng buộc", "Constraint", "제약 조건", lang=l),
        ])
        defaults = [
            ("ID", "INTEGER", "PRIMARY KEY AUTOINCREMENT"),
            ("Ten", "TEXT", "NOT NULL"),
            ("GhiChu", "TEXT", "DEFAULT ''"),
        ]
        for ri, (cn, ct, cc) in enumerate(defaults):
            grid.setItem(ri, 0, QTableWidgetItem(cn))
            cb = QComboBox(grid)
            cb.addItems(["INTEGER", "TEXT", "REAL", "NUMERIC", "DATE"])
            cb.setCurrentText(ct)
            grid.setCellWidget(ri, 1, cb)
            grid.setItem(ri, 2, QTableWidgetItem(cc))
        grid.horizontalHeader().setStretchLastSection(True)
        vl.addWidget(grid, 1)

        crow = QHBoxLayout()
        b_add = QPushButton(tr("+ Thêm cột", "+ Add Column", "+ 열 추가", lang=l), dlg)
        b_del = QPushButton(tr("- Xóa cột", "- Remove Column", "- 열 삭제", lang=l), dlg)
        b_ok = QPushButton(tr("Tạo bảng", "Create Table", "테이블 만들기", lang=l), dlg)
        b_ok.setProperty("accent", True)

        def _add_col_row() -> None:
            r = grid.rowCount()
            grid.insertRow(r)
            grid.setItem(r, 0, QTableWidgetItem(f"Cot{r + 1}"))
            cb = QComboBox(grid)
            cb.addItems(["TEXT", "INTEGER", "REAL", "NUMERIC", "DATE"])
            grid.setCellWidget(r, 1, cb)
            grid.setItem(r, 2, QTableWidgetItem("DEFAULT ''"))

        b_add.clicked.connect(_add_col_row)
        b_del.clicked.connect(lambda: grid.removeRow(grid.currentRow() if grid.currentRow() >= 0 else grid.rowCount() - 1) if grid.rowCount() > 1 else None)
        crow.addWidget(b_add)
        crow.addWidget(b_del)
        crow.addStretch(1)
        crow.addWidget(b_ok)
        vl.addLayout(crow)

        def _create() -> bool:
            cols_spec: list[tuple[str, str]] = []
            for r in range(grid.rowCount()):
                cname = (grid.item(r, 0).text() if grid.item(r, 0) else "").strip()
                cb_w = grid.cellWidget(r, 1)
                ctype = cb_w.currentText() if isinstance(cb_w, QComboBox) else "TEXT"
                extra = (grid.item(r, 2).text() if grid.item(r, 2) else "").strip()
                if cname:
                    cols_spec.append((cname, f"{ctype} {extra}".strip()))
            if not cols_spec:
                return False
            try:
                self.db.create_table(tname_in.text().strip(), cols_spec)
                self._cur_table = tname_in.text().strip()
                self._refresh_objects()
                self.set_dirty(True)
                return True
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))
                return False

        self._run_dialog(dlg, b_ok, _create)

    def _create_relationship_dialog(self) -> None:
        tables = self.db.list_tables()
        if len(tables) < 2:
            QMessageBox.information(
                self,
                "HMS-EDATA",
                tr("Cần ít nhất 2 bảng để tạo quan hệ khóa ngoại.", "At least 2 tables are required to create a relationship.", "관계를 만들려면 최소 2개의 테이블이 필요합니다.", lang=self._lang),
            )
            return
        l = self._lang
        dlg = QDialog(self)
        dlg.setWindowTitle(tr("Tạo Quan hệ Khóa ngoại (1-n)", "Create Foreign Key Relationship (1-to-Many)", "외래 키 관계 만들기 (1:다)", lang=l))
        fl = QFormLayout(dlg)
        cb_child = QComboBox(dlg)
        cb_child.addItems(tables)
        cb_ccol = QComboBox(dlg)
        cb_parent = QComboBox(dlg)
        cb_parent.addItems(tables)
        if len(tables) > 1:
            cb_parent.setCurrentIndex(1)
        cb_pcol = QComboBox(dlg)

        def _sync_cols(tcombo: QComboBox, ccombo: QComboBox) -> None:
            ccombo.clear()
            t = tcombo.currentText()
            if t:
                ccombo.addItems([str(c["name"]) for c in self.db.table_columns(t)])

        cb_child.currentTextChanged.connect(lambda _t: _sync_cols(cb_child, cb_ccol))
        cb_parent.currentTextChanged.connect(lambda _t: _sync_cols(cb_parent, cb_pcol))
        _sync_cols(cb_child, cb_ccol)
        _sync_cols(cb_parent, cb_pcol)
        fl.addRow(tr("Bảng con (∞):", "Child Table (∞):", "하위 테이블 (∞):", lang=l), cb_child)
        fl.addRow(tr("Cột khóa ngoại:", "Foreign Key Column:", "외래 키 열:", lang=l), cb_ccol)
        fl.addRow(tr("Bảng cha (1):", "Parent Table (1):", "상위 테이블 (1):", lang=l), cb_parent)
        fl.addRow(tr("Cột tham chiếu (PK):", "Referenced Column (PK):", "참조 열 (PK):", lang=l), cb_pcol)
        ok = QPushButton(tr("Tạo quan hệ FK", "Create FK Relationship", "FK 관계 만들기", lang=l), dlg)
        ok.setProperty("accent", True)
        ok.clicked.connect(dlg.accept)
        fl.addRow(ok)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            try:
                self.db.add_foreign_key(cb_child.currentText(), cb_ccol.currentText(), cb_parent.currentText(), cb_pcol.currentText())
                self.rel_canvas.update()
                self.set_dirty(True)
                self.status_left.setText(
                    tr(
                        f"Đã liên kết {cb_child.currentText()}.{cb_ccol.currentText()} → {cb_parent.currentText()}.{cb_pcol.currentText()}",
                        f"Linked {cb_child.currentText()}.{cb_ccol.currentText()} → {cb_parent.currentText()}.{cb_pcol.currentText()}",
                        f"{cb_child.currentText()}.{cb_ccol.currentText()} → {cb_parent.currentText()}.{cb_pcol.currentText()} 연결됨",
                        lang=l,
                    )
                )
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    def _delete_relationship_dialog(self) -> None:
        fks = self.db.list_relationships()
        l = self._lang
        if not fks:
            QMessageBox.information(
                self,
                "HMS-EDATA",
                tr("Chưa có quan hệ khóa ngoại nào để xóa.", "No foreign key relationships exist to delete.", "삭제할 외래 키 관계가 없습니다.", lang=l),
            )
            return
        labels = [f"{fk['from_table']}.{fk['from_col']} → {fk['to_table']}.{fk['to_col']}" for fk in fks]
        choice, ok = QInputDialog.getItem(
            self,
            tr("Xóa Quan hệ Khóa ngoại", "Delete Foreign Key Relationship", "외래 키 관계 삭제", lang=l),
            tr("Chọn quan hệ cần xóa:", "Select relationship to delete:", "삭제할 관계 선택:", lang=l),
            labels,
            0,
            False,
        )
        if ok and choice in labels:
            fk = fks[labels.index(choice)]
            try:
                if self.db.drop_foreign_key(fk["from_table"], fk["from_col"], fk["to_table"], fk["to_col"]):
                    self.rel_canvas.update()
                    self.set_dirty(True)
                    self.status_left.setText(tr(f"Đã xóa quan hệ {choice}", f"Deleted relationship {choice}", f"관계 삭제됨: {choice}", lang=l))
            except Exception as exc:
                QMessageBox.warning(self, "HMS-EDATA", str(exc))

    # The document: a working copy in self.db, read from the file when it is opened and written by Save

    def on_new_template(self, template_id: str) -> None:
        _ = template_id
        self._show_database(AxessDatabase())

    def on_load_file(self, path: Path) -> None:
        stamp = file_stamp(path)
        self._show_database(AxessDatabase(load_from=path))
        self._file_stamp = stamp

    def _show_database(self, db: AxessDatabase) -> None:
        """Put ``db`` in the window. If it cannot be shown, the window keeps the one it has."""
        old, old_table, old_mark = self.db, self._cur_table, self._saved_mark
        self._form_inputs.clear()
        self._ds_sel_filter = None
        self.ds_filter_in.blockSignals(True)
        self.ds_filter_in.clear()
        self.ds_filter_in.blockSignals(False)
        self._ds_sort_col = ""
        self._grid_limit = _GRID_ROWS
        try:
            self.db = db
            self._saved_mark = db.change_mark()
            tables = db.list_tables()
            self._cur_table = old_table if old_table in tables else (tables[0] if tables else "")
            self._refresh_objects()
        except BaseException:
            self.db, self._cur_table, self._saved_mark = old, old_table, old_mark
            db.close()
            self._refresh_objects()
            if self.work_stack.currentIndex() == 2:
                self._open_form_view()
            raise
        old.close()
        self._form_table = ""
        self._form_rows, self._form_rowids, self._form_idx = [], [], 0
        self._report_name = ""
        self.report_view.clear()
        self._populate_grid(self.sql_result, [], [])
        self.subds_panel.hide()
        self.work_stack.setCurrentIndex(0)
        self._install_status_views(self._lang)

    def _refresh_from_file(self) -> None:
        """Refresh also shows what others saved in the file, unless there are own changes to lose."""
        if not self._finish_typing():
            return
        self._notice_changes()
        path = self._current_path
        if path is not None and not self._dirty and path.is_file() and file_stamp(path) != self._file_stamp:
            page = self.work_stack.currentIndex()
            try:
                self.on_load_file(path)
            except Exception as exc:
                self._report_file_error(tr("Không mở được tệp", "The file cannot be opened", "파일을 열 수 없습니다", lang=self._lang), path, exc)
                return
            self.set_dirty(False)
            self.work_stack.setCurrentIndex(page if page in (1, 3) else 0)
            return
        self._refresh_objects()

    def on_save_file(self, path: Path) -> bool | None:
        if not self._finish_typing():
            return False
        if path == self._current_path and path.is_file() and file_stamp(path) != self._file_stamp:
            # Two people may have the same file open: the later one must not silently undo the earlier one's work
            question = tr(
                f"'{path.name}' đã được người hoặc chương trình khác sửa sau khi bạn mở.\n"
                "Ghi đè và bỏ các thay đổi của họ? (Chọn 'Không' rồi dùng 'Lưu thành...' để giữ cả hai.)",
                f"'{path.name}' was changed by someone else after you opened it.\n"
                "Overwrite it and lose their changes? (Choose 'No' and use 'Save As...' to keep both.)",
                f"'{path.name}'을(를) 연 뒤 다른 사용자나 프로그램이 변경했습니다.\n"
                "덮어쓰고 그 변경 내용을 버릴까요? (둘 다 유지하려면 '아니요'를 누르고 '다른 이름으로 저장...'을 사용하세요.)",
                lang=self._lang,
            )
            if not self._is_interactive() or not self._ask(question):
                return False
        self.db.save_to_path(path)
        self._file_stamp = file_stamp(path)
        return None

    def write_recovery_copy(self, path: Path) -> None:
        self.db.save_to_path(path)

    def perform_autorecover_snapshot(self) -> Path | None:
        self._notice_changes()
        return super().perform_autorecover_snapshot()

    def confirm_close_if_dirty(self, *, force_prompt: bool = False) -> bool:
        if self._closed:
            return True
        if not self._finish_typing():
            return False
        self._notice_changes()
        return super().confirm_close_if_dirty(force_prompt=force_prompt)

    def on_export_pdf(self, path: Path) -> None:
        self._fill_print_settings()
        self.write_pages_pdf(path)

    # ── Round 18 Access 16 Wizards (Query Plan, Find Duplicates, Find Unmatched) ──

    def analyze_query_plan(self, sql_text: str) -> dict[str, Any]:
        """Analyze a SQL query via SQLite EXPLAIN QUERY PLAN and report index recommendations."""
        plan = self.db.explain_query_plan(sql_text)
        n_scans = len(plan["full_table_scans"])
        self.status_left.setText(f"EXPLAIN QUERY PLAN: {len(plan['steps'])} steps ({n_scans} full scan)")
        return plan

    def run_find_duplicates(self, table: str, cols: list[str]) -> tuple[list[str], list[list[Any]]]:
        """Run Access 16 Find Duplicates wizard and populate the query result grid."""
        headers, rows = self.db.find_duplicates(table, cols)
        self._populate_query_grid(headers, rows)
        self.status_left.setText(f"Find Duplicates ({table}): {len(rows)} duplicate group(s)")
        return headers, rows

    def run_find_unmatched(
        self,
        left_table: str,
        left_col: str,
        right_table: str,
        right_col: str,
    ) -> tuple[list[str], list[list[Any]]]:
        """Run Access 16 Find Unmatched wizard and populate the query result grid."""
        headers, rows = self.db.find_unmatched(left_table, left_col, right_table, right_col)
        self._populate_query_grid(headers, rows)
        self.status_left.setText(f"Find Unmatched ({left_table} ⊄ {right_table}): {len(rows)} row(s)")
        return headers, rows

    def _populate_query_grid(self, headers: list[str], rows: list[list[Any]]) -> None:
        self._last_sql_cols, self._last_sql_rows = list(headers), [list(r) for r in rows]
        self.sql_result.horizontalHeader().setSortIndicatorShown(False)
        self.sql_result.clear()
        self.sql_result.setColumnCount(len(headers))
        self.sql_result.setHorizontalHeaderLabels([str(h) for h in headers])
        self.sql_result.setRowCount(len(rows))
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                self.sql_result.setItem(ri, ci, QTableWidgetItem("" if val is None else str(val)))
        self.sql_result.resizeColumnsToContents()
        for ci in range(len(headers)):
            if self.sql_result.columnWidth(ci) < 130:
                self.sql_result.setColumnWidth(ci, 130)
        if hasattr(self, "work_stack"):
            self.work_stack.setCurrentIndex(1)

    # ── Round 19 Access 16 Parity: Schema Diff, Action Query Preview & HTML Report ──

    def compare_tables(self, table_a: str, table_b: str) -> dict[str, Any]:
        """Compare schema & record counts between two tables and show diff summary in query grid."""
        diff = self.db.compare_tables(table_a, table_b)
        rows = [
            ["Added Columns", ", ".join(diff["added_columns"]) or "(None)"],
            ["Removed Columns", ", ".join(diff["removed_columns"]) or "(None)"],
            ["Type Changes", "; ".join(f"{t['column']}: {t['type_a']}→{t['type_b']}" for t in diff["type_changes"]) or "(None)"],
            ["Row Count Delta", f"{diff['count_a']} → {diff['count_b']} ({diff['row_delta']:+d})"],
        ]
        self._populate_query_grid(["Metric", "Comparison Result"], rows)
        self.status_left.setText(f"Schema Diff {table_a} vs {table_b}: Δrows={diff['row_delta']:+d}")
        return diff

    def preview_action_query(
        self,
        table: str,
        where_clause: str,
        *,
        params: tuple[Any, ...] = (),
    ) -> dict[str, Any]:
        """Dry-run preview of rows matched by a WHERE filter before running UPDATE/DELETE."""
        res = self.db.preview_action_query(table, where_clause, params=params)
        self._populate_query_grid(res["columns"], res["sample_rows"])
        self.status_left.setText(f"Action Preview ({table}): {res['matched_rows']} row(s) matched")
        return res

    def export_query_html(self, sql_text: str, dest: str | Path, *, title: str = "") -> Path:
        """Export SQL query results to a standalone styled UTF-8 HTML report."""
        out = self.db.export_query_html(sql_text, Path(dest), title=title)
        self.status_left.setText(f"Exported HTML report -> {out.name}")
        return out

    # ── Round 20 Access 16 Parity: Audit Trail Triggers, Make-Table Query & Multi-Sheet XLSX ──

    def enable_audit_trail(self, table: str) -> list[str]:
        """Enable SQLite INSERT/UPDATE/DELETE audit-log triggers on ``table``."""
        trgs = self.db.enable_audit_trail(table)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Audit Trail ON: {table} ({len(trgs)} triggers)")
        return trgs

    def list_audit_log(self, table: str | None = None, *, limit: int = 100) -> list[dict[str, Any]]:
        entries = self.db.list_audit_log(table=table, limit=limit)
        rows = [[e["id"], e["table_name"], e["action"], e["row_id"], e["changed_at"], e["details"]] for e in entries]
        self._populate_query_grid(["ID", "Table", "Action", "RowID", "Timestamp", "Details"], rows)
        self.status_left.setText(f"Audit Log: {len(entries)} event(s)")
        return entries

    def make_table_from_query(self, sql_text: str, target_table: str) -> int:
        cnt = self.db.make_table_from_query(sql_text, target_table)
        self._cur_table = target_table
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Make-Table '{target_table}': {cnt} row(s)")
        return cnt

    def export_all_tables_xlsx(self, dest: str | Path) -> dict[str, int]:
        counts = self.db.export_all_tables_xlsx(Path(dest))
        self.status_left.setText(f"Exported {len(counts)} table(s) -> {Path(dest).name}")
        return counts

    # ── Round 21 Access 16 Parity: FTS5 Full-Text Search, SQL Macros & Verified SHA-256 Backup Snapshots ──

    def enable_fts_search(self, table: str, cols: list[str] | None = None) -> str:
        fts = self.db.enable_fts_search(table, cols=cols)
        self.set_dirty(True)
        self.status_left.setText(f"FTS5 Index ready: {fts}")
        return fts

    def search_fts(self, table: str, query: str, *, limit: int = 100) -> tuple[list[str], list[list[Any]]]:
        headers, rows = self.db.search_fts(table, query, limit=limit)
        self._populate_query_grid(headers, rows)
        self.status_left.setText(f"FTS5 Search ({table}): {len(rows)} match(es) for '{query}'")
        return headers, rows

    def save_macro(self, name: str, steps: list[str]) -> str:
        saved = self.db.save_macro(name, steps)
        self.set_dirty(True)
        self.status_left.setText(f"Saved SQL Macro '{saved}' ({len(steps)} steps)")
        return saved

    def list_macros(self) -> list[dict[str, Any]]:
        return self.db.list_macros()

    def run_macro(self, name: str) -> dict[str, Any]:
        res = self.db.run_macro(name)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Macro '{name}': {res['steps_executed']} steps, {res['rows_affected']} rows affected")
        return res

    def create_backup_snapshot(self, dest_dir: str | Path, *, label: str = "backup") -> dict[str, Any]:
        res = self.db.create_backup_snapshot(Path(dest_dir), label=label)
        self.status_left.setText(f"Backup snapshot -> {Path(res['path']).name} (SHA256:{res['sha256'][:10]})")
        return res

    def restore_backup_snapshot(self, snap_path: str | Path) -> dict[str, Any]:
        res = self.db.restore_backup_snapshot(Path(snap_path))
        tables = self.db.list_tables()
        self._cur_table = tables[0] if tables else ""
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Restored snapshot -> {Path(snap_path).name}")
        return res

    # ── Round 22 Access 16 Parity: Validation Rules, Object Dependencies & Schema Diff ──

    def set_validation_rule(self, table: str, column: str, rule_expr: str, error_message: str = "") -> dict[str, str]:
        res = self.db.set_validation_rule(table, column, rule_expr, error_message)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Validation Rule: {table}.{column} ({rule_expr})")
        return res

    def list_validation_rules(self, table: str | None = None) -> list[dict[str, str]]:
        return self.db.list_validation_rules(table)

    def validate_table_rows(self, table: str) -> list[dict[str, Any]]:
        viols = self.db.validate_table_rows(table)
        self.status_left.setText(f"Validated '{table}': {len(viols)} violation(s)")
        return viols

    def get_object_dependencies(self, object_name: str) -> dict[str, Any]:
        deps = self.db.get_object_dependencies(object_name)
        self.status_left.setText(f"Dependencies for '{object_name}': {deps['total_dependents']} object(s)")
        return deps

    def compare_database_schemas(self, other_db_path: str | Path) -> dict[str, Any]:
        return self.db.compare_database_schemas(Path(other_db_path))

    # ── Round 23 Access 16 Parity: Crosstab Pivot Report, Referential Integrity Audit & Data Dictionary ──

    def run_crosstab_pivot_report(
        self,
        table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
    ) -> dict[str, Any]:
        """Run parameterized CASE-WHEN Crosstab with Total column & structured report payload."""
        res = self.db.run_crosstab_query(table, row_col, pivot_col, value_col, agg=agg)
        self._populate_query_grid(res["headers"], res["rows"])
        self.status_left.setText(f"Crosstab '{table}': {len(res['rows'])} row(s) x {len(res['pivot_values'])} pivot col(s)")
        return res

    def audit_referential_integrity(self) -> dict[str, Any]:
        res = self.db.audit_referential_integrity()
        self.status_left.setText(f"RI Audit: healthy={res['healthy']} ({res['violation_count']} violation(s))")
        return res

    def generate_data_dictionary(self, fmt: str = "markdown") -> str:
        return self.db.generate_data_dictionary(fmt=fmt)

    # ── Round 24 Access 16 Parity: Parameterized Queries, Table Normalizer & Frontend/Backend Splitter ──

    def extract_query_parameters(self, sql_text: str) -> list[str]:
        return self.db.extract_query_parameters(sql_text)

    def execute_parameterized_query(
        self,
        sql_text: str,
        param_values: dict[str, Any] | None = None,
    ) -> tuple[list[str], list[list[Any]]]:
        headers, rows = self.db.execute_parameterized_query(sql_text, param_values)
        self._populate_query_grid(headers, rows)
        self.status_left.setText(f"Parameterized Query: {len(rows)} row(s)")
        return headers, rows

    def analyze_table_normalization(self, table: str) -> dict[str, Any]:
        res = self.db.analyze_table_normalization(table)
        self.status_left.setText(f"Table Analyzer '{table}': {len(res['recommended_extractions'])} suggestion(s)")
        return res

    def normalize_extract_lookup_table(
        self,
        table: str,
        cols: list[str],
        lookup_table: str,
        fk_col: str,
    ) -> dict[str, Any]:
        res = self.db.normalize_extract_lookup_table(table, cols, lookup_table, fk_col)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Normalized '{table}' -> '{lookup_table}' ({res['lookup_rows']} lookup rows)")
        return res

    def split_database_frontend_backend(self, backend_path: str | Path, *, alias: str = "be_data") -> dict[str, Any]:
        res = self.db.split_database_frontend_backend(backend_path, alias=alias)
        self.set_dirty(True)
        self.status_left.setText(f"Split DB -> {Path(res['backend_path']).name} ({len(res['exported_tables'])} tables)")
        return res

    def attach_linked_backend(self, backend_path: str | Path, alias: str = "backend") -> list[dict[str, Any]]:
        res = self.db.attach_linked_backend(backend_path, alias=alias)
        self.status_left.setText(f"Attached linked backend '{alias}' ({len(res)} tables)")
        return res

    def list_linked_tables(self) -> list[dict[str, Any]]:
        return self.db.list_linked_tables()

    # ── Round 25 Access 16 Parity: Calculated Columns, Input Masks, Lookup Fields & Grouped Reports ──

    def add_calculated_column(
        self,
        table: str,
        col_name: str,
        expression: str,
        col_type: str = "REAL",
    ) -> dict[str, str]:
        res = self.db.add_calculated_column(table, col_name, expression, col_type=col_type)
        self._refresh_objects()
        self.set_dirty(True)
        self.status_left.setText(f"Calculated column '{col_name}' added to '{table}'")
        return res

    def set_field_input_mask(self, table: str, column: str, mask_pattern: str, placeholder: str = "_") -> dict[str, str]:
        res = self.db.set_field_input_mask(table, column, mask_pattern, placeholder=placeholder)
        self.set_dirty(True)
        self.status_left.setText(f"Input Mask set on {table}.{column}: {mask_pattern}")
        return res

    def list_input_masks(self, table: str | None = None) -> list[dict[str, str]]:
        return self.db.list_input_masks(table=table)

    def apply_input_mask(self, mask_pattern: str, raw_value: str) -> str:
        return self.db.apply_input_mask(mask_pattern, raw_value)

    def validate_input_mask(self, mask_pattern: str, value: str) -> bool:
        return self.db.validate_input_mask(mask_pattern, value)

    def set_lookup_field(
        self,
        table: str,
        column: str,
        source_type: str,
        source_ref: str,
        *,
        bound_col: str = "id",
        display_col: str = "name",
    ) -> dict[str, str]:
        res = self.db.set_lookup_field(table, column, source_type, source_ref, bound_col=bound_col, display_col=display_col)
        self.set_dirty(True)
        self.status_left.setText(f"Lookup field set on {table}.{column}")
        return res

    def list_lookup_fields(self, table: str | None = None) -> list[dict[str, str]]:
        return self.db.list_lookup_fields(table=table)

    def resolve_lookup_display(self, table: str, column: str, raw_val: Any) -> str:
        return self.db.resolve_lookup_display(table, column, raw_val)

    def generate_grouped_report(self, table: str, group_by: str, agg_column: str, *, title: str = "") -> dict[str, Any]:
        res = self.db.generate_grouped_report(table, group_by, agg_column, title=title)
        if hasattr(self, "report_view"):
            self.report_view.setHtml(res["html"])
        self.status_left.setText(f"Grouped Report: {len(res['groups'])} group(s), total={res['grand_total']:.2f}")
        return res

    # ── Round 26 Access 16 Wrappers ──────────────────────────────────────

    def save_transfer_spec(self, name: str, table: str, **kwargs: Any) -> dict[str, Any]:
        res = self.db.save_transfer_spec(name, table, **kwargs)
        self.set_dirty(True)
        return res

    def list_transfer_specs(self) -> list[dict[str, Any]]:
        return self.db.list_transfer_specs()

    def run_transfer_spec(self, name: str, file_path: str | Path) -> dict[str, Any]:
        res = self.db.run_transfer_spec(name, file_path)
        if res.get("direction") == "import":
            self._refresh_objects()
            self.set_dirty(True)
        self.status_left.setText(f"Transfer '{name}' ({res['direction']}): {res['row_count']} row(s)")
        return res

    def profile_query_performance(self, sql: str) -> dict[str, Any]:
        res = self.db.profile_query_performance(sql)
        self.status_left.setText(f"Query profiled: {res['elapsed_ms']}ms ({len(res['index_recommendations'])} index hint(s))")
        return res

    def capture_table_snapshot(self, table: str, label: str, *, key_column: str = "id") -> dict[str, Any]:
        res = self.db.capture_table_snapshot(table, label, key_column=key_column)
        self.set_dirty(True)
        return res

    def list_table_snapshots(self, table: str | None = None) -> list[dict[str, Any]]:
        return self.db.list_table_snapshots(table=table)

    def diff_table_snapshots(self, table: str, label_before: str, label_after: str) -> dict[str, Any]:
        return self.db.diff_table_snapshots(table, label_before, label_after)

    def save_switchboard_item(self, label: str, target_type: str, target_name: str, *, sort_order: int = 0) -> dict[str, Any]:
        res = self.db.save_switchboard_item(label, target_type, target_name, sort_order=sort_order)
        self.set_dirty(True)
        return res

    def list_switchboard_items(self) -> list[dict[str, Any]]:
        return self.db.list_switchboard_items()

    def delete_switchboard_item(self, label: str) -> bool:
        ok = self.db.delete_switchboard_item(label)
        if ok:
            self.set_dirty(True)
        return ok

    # ── Round 27 Access 16 Wrappers ──────────────────────────────────────

    def generate_database_documentation(self, **kwargs: Any) -> dict[str, Any]:
        res = self.db.generate_database_documentation(**kwargs)
        self.status_left.setText(f"Documented {res['table_count']} table(s), {res['view_count']} view(s)")
        return res

    def find_duplicate_records(self, table: str, columns: list[str]) -> dict[str, Any]:
        return self.db.find_duplicate_records(table, columns)

    def find_unmatched_records(self, left_table: str, right_table: str, left_col: str, right_col: str) -> dict[str, Any]:
        return self.db.find_unmatched_records(left_table, right_table, left_col, right_col)

    def save_parameter_query(self, name: str, sql_template: str, param_defs: list[dict[str, Any]] | None = None, **kwargs: Any) -> dict[str, Any]:
        res = self.db.save_parameter_query(name, sql_template, param_defs=param_defs, **kwargs)
        self.set_dirty(True)
        return res

    def list_parameter_queries(self) -> list[dict[str, Any]]:
        return self.db.list_parameter_queries()

    def run_parameter_query(self, name: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        return self.db.run_parameter_query(name, params=params)

    # ── Round 28 Access Pro Parity Wrappers ──

    def add_table_check_rule(self, table: str, rule_name: str, sql_predicate: str, message: str = "") -> dict[str, Any]:
        res = self.db.add_table_check_rule(table, rule_name, sql_predicate, message=message)
        self.set_dirty(True)
        return res

    def list_table_check_rules(self, table: str | None = None) -> list[dict[str, Any]]:
        return self.db.list_table_check_rules(table=table)

    def evaluate_table_check_rules(self, table: str) -> dict[str, Any]:
        return self.db.evaluate_table_check_rules(table)

    def build_pivot_cube(self, table: str, row_field: str, col_field: str, value_field: str, agg: str = "SUM") -> dict[str, Any]:
        return self.db.build_pivot_cube(table, row_field, col_field, value_field, agg=agg)

    def trace_column_impact(self, table: str, column: str) -> dict[str, Any]:
        return self.db.trace_column_impact(table, column)

    def generate_synthetic_rows(self, table: str, count: int = 10, seed: int = 42) -> dict[str, Any]:
        res = self.db.generate_synthetic_rows(table, count=count, seed=seed)
        if res.get("inserted"):
            self.set_dirty(True)
            self._refresh_objects()
        return res

    # ── Round 29 Access Pro Parity Wrappers ──

    def enable_row_versioning(self, table: str, *, pk_column: str = "id", snapshot_existing: bool = True) -> dict[str, Any]:
        res = self.db.enable_row_versioning(table, pk_column=pk_column, snapshot_existing=snapshot_existing)
        self.set_dirty(True)
        return res

    def get_row_change_history(self, table: str, pk_value: Any) -> list[dict[str, Any]]:
        return self.db.get_row_change_history(table, pk_value)

    def rollback_row_to_version(self, table: str, version_id: int) -> dict[str, Any]:
        res = self.db.rollback_row_to_version(table, version_id)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def infer_and_import_typed_csv(self, csv_path: str | Path, table_name: str, *, delimiter: str = ",") -> dict[str, Any]:
        res = self.db.infer_and_import_typed_csv(csv_path, table_name, delimiter=delimiter)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def profile_table_data_quality(self, table: str) -> dict[str, Any]:
        return self.db.profile_table_data_quality(table)

    def export_erd_diagram(self, *, dest_svg: str | Path | None = None, dest_html: str | Path | None = None) -> dict[str, Any]:
        return self.db.export_erd_diagram(dest_svg=dest_svg, dest_html=dest_html)

    # ── Round 30 Access Pro Parity Wrappers ──

    def generate_schema_migration_diff(self, target_db_path: str | Path) -> dict[str, Any]:
        return self.db.generate_schema_migration_diff(target_db_path)

    def create_upsert_staging_merge(self, target_table: str, rows: list[dict[str, Any]], key_columns: list[str]) -> dict[str, int]:
        res = self.db.create_upsert_staging_merge(target_table, rows, key_columns)
        if res.get("inserted") or res.get("updated"):
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def export_json_schema_bundle(self, dest_json: str | Path) -> dict[str, Any]:
        return self.db.export_json_schema_bundle(dest_json)

    def import_json_schema_bundle(self, src_json: str | Path, *, replace_existing: bool = False) -> dict[str, Any]:
        res = self.db.import_json_schema_bundle(src_json, replace_existing=replace_existing)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def detect_numeric_anomalies(self, table: str, column: str, *, z_threshold: float = 2.5) -> dict[str, Any]:
        return self.db.detect_numeric_anomalies(table, column, z_threshold=z_threshold)

    # ── Round 31 Access Pro Parity Wrappers ──

    def generate_sql_crud_templates(self, table: str) -> dict[str, Any]:
        return self.db.generate_sql_crud_templates(table)

    def detect_functional_dependencies(self, table: str, *, max_determinants: int = 1) -> dict[str, Any]:
        return self.db.detect_functional_dependencies(table, max_determinants=max_determinants)

    def create_materialized_summary_table(
        self,
        source_table: str,
        group_by_cols: list[str],
        agg_specs: list[dict[str, str]],
        dest_table: str,
    ) -> dict[str, Any]:
        res = self.db.create_materialized_summary_table(source_table, group_by_cols, agg_specs, dest_table)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def refresh_materialized_summary(self, dest_table: str) -> dict[str, Any]:
        res = self.db.refresh_materialized_summary(dest_table)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_database_markdown_dictionary(self, dest_md: str | Path) -> dict[str, Any]:
        return self.db.export_database_markdown_dictionary(dest_md)

    # ── Round 32 Access Pro Parity Wrappers ──

    def run_index_advisor_and_query_plan(self, sql: str) -> dict[str, Any]:
        return self.db.run_index_advisor_and_query_plan(sql)

    def benchmark_sql_query(self, sql: str, *, iterations: int = 10) -> dict[str, Any]:
        return self.db.benchmark_sql_query(sql, iterations=iterations)

    def export_table_jsonl(self, table: str, dest_jsonl: str | Path) -> dict[str, Any]:
        return self.db.export_table_jsonl(table, dest_jsonl)

    def import_table_jsonl(
        self,
        src_jsonl: str | Path,
        table_name: str,
        *,
        replace: bool = False,
    ) -> dict[str, Any]:
        res = self.db.import_table_jsonl(src_jsonl, table_name, replace=replace)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def lint_sql_query(self, sql: str) -> dict[str, Any]:
        return self.db.lint_sql_query(sql)

    # ── Round 33 Access Pro Parity Wrappers ──

    def diff_database_schema(self, other_db_path: str | Path) -> dict[str, Any]:
        return self.db.diff_database_schema(other_db_path)

    def profile_table_statistics(self, table: str) -> dict[str, Any]:
        return self.db.profile_table_statistics(table)

    def export_table_sql_dump(
        self,
        table: str,
        dest_sql: str | Path,
        *,
        include_schema: bool = True,
        batch_size: int = 1,
    ) -> dict[str, Any]:
        return self.db.export_table_sql_dump(table, dest_sql, include_schema=include_schema, batch_size=batch_size)

    def create_audit_trail_triggers(self, table: str) -> dict[str, Any]:
        res = self.db.create_audit_trail_triggers(table)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    # ── Round 34 Access Pro Parity Wrappers ──

    def create_fulltext_fts5_search_index(self, table: str, columns: list[str]) -> dict[str, Any]:
        res = self.db.create_fulltext_fts5_search_index(table, columns)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def query_fulltext_fts5(self, table: str, query: str, *, limit: int = 50) -> dict[str, Any]:
        return self.db.query_fulltext_fts5(table, query, limit=limit)

    def detect_duplicate_rows_and_deduplicate(
        self,
        table: str,
        key_columns: list[str],
        *,
        dry_run: bool = True,
    ) -> dict[str, Any]:
        res = self.db.detect_duplicate_rows_and_deduplicate(table, key_columns, dry_run=dry_run)
        if not dry_run and res.get("deleted_rows"):
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def generate_database_health_and_fragmentation_report(self) -> dict[str, Any]:
        return self.db.generate_database_health_and_fragmentation_report()

    def mask_sensitive_pii_columns(
        self,
        table: str,
        column_modes: dict[str, str],
        *,
        dry_run: bool = True,
    ) -> dict[str, Any]:
        res = self.db.mask_sensitive_pii_columns(table, column_modes, dry_run=dry_run)
        if not dry_run and res.get("rows_updated"):
            self.set_dirty(True)
            self._refresh_objects()
        return res

    # ── Round 35 Access/DB Parity Wrappers ──

    def create_table_check_constraint_validator(
        self,
        table: str,
        rules: list[dict[str, str]],
    ) -> dict[str, Any]:
        res = self.db.create_table_check_constraint_validator(table, rules)
        self.set_dirty(True)
        return res

    def generate_pivot_crosstab_table(
        self,
        source_table: str,
        row_col: str,
        pivot_col: str,
        val_col: str,
        *,
        agg: str = "SUM",
        dest_table: str = "",
    ) -> dict[str, Any]:
        res = self.db.generate_pivot_crosstab_table(
            source_table,
            row_col,
            pivot_col,
            val_col,
            agg=agg,
            dest_table=dest_table,
        )
        if dest_table:
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def import_csv_with_type_inference(
        self,
        src_csv: str | Path,
        table_name: str,
        *,
        replace: bool = False,
    ) -> dict[str, Any]:
        res = self.db.import_csv_with_type_inference(src_csv, table_name, replace=replace)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_database_er_diagram_mermaid(self, dest_mmd: str | Path | None = None) -> dict[str, Any]:
        return self.db.export_database_er_diagram_mermaid(dest_mmd)

    # ── Round 36 Access/DB Parity Wrappers ──

    def generate_synthetic_seed_rows(
        self,
        table_name: str,
        *,
        row_count: int = 25,
        seed: int = 42,
    ) -> dict[str, Any]:
        res = self.db.generate_synthetic_seed_rows(table_name, row_count=row_count, seed=seed)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def create_materialized_summary_view(
        self,
        view_name: str,
        source_table: str,
        group_by_col: str,
        metrics: list[tuple[str, str, str]],
    ) -> dict[str, Any]:
        res = self.db.create_materialized_summary_view(view_name, source_table, group_by_col, metrics)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def refresh_materialized_summary_view(self, view_name: str) -> dict[str, Any]:
        res = self.db.refresh_materialized_summary_view(view_name)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_query_result_to_html_report(
        self,
        sql: str,
        dest_html: str | Path,
        *,
        title: str = "HMS-EDATA Query Report",
    ) -> dict[str, Any]:
        return self.db.export_query_result_to_html_report(sql, dest_html, title=title)

    def compare_two_tables_row_diff(
        self,
        table_a: str,
        table_b: str,
        key_col: str,
    ) -> dict[str, Any]:
        return self.db.compare_two_tables_row_diff(table_a, table_b, key_col)

    # ── Round 37 Access/DB Parity Wrappers ──

    def create_json_document_column_query(
        self,
        table: str,
        json_col: str,
        json_path: str,
        *,
        alias: str = "extracted_val",
        create_index: bool = True,
        where_equals: Any | None = None,
    ) -> dict[str, Any]:
        res = self.db.create_json_document_column_query(
            table,
            json_col,
            json_path,
            alias=alias,
            create_index=create_index,
            where_equals=where_equals,
        )
        if create_index:
            self.set_dirty(True)
        return res

    def create_rolling_window_analytics_table(
        self,
        source_table: str,
        *,
        order_col: str,
        val_col: str,
        partition_col: str = "",
        window_size: int = 3,
        dest_table: str = "",
    ) -> dict[str, Any]:
        res = self.db.create_rolling_window_analytics_table(
            source_table,
            order_col=order_col,
            val_col=val_col,
            partition_col=partition_col,
            window_size=window_size,
            dest_table=dest_table,
        )
        if dest_table:
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def create_slowly_changing_dimension_scd2(
        self,
        dim_table: str,
        business_key: str,
        tracked_cols: list[str],
        records: list[dict[str, Any]],
        *,
        effective_date: str = "2026-12-05",
    ) -> dict[str, Any]:
        res = self.db.create_slowly_changing_dimension_scd2(
            dim_table,
            business_key,
            tracked_cols,
            records,
            effective_date=effective_date,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def compute_column_correlation_matrix(
        self,
        table: str,
        numeric_cols: list[str] | None = None,
    ) -> dict[str, Any]:
        return self.db.compute_column_correlation_matrix(table, numeric_cols=numeric_cols)

    # ── Round 38 Access/SQL Parity Wrappers ──

    def create_temporal_audit_trail_triggers(
        self,
        table: str,
        *,
        key_col: str = "id",
        tracked_cols: list[str] | None = None,
        audit_table: str | None = None,
    ) -> dict[str, Any]:
        res = self.db.create_temporal_audit_trail_triggers(
            table,
            key_col=key_col,
            tracked_cols=tracked_cols,
            audit_table=audit_table,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def compute_rfm_customer_segmentation(
        self,
        table: str,
        *,
        customer_col: str = "customer_id",
        date_col: str = "order_date",
        amount_col: str = "amount",
        reference_date_iso: str = "2026-12-05",
    ) -> dict[str, Any]:
        return self.db.compute_rfm_customer_segmentation(
            table,
            customer_col=customer_col,
            date_col=date_col,
            amount_col=amount_col,
            reference_date_iso=reference_date_iso,
        )

    def create_hierarchical_cte_tree_query(
        self,
        table: str,
        *,
        id_col: str = "id",
        parent_col: str = "parent_id",
        label_col: str = "name",
        view_name: str = "",
        max_depth: int = 16,
    ) -> dict[str, Any]:
        res = self.db.create_hierarchical_cte_tree_query(
            table,
            id_col=id_col,
            parent_col=parent_col,
            label_col=label_col,
            view_name=view_name,
            max_depth=max_depth,
        )
        if view_name:
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def export_sqlite_schema_and_data_sql_dump(
        self,
        dest_sql: str | Path,
        *,
        tables: list[str] | None = None,
        include_data: bool = True,
    ) -> dict[str, Any]:
        return self.db.export_sqlite_schema_and_data_sql_dump(
            dest_sql,
            tables=tables,
            include_data=include_data,
        )

    # ── Round 39 Access/SQL Parity Wrappers ──

    def execute_crosstab_pivot_query(
        self,
        table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
        include_row_total: bool = True,
        include_grand_total: bool = True,
    ) -> dict[str, Any]:
        return self.db.execute_crosstab_pivot_query(
            table,
            row_col,
            pivot_col,
            value_col,
            agg=agg,
            include_row_total=include_row_total,
            include_grand_total=include_grand_total,
        )

    def validate_referential_integrity_and_cascade(
        self,
        *,
        child_table: str = "",
        orphan_action: str = "report",
    ) -> dict[str, Any]:
        res = self.db.validate_referential_integrity_and_cascade(
            child_table=child_table,
            orphan_action=orphan_action,
        )
        if res.get("fixed_rows"):
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def execute_parameterized_saved_query(
        self,
        query_name: str,
        *,
        sql_template: str | None = None,
        params: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        res = self.db.execute_parameterized_saved_query(
            query_name,
            sql_template=sql_template,
            params=params,
        )
        if sql_template is not None:
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def generate_database_erd_documenter_report(
        self,
        dest_md: str | Path | None = None,
    ) -> dict[str, Any]:
        return self.db.generate_database_erd_documenter_report(dest_md=dest_md)

    # ── Round 40 Access/SQL Parity Wrappers ──

    def create_window_function_ranking_view(
        self,
        view_name: str,
        source_table: str,
        *,
        partition_col: str,
        order_col: str,
        value_col: str = "",
        order_desc: bool = True,
    ) -> dict[str, Any]:
        res = self.db.create_window_function_ranking_view(
            view_name,
            source_table,
            partition_col=partition_col,
            order_col=order_col,
            value_col=value_col,
            order_desc=order_desc,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def execute_upsert_merge_from_staging(
        self,
        target_table: str,
        staging_table: str,
        key_col: str,
        *,
        update_cols: list[str] | None = None,
    ) -> dict[str, Any]:
        res = self.db.execute_upsert_merge_from_staging(
            target_table,
            staging_table,
            key_col,
            update_cols=update_cols,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_query_result_to_excel_xlsx(
        self,
        sql: str,
        dest_xlsx: str | Path,
        *,
        sheet_name: str = "QueryResult",
    ) -> dict[str, Any]:
        return self.db.export_query_result_to_excel_xlsx(sql, dest_xlsx, sheet_name=sheet_name)

    def analyze_query_plan_and_recommend_indexes(self, sql: str) -> dict[str, Any]:
        return self.db.analyze_query_plan_and_recommend_indexes(sql)

    # ── Round 41 Access/SQL Parity Wrappers ──

    def create_fts5_fulltext_search_index_and_query(
        self,
        source_table: str,
        columns: list[str],
        query: str,
        *,
        index_table: str = "",
    ) -> dict[str, Any]:
        res = self.db.create_fts5_fulltext_search_index_and_query(
            source_table,
            columns,
            query,
            index_table=index_table,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def compute_pivot_crosstab_summary_table(
        self,
        source_table: str,
        row_col: str,
        pivot_col: str,
        value_col: str,
        *,
        agg: str = "SUM",
        dest_table: str = "",
    ) -> dict[str, Any]:
        res = self.db.compute_pivot_crosstab_summary_table(
            source_table,
            row_col,
            pivot_col,
            value_col,
            agg=agg,
            dest_table=dest_table,
        )
        if dest_table:
            self.set_dirty(True)
            self._refresh_objects()
        return res

    def run_database_integrity_and_vacuum_diagnostics(self, *, run_vacuum: bool = False) -> dict[str, Any]:
        return self.db.run_database_integrity_and_vacuum_diagnostics(run_vacuum=run_vacuum)

    def export_schema_erd_mermaid_diagram(self, dest_mmd: str | Path | None = None) -> dict[str, Any]:
        return self.db.export_schema_erd_mermaid_diagram(dest_mmd=dest_mmd)

    def create_json_schema_validator_check_constraints(
        self,
        table_name: str,
        *,
        json_column: str = "payload",
        required_keys: list[str] | None = None,
        numeric_keys: list[str] | None = None,
    ) -> dict[str, Any]:
        res = self.db.create_json_schema_validator_check_constraints(
            table_name,
            json_column=json_column,
            required_keys=required_keys,
            numeric_keys=numeric_keys,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def compute_cohort_retention_matrix_query(
        self,
        table_name: str,
        *,
        user_col: str = "user_id",
        date_col: str = "event_date",
    ) -> dict[str, Any]:
        return self.db.compute_cohort_retention_matrix_query(
            table_name,
            user_col=user_col,
            date_col=date_col,
        )

    def run_sql_query_masking_pii_anonymizer(
        self,
        sql: str,
        *,
        pii_columns: list[str] | None = None,
    ) -> dict[str, Any]:
        return self.db.run_sql_query_masking_pii_anonymizer(sql, pii_columns=pii_columns)

    def export_database_sqlite_backup_and_checksum_bundle(
        self,
        dest_dir: str | Path,
        *,
        bundle_name: str = "hms_db_backup",
    ) -> dict[str, Any]:
        return self.db.export_database_sqlite_backup_and_checksum_bundle(
            dest_dir,
            bundle_name=bundle_name,
        )

    # ── Round 43 Access/SQL Parity Wrappers ──

    def create_audit_trail_trigger_system_for_table(
        self,
        table_name: str,
        *,
        audit_table: str = "hms_audit_trail",
        capture_columns: list[str] | None = None,
    ) -> dict[str, Any]:
        res = self.db.create_audit_trail_trigger_system_for_table(
            table_name,
            audit_table=audit_table,
            capture_columns=capture_columns,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def run_referential_integrity_and_orphan_key_scanner(self) -> dict[str, Any]:
        return self.db.run_referential_integrity_and_orphan_key_scanner()

    def generate_synthetic_seed_dataset_for_table(
        self,
        table_name: str,
        *,
        row_count: int = 20,
        seed: int = 43,
    ) -> dict[str, Any]:
        res = self.db.generate_synthetic_seed_dataset_for_table(table_name, row_count=row_count, seed=seed)
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_query_result_to_markdown_and_html_report(
        self,
        sql: str,
        dest_md: str | Path,
        dest_html: str | Path,
        *,
        title: str = "HMS-EDATA Query Report",
    ) -> dict[str, Any]:
        return self.db.export_query_result_to_markdown_and_html_report(sql, dest_md, dest_html, title=title)

    # ── Round 44 Access/SQL Enterprise Parity Wrappers ──

    def create_temporal_history_versioned_table_and_query_as_of(
        self,
        table_name: str,
        *,
        columns: list[tuple[str, str]] | None = None,
        seed_rows: list[dict[str, Any]] | None = None,
        as_of_iso: str | None = None,
    ) -> dict[str, Any]:
        res = self.db.create_temporal_history_versioned_table_and_query_as_of(
            table_name,
            columns=columns,
            seed_rows=seed_rows,
            as_of_iso=as_of_iso,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def detect_schema_normalization_and_wide_table_smells(
        self,
        *,
        wide_col_threshold: int = 12,
    ) -> dict[str, Any]:
        return self.db.detect_schema_normalization_and_wide_table_smells(wide_col_threshold=wide_col_threshold)

    def create_saved_parameterized_report_view_and_run(
        self,
        report_name: str,
        sql_template: str,
        *,
        params: dict[str, Any] | list[Any] | None = None,
        description: str = "",
    ) -> dict[str, Any]:
        res = self.db.create_saved_parameterized_report_view_and_run(
            report_name,
            sql_template,
            params=params,
            description=description,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_database_full_ddl_and_seed_sql_script(
        self,
        dest_sql: str | Path,
        *,
        verify_replay: bool = True,
    ) -> dict[str, Any]:
        return self.db.export_database_full_ddl_and_seed_sql_script(dest_sql, verify_replay=verify_replay)

    # ── Round 45 Access/SQL Enterprise Parity Wrappers ──

    def create_materialized_summary_snapshot_table_and_refresh(
        self,
        snapshot_name: str,
        source_sql: str,
        *,
        description: str = "",
    ) -> dict[str, Any]:
        res = self.db.create_materialized_summary_snapshot_table_and_refresh(
            snapshot_name,
            source_sql,
            description=description,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def run_sql_index_advisor_and_query_plan_analyzer(
        self,
        queries: list[str],
    ) -> dict[str, Any]:
        return self.db.run_sql_index_advisor_and_query_plan_analyzer(queries)

    def import_json_array_into_typed_table_with_schema_inference(
        self,
        table_name: str,
        records_or_path: list[dict[str, Any]] | str | Path,
        *,
        replace: bool = True,
    ) -> dict[str, Any]:
        res = self.db.import_json_array_into_typed_table_with_schema_inference(
            table_name,
            records_or_path,
            replace=replace,
        )
        self.set_dirty(True)
        self._refresh_objects()
        return res

    def export_table_data_dictionary_er_mermaid_and_json(
        self,
        dest_mermaid: str | Path,
        dest_json: str | Path,
    ) -> dict[str, Any]:
        return self.db.export_table_data_dictionary_er_mermaid_and_json(dest_mermaid, dest_json)

    def on_window_closed(self) -> None:
        self.db.close()
        self._closed = True
