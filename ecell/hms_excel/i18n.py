"""Suite-synchronized tri-lingual localization engine for HMS-ECELL (vi primary, en, ko)."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from hms_excel.runtime_paths import RuntimePaths

DEFAULT_LANGUAGE = "vi"
SUPPORTED_LANGUAGES: tuple[tuple[str, str], ...] = (
    ("vi", "Tiếng Việt"),
    ("en", "English"),
    ("ko", "한국어"),
)
_SUPPORTED_CODES = frozenset(code for code, _ in SUPPORTED_LANGUAGES)
_ACTIVE_LANGUAGE: str | None = None


def normalize_language(code: str | None) -> str:
    """Normalize arbitrary locale tag into ``vi``, ``en``, or ``ko`` (default ``vi``)."""
    raw = (code or "").strip().lower()
    if raw.startswith("en"):
        return "en"
    if raw.startswith("ko") or raw.startswith("kr"):
        return "ko"
    if raw in _SUPPORTED_CODES or raw.startswith("vi"):
        return "vi"
    return DEFAULT_LANGUAGE


def _appdata_base() -> Path:
    appdata = os.environ.get("APPDATA", "").strip()
    return Path(appdata) if appdata else (Path.home() / "AppData" / "Roaming")


def _shared_suite_settings_path() -> Path:
    return _appdata_base() / "HMS-ESUITE" / "settings.json"


def _is_standard_appdata_paths(runtime_paths: RuntimePaths | None) -> bool:
    if runtime_paths is None:
        return True
    if runtime_paths.portable:
        return False
    expected = (_appdata_base() / "HMS-ECELL").resolve()
    try:
        return runtime_paths.data_dir.resolve() == expected
    except OSError:
        return False


def _read_lang_from_json(path: Path) -> str | None:
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and data.get("language"):
            return normalize_language(str(data["language"]))
    except (OSError, ValueError):
        pass
    return None


def _write_lang_to_json(path: Path, lang: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    data: dict[str, Any] = {}
    if path.is_file():
        try:
            old = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(old, dict):
                data = old
        except (OSError, ValueError):
            data = {}
    data["language"] = lang
    tmp = path.parent / f".{path.name}.{os.getpid()}.tmp"
    tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


def load_persisted_language(runtime_paths: RuntimePaths | None = None) -> str:
    """Resolve persisted language from local settings or shared suite config (default ``vi``)."""
    if runtime_paths is not None:
        local = _read_lang_from_json(runtime_paths.settings_path)
        if local is not None:
            return local
    if _is_standard_appdata_paths(runtime_paths):
        suite_cfg = _read_lang_from_json(_shared_suite_settings_path())
        if suite_cfg is not None:
            return suite_cfg
        if runtime_paths is None:
            ecell_cfg = _read_lang_from_json(_appdata_base() / "HMS-ECELL" / "settings.json")
            if ecell_cfg is not None:
                return ecell_cfg
    return DEFAULT_LANGUAGE


def save_persisted_language(lang: str, runtime_paths: RuntimePaths | None = None) -> str:
    """Persist language atomically to app settings and, in standard install mode, suite settings."""
    clean = normalize_language(lang)
    target = runtime_paths.settings_path if runtime_paths is not None else (_appdata_base() / "HMS-ECELL" / "settings.json")
    try:
        _write_lang_to_json(target, clean)
    except OSError:
        pass
    if _is_standard_appdata_paths(runtime_paths):
        try:
            _write_lang_to_json(_shared_suite_settings_path(), clean)
        except OSError:
            pass
    return clean


def get_language(runtime_paths: RuntimePaths | None = None) -> str:
    """Return active UI language: env override -> in-process active -> saved settings -> ``vi``."""
    env_lang = os.environ.get("HMS_ESUITE_LANG") or os.environ.get("HMS_ECELL_LANG")
    if env_lang:
        return normalize_language(env_lang)
    if _ACTIVE_LANGUAGE is not None:
        return _ACTIVE_LANGUAGE
    return load_persisted_language(runtime_paths)


def set_language(lang: str, runtime_paths: RuntimePaths | None = None, *, persist: bool = True) -> str:
    """Switch active UI language cleanly and optionally persist to disk."""
    global _ACTIVE_LANGUAGE
    clean = normalize_language(lang)
    _ACTIVE_LANGUAGE = clean
    if persist:
        save_persisted_language(clean, runtime_paths)
    return clean


def tr(vi: str, en: str = "", ko: str = "", *, lang: str | None = None) -> str:
    """Return localized phrase using Vietnamese (``vi``) as primary default."""
    cur = normalize_language(lang) if lang is not None else get_language()
    if cur == "en":
        return en or vi
    if cur == "ko":
        return ko or en or vi
    return vi


_RIBBON_TABS: dict[str, tuple[str, str, str]] = {
    "TabHome": ("Trang chủ", "Home", "홈"),
    "TabInsert": ("Chèn", "Insert", "삽입"),
    "TabPageLayout": ("Bố cục trang", "Page Layout", "페이지 레이아웃"),
    "TabFormulas": ("Công thức", "Formulas", "수식"),
    "TabData": ("Dữ liệu", "Data", "데이터"),
    "TabReview": ("Xem lại", "Review", "검토"),
    "TabView": ("Hiển thị", "View", "보기"),
    "TabHelp": ("Trợ giúp", "Help", "도움말"),
    "TabDeveloper": ("Nhà phát triển", "Developer", "개발 도구"),
    "TabTableDesign": ("Thiết kế Bảng", "Table Design", "테이블 디자인"),
    "TabChartDesign": ("Thiết kế Biểu đồ", "Chart Design", "차트 디자인"),
    "TabObjectFormat": ("Định dạng Hình", "Shape Format", "도형 서식"),
    "TabPivotAnalyze": ("Phân tích Pivot", "PivotTable Analyze", "피벗 테이블 분석"),
}

_RIBBON_GROUPS: dict[str, tuple[str, str, str]] = {
    "GroupClipboard": ("Bảng tạm", "Clipboard", "클립보드"),
    "GroupFont": ("Phông chữ", "Font", "글꼴"),
    "GroupAlignment": ("Căn lề", "Alignment", "맞춤"),
    "GroupNumber": ("Số", "Number", "표시 형식"),
    "GroupStyles": ("Kiểu", "Styles", "스타일"),
    "GroupCells": ("Ô", "Cells", "셀"),
    "GroupEditing": ("Chỉnh sửa", "Editing", "편집"),
    "GroupTables": ("Bảng", "Tables", "표"),
    "GroupIllustrations": ("Minh họa", "Illustrations", "일러스트레이션"),
    "GroupCharts": ("Biểu đồ", "Charts", "차트"),
    "GroupSparklines": ("Đồ thị nhỏ", "Sparklines", "스파크라인"),
    "GroupFilters": ("Bộ lọc", "Filters", "필터"),
    "GroupPageSetup": ("Thiết lập trang", "Page Setup", "페이지 설정"),
    "GroupScaleToFit": ("Co giãn in", "Scale to Fit", "크기 조정"),
    "GroupSheetOptions": ("Tùy chọn trang", "Sheet Options", "시트 옵션"),
    "GroupFunctionLibrary": ("Thư viện hàm", "Function Library", "함수 라이브러리"),
    "GroupDefinedNames": ("Tên đã đặt", "Defined Names", "정의된 이름"),
    "GroupFormulaAuditing": ("Kiểm tra công thức", "Formula Auditing", "수식 분석"),
    "GroupCalculation": ("Tính toán", "Calculation", "계산"),
    "GroupGetTransform": ("Lấy & Chuyển đổi", "Get & Transform Data", "데이터 가져오기 및 변환"),
    "GroupSortFilter": ("Sắp xếp & Lọc", "Sort & Filter", "정렬 및 필터"),
    "GroupDataTools": ("Công cụ dữ liệu", "Data Tools", "데이터 도구"),
    "GroupOutline": ("Phân cấp", "Outline", "윤곽선"),
    "GroupAnalyze": ("Phân tích", "Analyze", "분석"),
    "GroupComments": ("Bình luận", "Comments", "메모"),
    "GroupChanges": ("Thay đổi", "Changes", "변경 내용"),
    "GroupInk": ("Bút & Mực", "Draw & Ink", "그리기 및 잉크"),
    "GroupProtect": ("Bảo vệ & Kiểm tra", "Protect & Inspect", "보호 및 검사"),
    "GroupWorkbookViews": ("Chế độ xem", "Workbook Views", "통합 문서 보기"),
    "GroupShow": ("Hiển thị", "Show", "표시"),
    "GroupWindow": ("Cửa sổ", "Window", "창"),
    "GroupZoom": ("Thu phóng", "Zoom", "확대/축소"),
    "GroupHelp": ("Trợ giúp", "Help", "도움말"),
    "GroupCode": ("Mã & Macro", "Code", "코드"),
    "GroupControls": ("Điều khiển", "Controls", "컨트롤"),
    "GroupAddIns": ("Tiện ích", "Add-ins", "추가 기능"),
    "GroupPerformance": ("Hiệu năng", "Performance", "성능"),
    "GroupProperties": ("Thuộc tính", "Properties", "속성"),
    "GroupTools": ("Công cụ", "Tools", "도구"),
    "GroupTableStyleOptions": ("Tùy chọn kiểu bảng", "Table Style Options", "테이블 스타일 옵션"),
    "GroupTableStyles": ("Kiểu bảng", "Table Styles", "테이블 스타일"),
    "GroupChartLayout": ("Bố cục biểu đồ", "Chart Layout", "차트 레이아웃"),
    "GroupChartElements": ("Thành phần", "Elements", "차트 요소"),
    "GroupObjectStyles": ("Kiểu hình", "Shape Styles", "도형 스타일"),
    "GroupObjectPicture": ("Ảnh", "Picture", "그림"),
    "GroupObjectArrange": ("Sắp xếp", "Arrange", "정렬"),
    "GroupObjectSize": ("Kích cỡ", "Size", "크기"),
    "GroupChartArrange": ("Sắp xếp", "Arrange", "정렬"),
    "GroupPivotActions": ("PivotTable", "PivotTable", "피벗 테이블"),
    "GroupPivotTotals": ("Tổng cộng", "Totals", "합계"),
    "GroupPivotLayout": ("Bố cục & PivotChart", "Layout & PivotChart", "레이아웃 및 피벗 차트"),
}

_RIBBON_CMDS: dict[str, tuple[str, str, str]] = {
    # QAT
    "qat.save": ("Lưu", "Save", "저장"),
    "qat.undo": ("Hoàn tác", "Undo", "실행 취소"),
    "qat.redo": ("Làm lại", "Redo", "다시 실행"),
    "qat.new": ("Mới", "New", "새로 만들기"),
    "qat.open": ("Mở", "Open", "열기"),
    "qat.quick_print": ("In nhanh", "Quick Print", "빠른 인쇄"),
    "qat.sort_asc": ("Sắp xếp A-Z", "Sort A to Z", "오름차순 정렬"),
    "qat.sort_desc": ("Sắp xếp Z-A", "Sort Z to A", "내림차순 정렬"),
    # Home
    "home.paste": ("Dán", "Paste", "붙여넣기"),
    "home.cut": ("Cắt", "Cut", "잘라내기"),
    "home.copy": ("Sao chép", "Copy", "복사"),
    "home.format_painter": ("Sao chép ĐD", "Format Painter", "서식 복사"),
    "home.bold": ("Đậm", "Bold", "굵게"),
    "home.italic": ("Nghiêng", "Italic", "기울임꼴"),
    "home.underline": ("Gạch chân", "Underline", "밑줄"),
    "home.strikethrough": ("Gạch ngang", "Strike", "취소선"),
    "home.borders": ("Viền ô", "Borders", "테두리"),
    "home.fill_color": ("Màu nền", "Fill", "채우기 색"),
    "home.font_color": ("Màu chữ", "Color", "글꼴 색"),
    "home.align_top": ("Căn trên", "Top", "위쪽 맞춤"),
    "home.align_middle": ("Căn giữa", "Middle", "가운데 맞춤"),
    "home.align_bottom": ("Căn dưới", "Bottom", "아래쪽 맞춤"),
    "home.align_left": ("Căn trái", "Align Left", "왼쪽 맞춤"),
    "home.align_center": ("Giữa ngang", "Center", "가운데"),
    "home.align_right": ("Căn phải", "Align Right", "오른쪽 맞춤"),
    "home.wrap_text": ("Xuống dòng", "Wrap Text", "텍스트 줄 바꿈"),
    "home.merge_center": ("Gộp ô", "Merge & Center", "병합하고 가운데 맞춤"),
    "home.indent_inc": ("Tăng lề", "Indent +", "들여쓰기"),
    "home.indent_dec": ("Giảm lề", "Indent -", "내어쓰기"),
    "home.format_currency": ("Tiền tệ", "Currency", "통화"),
    "home.format_percent": ("Phần trăm", "Percent", "백분율"),
    "home.format_comma": ("Dấu phẩy", "Comma", "쉼표 스타일"),
    "home.decimal_inc": (".00+", ".00+", "자릿수 늘림"),
    "home.decimal_dec": (".00-", ".00-", "자릿수 줄임"),
    "home.format_cells": ("Định dạng ô", "Format Cells", "셀 서식"),
    "home.cond_format": ("Định dạng\ncó ĐK", "Conditional\nFormatting", "조건부\n서식"),
    "home.cell_styles": ("Kiểu\nÔ", "Cell\nStyles", "셀\n스타일"),
    "home.insert_cell": ("Chèn", "Insert", "삽입"),
    "home.delete_cell": ("Xóa", "Delete", "삭제"),
    "home.format": ("Định\ndạng", "Format", "서식"),
    "home.autofit_col": ("Vừa cột", "AutoFit Col", "열 너비 자동"),
    "home.autofit_row": ("Vừa dòng", "AutoFit Row", "행 높이 자동"),
    "home.autosum": ("Tổng tự động", "AutoSum", "자동 합계"),
    "home.fill": ("Điền dữ liệu", "Fill", "채우기"),
    "home.clear": ("Xóa sạch", "Clear", "지우기"),
    "home.find": ("Tìm kiếm", "Find", "찾기"),
    "home.replace": ("Thay thế", "Replace", "바꾸기"),
    "home.goto_special": ("Đi tới...", "Go To Special", "이동 옵션"),
    # Insert
    "insert.pivot": ("Pivot\nTable", "PivotTable", "피벗\n테이블"),
    "insert.table": ("Bảng", "Table", "표"),
    "insert.pictures": ("Hình ảnh", "Pictures", "그림"),
    "insert.shapes": ("Hình khối", "Shapes", "도형"),
    "insert.textbox": ("Hộp chữ", "Text Box", "텍스트 상자"),
    "insert.camera": ("Máy ảnh", "Camera", "카메라"),
    "insert.chart_column": ("Cột", "Column", "세로 막대형"),
    "insert.chart_line": ("Đường", "Line", "꺾은선형"),
    "insert.chart_pie": ("Tròn", "Pie", "원형"),
    "insert.chart_bar": ("Thanh", "Bar", "가로 막대형"),
    "insert.chart_area": ("Miền", "Area", "영역형"),
    "insert.chart_scatter": ("Phân tán", "Scatter", "분산형"),
    "insert.chart_gallery": ("Tạo\nBiểu đồ", "Chart\nBuilder", "차트\n도구"),
    "insert.sparkline_line": ("Đường", "Line", "꺾은선"),
    "insert.sparkline_column": ("Cột", "Column", "세로 막대"),
    "insert.sparkline_winloss": ("Thắng/Thua", "Win/Loss", "승/패"),
    "insert.slicer": ("Slicer", "Slicer", "슬라이서"),
    "insert.timeline": ("Dòng\nthời gian", "Timeline", "시간\n표시 막대"),
    # Page Layout
    "layout.margins": ("Căn lề", "Margins", "여백"),
    "layout.orientation": ("Hướng giấy", "Orientation", "방향"),
    "layout.size": ("Khổ giấy", "Size", "크기"),
    "layout.print_area": ("Vùng in", "Print Area", "인쇄 영역"),
    "layout.breaks": ("Ngắt trang", "Breaks", "나누기"),
    "layout.print_titles": ("Tiêu đề in", "Print Titles", "인쇄 제목"),
    "layout.page_setup": ("Thiết lập\ntrang", "Page\nSetup", "페이지\n설정"),
    "layout.scale_width": ("Rộng: Tự động", "Width: Automatic", "너비: 자동"),
    "layout.scale_height": ("Cao: Tự động", "Height: Automatic", "높이: 자동"),
    "layout.scale_pct": ("Tỷ lệ: 100%", "Scale: 100%", "배율: 100%"),
    "layout.gridlines": ("Đường lưới", "View Gridlines", "눈금선 보기"),
    "layout.gridlines_print": ("In lưới", "Print Gridlines", "눈금선 인쇄"),
    "layout.headings": ("Tiêu đề", "View Headings", "제목 보기"),
    "layout.headings_print": ("In tiêu đề", "Print Headings", "제목 인쇄"),
    "layout.rtl": ("Phải\nsang trái", "Sheet\nRight-to-Left", "오른쪽에서\n왼쪽"),
    # Formulas
    "formulas.insert_fn": ("Chèn\nhàm", "Insert\nFunction", "함수\n삽입"),
    "formulas.autosum": ("Tổng\ntự động", "AutoSum", "자동 합계"),
    "formulas.recent": ("Dùng\ngần đây", "Recently\nUsed", "최근에\n사용한 함수"),
    "formulas.financial": ("Tài\nchính", "Financial", "재무"),
    "formulas.logical": ("Logic", "Logical", "논리"),
    "formulas.text": ("Văn\nbản", "Text", "텍스트"),
    "formulas.datetime": ("Ngày &\nGiờ", "Date &&\nTime", "날짜 및\n시간"),
    "formulas.lookup": ("Tra cứu &\nTham chiếu", "Lookup &&\nReference", "찾기 및\n참조"),
    "formulas.math": ("Toán &\nLượng giác", "Math &&\nTrig", "수학 및\n삼각"),
    "formulas.more": ("Hàm\nkhác", "More\nFunctions", "함수\n추가"),
    "formulas.name_manager": ("Quản lý\nTên", "Name\nManager", "이름\n관리자"),
    "formulas.trace_precedents": ("Mũi tên trước", "Trace Precedents", "참조하는 셀 추적"),
    "formulas.trace_dependents": ("Mũi tên phụ thuộc", "Trace Dependents", "참조되는 셀 추적"),
    "formulas.remove_arrows": ("Xóa mũi tên", "Remove Arrows", "연결선 제거"),
    "formulas.show_formulas": ("Hiện công thức", "Show Formulas", "수식 표시"),
    "formulas.evaluate_formula": ("Đánh giá CT", "Evaluate Formula", "수식 계산"),
    "formulas.watch_window": ("Cửa sổ\ntheo dõi", "Watch\nWindow", "조사식\n창"),
    "formulas.calc_options": ("Tùy chọn\ntính", "Calculation\nOptions", "계산\n옵션"),
    "formulas.recalc_now": ("Tính ngay", "Calculate Now", "지금 계산"),
    "formulas.recalc_sheet": ("Tính Sheet", "Calculate Sheet", "시트 계산"),
    # Data
    "data.get_data": ("Lấy dữ\nliệu", "Get\nData", "데이터\n가져오기"),
    "data.from_csv": ("Từ CSV/Text", "From Text/CSV", "텍스트/CSV"),
    "data.from_json_web": ("Từ Web/JSON", "From Web", "웹에서"),
    "data.queries_pane": ("Truy vấn", "Queries", "쿼리"),
    "data.refresh_all": ("Làm mới\ntất cả", "Refresh\nAll", "모두\n새로 고침"),
    "data.sort_asc": ("A→Z", "Sort A to Z", "오름차순"),
    "data.sort_desc": ("Z→A", "Sort Z to A", "내림차순"),
    "data.sort_dialog": ("Sắp xếp", "Sort", "정렬"),
    "data.filter": ("Bộ lọc", "Filter", "필터"),
    "data.filter_clear": ("Xóa lọc", "Clear", "지우기"),
    "data.filter_reapply": ("Lọc lại", "Reapply", "다시 적용"),
    "data.text_to_columns": ("Tách\ncột", "Text to\nColumns", "텍스트\n나누기"),
    "data.flash_fill": ("Điền nhanh", "Flash Fill", "빠른 채우기"),
    "data.remove_duplicates": ("Xóa trùng", "Remove Duplicates", "중복된 항목 제거"),
    "data.data_validation": ("Xác thực DL", "Data Validation", "데이터 유효성"),
    "data.circle_invalid": ("Khoanh sai", "Circle Invalid", "잘못된 데이터"),
    "data.goal_seek": ("Tìm mục tiêu", "Goal Seek", "목표값 찾기"),
    "data.data_model": ("Mô hình DL", "Manage Model", "데이터 모델"),
    "data.group": ("Nhóm", "Group", "그룹"),
    "data.ungroup": ("Bỏ nhóm", "Ungroup", "그룹 해제"),
    "data.subtotal": ("Tổng phụ", "Subtotal", "부분합"),
    "data.solver": ("Tìm tối ưu", "Solver", "해 찾기"),
    "data.analysis_toolpak": ("Phân tích", "Data Analysis", "데이터 분석"),
    "data.add_to_model": ("Thêm vào MH", "Add to Model", "모델에 추가"),
    # Review
    "review.new_comment": ("Thêm ghi chú", "New Comment", "새 메모"),
    "review.edit_comment": ("Sửa", "Edit", "편집"),
    "review.delete_comment": ("Xóa", "Delete", "삭제"),
    "review.show_comments": ("Hiện hết", "Show All", "모두 표시"),
    "review.threaded_comments": ("Chuỗi BL", "Threads", "스레드"),
    "review.coauthor": ("Đồng soạn thảo", "Co-Author", "공동 작업"),
    "review.track_changes": ("Theo dõi sửa", "Track Changes", "변경 내용 추적"),
    "review.ink_pen": ("Bút vẽ", "Pen", "펜"),
    "review.ink_highlighter": ("Bút nhớ", "Highlighter", "형광펜"),
    "review.ink_eraser": ("Tẩy", "Eraser", "지우개"),
    "review.ink_clear": ("Xóa nét", "Clear Ink", "잉크 지우기"),
    "review.ink_to_shape": ("Thành khối", "Ink to Shape", "잉크를 도형으로"),
    "review.protect_sheet": ("Bảo vệ Sheet", "Protect Sheet", "시트 보호"),
    "review.protect_workbook": ("Bảo vệ Sổ tính", "Protect Workbook", "통합 문서 보호"),
    "review.allow_edit_ranges": ("Vùng cho sửa", "Allow Edit Ranges", "범위 편집 허용"),
    "review.inspect_document": ("Kiểm tra", "Inspect", "문서 검사"),
    "review.digital_signatures": ("Chữ ký số", "Signatures", "디지털 서명"),
    "review.accessibility_checker": ("Trợ năng", "Accessibility", "접근성"),
    # View
    "view.normal": ("Bình thường", "Normal", "기본"),
    "view.page_break_preview": ("Xem ngắt\ntrang", "Page Break\nPreview", "페이지\n나누기"),
    "view.page_layout": ("Bố cục\ntrang", "Page\nLayout", "페이지\n레이아웃"),
    "view.custom_views": ("Góc nhìn", "Custom Views", "사용자 지정 보기"),
    "view.gridlines": ("Đường lưới", "Gridlines", "눈금선"),
    "view.formula_bar": ("Thanh CT", "Formula Bar", "수식 입력줄"),
    "view.headings": ("Tiêu đề", "Headings", "머리글"),
    "view.new_window": ("Cửa sổ mới", "New Window", "새 창"),
    "view.arrange_all": ("Sắp xếp", "Arrange All", "모두 정렬"),
    "view.freeze_panes": ("Cố định ô", "Freeze Panes", "틀 고정"),
    "view.unfreeze_panes": ("Bỏ cố định", "Unfreeze", "틀 고정 취소"),
    "view.split": ("Chia khung", "Split", "나누기"),
    "view.switch_windows": ("Đổi cửa sổ", "Switch Windows", "창 전환"),
    "view.zoom_100": ("100%", "100%", "100%"),
    # Help & Developer
    "help.help": ("Trợ giúp", "Help", "도움말"),
    "help.shortcuts": ("Phím tắt", "Shortcuts", "바로 가기 키"),
    "help.about": ("Giới thiệu", "About", "정보"),
    "developer.automation": ("Macros /\nTự động hóa", "Macros /\nAutomation", "매크로 /\n자동화"),
    "developer.record_macro": ("Ghi Macro", "Record Macro", "매크로 기록"),
    "developer.vba_inspector": ("Visual Basic", "Visual Basic", "Visual Basic"),
    "developer.insert_control": ("Chèn nút", "Insert Control", "컨트롤 삽입"),
    "developer.control_properties": ("Thuộc tính", "Control Properties", "속성"),
    "developer.xll_manager": ("Tiện ích XLL", "XLL Add-Ins", "XLL 추가 기능"),
    "developer.officejs_pane": ("Tiện ích Web", "Web Add-Ins", "웹 추가 기능"),
    "developer.perf_stats": ("Đo hiệu\nnăng tính", "Recalc\nDiagnostics", "계산 성능\n진단"),
    # Contextual
    "table.rename": ("Tên bảng", "Table Name", "테이블 이름"),
    "table.resize": ("Đổi cỡ", "Resize Table", "크기 조정"),
    "table.remove_duplicates": ("Xóa trùng", "Remove Duplicates", "중복 제거"),
    "table.convert_to_range": ("Về vùng", "Convert to Range", "범위로 변환"),
    "table.header_row": ("Hàng tiêu đề", "Header Row", "머리글 행"),
    "table.total_row": ("Hàng tổng", "Total Row", "요약 행"),
    "table.banded_rows": ("Dòng xen kẽ", "Banded Rows", "줄무늬 행"),
    "table.first_column": ("Cột đầu", "First Column", "첫째 열"),
    "table.last_column": ("Cột cuối", "Last Column", "마지막 열"),
    "table.style_gallery": ("Kiểu bảng", "Table Style", "표 스타일"),
    "object.fill": ("Tô màu", "Shape Fill", "도형 채우기"),
    "object.outline": ("Đường viền", "Shape Outline", "도형 윤곽선"),
    "object.effects": ("Hiệu ứng", "Effects", "효과"),
    "object.change_shape": ("Đổi hình", "Change Shape", "도형 변경"),
    "object.corrections": ("Sáng, tương phản", "Corrections", "수정"),
    "object.recolor": ("Màu ảnh", "Color", "색"),
    "object.transparency": ("Độ trong suốt", "Transparency", "투명도"),
    "object.crop": ("Cắt ảnh", "Crop", "자르기"),
    "object.reset": ("Đặt lại ảnh", "Reset Picture", "그림 원래대로"),
    "object.front": ("Lên trước", "Bring Front", "앞으로 가져오기"),
    "object.back": ("Ra sau", "Send Back", "뒤로 보내기"),
    "object.rotate": ("Xoay, lật", "Rotate", "회전"),
    "object.snap": ("Bắt điểm", "Snap", "맞춤"),
    "object.format": ("Cỡ và chữ", "Format Object", "개체 서식"),
    "object.delete": ("Xóa", "Delete", "삭제"),
    "chart.edit_dialog": ("Tạo BĐ", "Chart Builder", "차트 도구"),
    "chart.switch_row_col": ("Đổi Dòng/Cột", "Switch Row/Col", "행/열 전환"),
    "chart.change_type": ("Đổi loại", "Change Type", "차트 종류 변경"),
    "chart.toggle_legend": ("Chú giải", "Legend", "범례"),
    "chart.add_trendline": ("Đường xu hướng", "Trendline", "추세선"),
    "chart.bring_front": ("Lên trước", "Bring Front", "앞으로 가져오기"),
    "chart.send_back": ("Ra sau", "Send Back", "뒤로 보내기"),
    "chart.delete": ("Xóa", "Delete", "삭제"),
    "pivot.builder": ("DS Trường", "Field List", "필드 목록"),
    "pivot.refresh": ("Làm mới", "Refresh", "새로 고침"),
    "pivot.refresh_all": ("Làm mới hết", "Refresh All", "모두 새로 고침"),
    "pivot.insert_slicer": ("Chèn Slicer", "Insert Slicer", "슬라이서 삽입"),
    "pivot.insert_timeline": ("Dòng thời gian", "Insert Timeline", "시간 표시 막대"),
    "pivot.toggle_row_totals": ("Tổng hàng", "Row Totals", "행 총합계"),
    "pivot.toggle_col_totals": ("Tổng cột", "Col Totals", "열 총합계"),
    "pivot.delete": ("Xóa Pivot", "Delete Pivot", "피벗 삭제"),
    "pivot.pivot_chart": ("PivotChart", "PivotChart", "피벗 차트"),
    "pivot.show_details": ("Chi tiết", "Show Details", "세부 정보 표시"),
    "pivot.report_layout": ("Bố cục BC", "Report Layout", "보고서 레이아웃"),
    "pivot.repeat_labels": ("Lặp nhãn", "Repeat Labels", "레이블 반복"),
    "pivot.blank_rows": ("Dòng trống", "Blank Rows", "빈 행"),
}

_NUMBER_PRESETS_TR: list[tuple[str, str, str, str]] = [
    ("Chung", "General", "일반", "General"),
    ("Số", "Number", "숫자", "#,##0.00"),
    ("Tiền tệ", "Currency", "통화", "$#,##0.00"),
    ("Kế toán", "Accounting", "회계", '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'),
    ("Ngày ngắn", "Short Date", "간단한 날짜", "yyyy-mm-dd"),
    ("Giờ", "Time", "시간", "hh:mm:ss"),
    ("Phần trăm", "Percentage", "백분율", "0.00%"),
    ("Phân số", "Fraction", "분수", "# ?/?"),
    ("Khoa học", "Scientific", "지수", "0.00E+00"),
    ("Văn bản", "Text", "텍스트", "@"),
]

_MODE_LABELS: dict[str, tuple[str, str, str]] = {
    "Ready": ("Sẵn sàng", "Ready", "준비"),
    "Edit": ("Chỉnh sửa", "Edit", "편집"),
    "Enter": ("Nhập", "Enter", "입력"),
    "Point": ("Chọn vùng", "Point", "포인터"),
    "End Mode": ("Chế độ End", "End Mode", "끝 모드"),
    "Extend Selection": ("Mở rộng chọn", "Extend Selection", "선택 영역 확장"),
    "Add or Remove Selection": ("Thêm/Bớt chọn", "Add or Remove Selection", "선택 영역에 추가/제거"),
}

_CATALOG: dict[str, tuple[str, str, str]] = {
    "ribbon.file": ("Tệp", "File", "파일"),
    "ribbon.file_tip": ("Mở trình đơn Tệp (Thông tin, Tùy chọn, Lưu)", "Open File Backstage (Info, Options, Save)", "파일 백스테이지 열기 (정보, 옵션, 저장)"),
    "ribbon.lang_tip": ("Chuyển ngôn ngữ trực tiếp (Tiếng Việt / English / 한국어)", "Switch UI language live (Tiếng Việt / English / 한국어)", "실시간 UI 언어 전환 (베트남어 / 영어 / 한국어)"),
    "ribbon.collapse": ("Thu gọn Ribbon", "Collapse the Ribbon", "리본 메뉴 축소"),
    "ribbon.expand": ("Mở rộng Ribbon", "Expand the Ribbon", "리본 메뉴 확장"),
    "ribbon.collapse_menu": ("Thu gọn Ribbon (Ctrl+F1)", "Collapse the Ribbon (Ctrl+F1)", "리본 메뉴 축소 (Ctrl+F1)"),
    "ribbon.expand_menu": ("Mở rộng Ribbon (Ctrl+F1)", "Expand the Ribbon (Ctrl+F1)", "리본 메뉴 확장 (Ctrl+F1)"),
    "ribbon.qat_tip": ("Tùy chỉnh Thanh truy cập nhanh", "Customize Quick Access Toolbar", "빠른 실행 도구 모음 사용자 지정"),
    "ribbon.record_macro": ("Ghi Macro", "Record Macro", "매크로 기록"),
    "ribbon.stop_recording": ("Dừng ghi", "Stop Recording", "기록 중지"),
    "ribbon.record_tip": ("Ghi lại thao tác bảng tính thành kịch bản Python", "Record workbook actions into a runnable Python macro script", "통합 문서 작업을 Python 매크로로 기록"),
    "ribbon.stop_tip": ("Dừng ghi macro", "Stop recording macro actions", "매크로 기록 중지"),
    "ribbon.protect_sheet": ("Bảo vệ Sheet", "Protect Sheet", "시트 보호"),
    "ribbon.unprotect_sheet": ("Bỏ BV Sheet", "Unprotect Sheet", "시트 보호 해제"),
    "ribbon.gridlines_hdr": ("Đường lưới", "Gridlines", "눈금선"),
    "ribbon.headings_hdr": ("Tiêu đề", "Headings", "머리글"),
    "ribbon.view_chk": ("Xem", "View", "보기"),
    "ribbon.print_chk": ("In", "Print", "인쇄"),
    # Status bar
    "status.record": ("Ghi", "Record", "기록"),
    "status.recording": ("Đang ghi...", "Recording...", "기록 중..."),
    "status.record_tip": ("Ghi Macro — nhấp để bắt đầu ghi tự động hóa Python", "Record Macro — click to start recording Python automation actions", "매크로 기록 — 클릭하여 자동화 작업 기록"),
    "status.stop_tip": ("Đang ghi macro — nhấp để dừng", "A macro is currently recording — click to stop recording", "매크로 기록 중 — 클릭하여 중지"),
    "status.lan_tip": ("Trạng thái chia sẻ mạng LAN — nhấp để mở Đồng soạn thảo", "LAN sharing status — click to open Co-Authoring & LAN", "LAN 공유 상태 — 클릭하여 공동 작업 열기"),
    "status.zoom_out": ("Thu nhỏ", "Zoom Out", "축소"),
    "status.zoom_in": ("Phóng to", "Zoom In", "확대"),
    "status.zoom": ("Thu phóng", "Zoom", "확대/축소"),
    "status.customize": ("Tùy chỉnh Thanh trạng thái", "Customize Status Bar", "상태 표시줄 사용자 지정"),
    "status.average": ("Trung bình", "Average", "평균"),
    "status.count": ("Số lượng", "Count", "개수"),
    "status.numerical_count": ("Đếm số", "Numerical Count", "숫자 셀 수"),
    "status.min": ("Nhỏ nhất", "Minimum", "최소값"),
    "status.max": ("Lớn nhất", "Maximum", "최대값"),
    "status.sum": ("Tổng", "Sum", "합계"),
    "status.min_short": ("TN", "Min", "최소"),
    "status.max_short": ("LN", "Max", "최대"),
    "status.view.normal": ("Bình thường", "Normal", "기본"),
    "status.view.page_layout": ("Bố cục trang", "Page Layout", "페이지 레이아웃"),
    "status.view.page_break_preview": ("Xem ngắt trang", "Page Break Preview", "페이지 나누기 미리 보기"),
    "zoom.title": ("Thu phóng", "Zoom", "확대/축소"),
    "zoom.mag": ("Tỷ lệ thu phóng", "Magnification", "배율"),
    "zoom.fit_sel": ("Vừa vùng chọn", "Fit selection", "선택 영역에 맞춤"),
    "zoom.custom": ("Tùy chỉnh:", "Custom:", "사용자 지정:"),
    # Formula bar & sheet tabs
    "fb.name_tip": ("Hộp tên — nhập địa chỉ (vd: B2, A1:C5) hoặc Tên đã đặt rồi bấm Enter", "Name Box — enter cell/range address (e.g. B2, A1:C5) or defined name", "이름 상자 — 셀/범위 주소 또는 정의된 이름 입력"),
    "fb.cancel_tip": ("Hủy nhập (Esc)", "Cancel entry (Esc)", "입력 취소 (Esc)"),
    "fb.enter_tip": ("Xác nhận nhập (Enter)", "Confirm entry (Enter)", "입력 확인 (Enter)"),
    "fb.fn_tip": ("Chèn hàm (Shift+F3)", "Insert Function (Shift+F3)", "함수 삽입 (Shift+F3)"),
    "fb.expand_tip": ("Mở rộng / Thu gọn thanh công thức (Ctrl+Shift+U)", "Expand / Collapse Formula Bar (Ctrl+Shift+U)", "수식 입력줄 확장/축소 (Ctrl+Shift+U)"),
    "fb.placeholder": ("Nhập giá trị hoặc công thức (=SUM(A1:A10))...", "Enter value or formula (=SUM(A1:A10))...", "값 또는 수식 입력 (=SUM(A1:A10))..."),
    "tabs.prev_tip": ("Cuộn thẻ trang tính sang trái", "Scroll sheet tabs left (Ctrl+Click: first; Right-click: sheet list)", "시트 탭 왼쪽 스크롤"),
    "tabs.next_tip": ("Cuộn thẻ trang tính sang phải", "Scroll sheet tabs right (Ctrl+Click: last; Right-click: sheet list)", "시트 탭 오른쪽 스크롤"),
    "tabs.add_tip": ("Trang tính mới", "New sheet", "새 시트"),
    "tabs.insert": ("Chèn...", "Insert...", "삽입..."),
    "tabs.delete": ("Xóa", "Delete", "삭제"),
    "tabs.rename": ("Đổi tên", "Rename", "이름 바꾸기"),
    "tabs.move_copy": ("Di chuyển hoặc Sao chép...", "Move or Copy...", "이동/복사..."),
    "tabs.tab_color": ("Màu thẻ", "Tab Color", "탭 색"),
    "tabs.no_color": ("Không màu", "No Color", "색 없음"),
    "tabs.hide": ("Ẩn", "Hide", "숨기기"),
    "tabs.unhide": ("Hiện...", "Unhide...", "숨기기 취소..."),
    "tabs.select_all": ("Chọn tất cả sheet", "Select All Sheets", "모든 시트 선택"),
    "tabs.unhide_title": ("Hiện trang tính", "Unhide", "숨기기 취소"),
    "tabs.unhide_prompt": ("Chọn trang tính cần hiện:", "Unhide sheet:", "표시할 시트 선택:"),
    # Backstage
    "bs.subtitle": ("Bảng tính Desktop", "Desktop Spreadsheet", "데스크톱 스프레드시트"),
    "bs.back": ("<  Quay lại", "<  Back", "<  뒤로"),
    "bs.back_tip": ("Quay về bảng tính (Esc)", "Return to workbook (Esc)", "통합 문서로 돌아가기 (Esc)"),
    "bs.sec.Info": ("Thông tin", "Info", "정보"),
    "bs.sec.New": ("Mới", "New", "새로 만들기"),
    "bs.sec.Open": ("Mở", "Open", "열기"),
    "bs.sec.Save": ("Lưu", "Save", "저장"),
    "bs.sec.Print": ("In", "Print", "인쇄"),
    "bs.sec.Options": ("Tùy chọn", "Options", "옵션"),
    "bs.sec.Close": ("Đóng", "Close", "닫기"),
    "bs.lang_lbl": ("Ngôn ngữ giao diện:", "Interface Language:", "UI 언어:"),
    "bs.theme_lbl": ("Giao diện ứng dụng:", "App Theme:", "앱 테마:"),
    "bs.theme.colorful": ("Màu ứng dụng", "Colorful", "컬러"),
    "bs.theme.white": ("Trắng sáng", "White", "화이트"),
    "bs.theme.dark": ("Tối xám", "Dark", "다크"),
    "bs.title.Info": ("Thông tin sổ tính", "Workbook Info", "통합 문서 정보"),
    "bs.title.New": ("Tạo mới", "New", "새로 만들기"),
    "bs.title.Open": ("Mở tài liệu", "Open", "열기"),
    "bs.title.Save": ("Lưu", "Save", "저장"),
    "bs.title.Print": ("In & Xem trước", "Print", "인쇄"),
    "bs.title.Options": ("Tùy chọn HMS-ECELL", "Excel Options", "HMS-ECELL 옵션"),
    "bs.title.Close": ("Đóng sổ tính", "Close", "닫기"),
    # Banners & Status
    "app.trust_msg": (
        "CẢNH BÁO BẢO MẬT: Kết nối dữ liệu ngoài WEBSERVICE đã bị vô hiệu hóa.",
        "SECURITY WARNING: External WEBSERVICE data connections have been disabled.",
        "보안 경고: 외부 WEBSERVICE 데이터 연결이 비활성화되었습니다.",
    ),
    "app.trust_enable": ("Bật nội dung", "Enable Content", "콘텐츠 사용"),
    "app.dismiss": ("Bỏ qua", "Dismiss", "닫기"),
    "app.lan_req": ("Xin quyền cùng chỉnh sửa", "Request Co-Edit", "공동 편집 요청"),
    "app.lan_reload": ("Tải lại bản mới nhất", "Reload Latest", "최신 버전 다시 로드"),
    "app.lan_takeover": ("Nhận làm Máy chủ để sửa tiếp", "Take Over as Host", "호스트 권한 인계"),
    "app.lan_save_copy": ("Lưu bản sao...", "Save a Copy...", "사본 저장..."),
    "app.lan_keep_ro": ("Giữ Chỉ đọc", "Keep Read-Only", "읽기 전용 유지"),
    "app.ro_tag": ("[Chỉ đọc]", "[Read-Only]", "[읽기 전용]"),
}


def t(key: str, *, lang: str | None = None, **kwargs: Any) -> str:
    """Lookup shared i18n key by ``vi``/``en``/``ko`` and optionally format kwargs."""
    entry = _CATALOG.get(key)
    if entry is None:
        raw = key
    else:
        raw = tr(entry[0], entry[1], entry[2], lang=lang)
    return raw.format(**kwargs) if kwargs else raw


def localized_tab_label(tab_id: str, default_label: str = "", lang: str | None = None) -> str:
    entry = _RIBBON_TABS.get(tab_id)
    if entry is None:
        return default_label
    return tr(entry[0], entry[1], entry[2], lang=lang)


def localized_group_label(group_id: str, default_label: str = "", lang: str | None = None) -> str:
    entry = _RIBBON_GROUPS.get(group_id)
    if entry is None:
        return default_label
    return tr(entry[0], entry[1], entry[2], lang=lang)


def localized_cmd_label(cmd_id: str, default_label: str = "", lang: str | None = None) -> str:
    entry = _RIBBON_CMDS.get(cmd_id)
    if entry is None:
        return default_label
    return tr(entry[0], entry[1], entry[2], lang=lang)


def localized_number_presets(lang: str | None = None) -> list[tuple[str, str]]:
    return [(tr(vi, en, ko, lang=lang), pat) for vi, en, ko, pat in _NUMBER_PRESETS_TR]


def localized_mode_label(raw_mode: str, lang: str | None = None) -> str:
    entry = _MODE_LABELS.get(raw_mode)
    if entry is None:
        return str(raw_mode)
    return tr(entry[0], entry[1], entry[2], lang=lang)
