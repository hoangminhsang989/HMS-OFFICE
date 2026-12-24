"""Suite-wide tri-lingual localization engine (Vietnamese primary/default, English, Korean)."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

from hms_office.branding import suite_data_dir
from hms_office.common.runtime_paths import SuiteRuntimePaths

DEFAULT_LANGUAGE = "vi"
SUPPORTED_LANGUAGES: tuple[tuple[str, str], ...] = (
    ("vi", "Tiếng Việt"),
    ("en", "English"),
    ("ko", "한국어"),
)
_SUPPORTED_CODES = frozenset(code for code, _ in SUPPORTED_LANGUAGES)
_ACTIVE_LANGUAGE: str | None = None


def normalize_language(code: str | None) -> str:
    """Normalize arbitrary locale strings into ``vi``, ``en``, or ``ko`` (default ``vi``)."""
    raw = (code or "").strip().lower()
    if raw.startswith("en"):
        return "en"
    if raw.startswith("ko") or raw.startswith("kr"):
        return "ko"
    if raw in _SUPPORTED_CODES or raw.startswith("vi"):
        return "vi"
    return DEFAULT_LANGUAGE


def _settings_path(paths: SuiteRuntimePaths | None = None) -> Path:
    if paths is not None:
        return paths.data_dir.parent / "settings.json"
    return suite_data_dir() / "settings.json"


def load_persisted_setting(key: str, default: Any = None, paths: SuiteRuntimePaths | None = None) -> Any:
    """Load an arbitrary key from shared suite ``settings.json``."""
    cfg = _settings_path(paths)
    if cfg.is_file():
        try:
            data = json.loads(cfg.read_text(encoding="utf-8"))
            if isinstance(data, dict) and key in data:
                return data[key]
        except (OSError, ValueError):
            pass
    return default


def save_persisted_setting(key: str, value: Any, paths: SuiteRuntimePaths | None = None) -> Any:
    """Persist an arbitrary JSON-serializable key atomically to shared suite ``settings.json``."""
    cfg = _settings_path(paths)
    cfg.parent.mkdir(parents=True, exist_ok=True)
    data: dict[str, Any] = {}
    if cfg.is_file():
        try:
            old = json.loads(cfg.read_text(encoding="utf-8"))
            if isinstance(old, dict):
                data = old
        except (OSError, ValueError):
            data = {}
    data[key] = value
    tmp = cfg.parent / f".settings.{os.getpid()}.tmp"
    tmp.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, cfg)
    return value


def load_persisted_language(paths: SuiteRuntimePaths | None = None) -> str:
    """Load saved language preference from shared suite ``settings.json`` (default ``vi``)."""
    val = load_persisted_setting("language", None, paths)
    if val:
        return normalize_language(str(val))
    return DEFAULT_LANGUAGE


def save_persisted_language(lang: str, paths: SuiteRuntimePaths | None = None) -> str:
    """Persist language code atomically to shared suite ``settings.json``."""
    clean = normalize_language(lang)
    save_persisted_setting("language", clean, paths)
    return clean


def get_suite_language(paths: SuiteRuntimePaths | None = None) -> str:
    """Return active UI language: env override -> active in-process -> saved config -> ``vi``."""
    env_lang = os.environ.get("HMS_ESUITE_LANG")
    if env_lang:
        return normalize_language(env_lang)
    if _ACTIVE_LANGUAGE is not None:
        return _ACTIVE_LANGUAGE
    return load_persisted_language(paths)


def set_suite_language(lang: str, paths: SuiteRuntimePaths | None = None, *, persist: bool = True) -> str:
    """Switch active UI language and optionally save to ``settings.json``."""
    global _ACTIVE_LANGUAGE
    clean = normalize_language(lang)
    _ACTIVE_LANGUAGE = clean
    if persist:
        save_persisted_language(clean, paths)
    return clean


def tr(vi: str, en: str = "", ko: str = "", *, lang: str | None = None) -> str:
    """Return localized string with Vietnamese (``vi``) as primary default."""
    code = normalize_language(lang) if lang is not None else get_suite_language()
    if code == "en":
        return en or vi
    if code == "ko":
        return ko or en or vi
    return vi


_CATALOG: dict[str, tuple[str, str, str]] = {
    "ribbon.file": ("Tệp", "File", "파일"),
    "ribbon.collapse_tip": (
        "Thu gọn / Mở rộng Ribbon (Ctrl+F1)",
        "Collapse / Expand Ribbon (Ctrl+F1)",
        "리본 접기 / 펼치기 (Ctrl+F1)",
    ),
    "ribbon.lang_tip": (
        "Chuyển ngôn ngữ giao diện (Việt / Anh / Hàn)",
        "Switch UI Language (VI / EN / KO)",
        "UI 언어 전환 (베트남어 / 영어 / 한국어)",
    ),
    "status.ready": ("Sẵn sàng", "Ready", "준비"),
    "status.readonly": ("[Chỉ đọc]", "[Read-Only]", "[읽기 전용]"),
    "status.saved": ("Đã lưu: {name}", "Saved: {name}", "저장됨: {name}"),
    "status.exported_pdf": ("Đã xuất PDF: {name}", "Exported PDF: {name}", "PDF 내보내기 완료: {name}"),
    "status.lan_host": ("LAN Máy chủ: {url}", "LAN Host: {url}", "LAN 호스트: {url}"),
    "status.lan_readonly": ("LAN Chỉ đọc (Máy chủ: {host})", "LAN Read-Only (Host: {host})", "LAN 읽기 전용 (호스트: {host})"),
    "status.lan_waiting": ("LAN: Đang chờ {host} duyệt...", "LAN: Waiting for {host} approval...", "LAN: {host} 승인 대기 중..."),
    "status.lan_coedit": ("LAN Đồng chỉnh sửa ({host})", "LAN Co-Editing ({host})", "LAN 공동 편집 ({host})"),
    "status.lan_ended": ("LAN Host đã đóng", "LAN Host closed", "LAN 호스트 종료됨"),
    "status.lan_host_banner": (
        "Đang chia sẻ LAN (Máy chủ đầu tiên) tại {url} — Máy khác mở tệp này có thể xin quyền cùng sửa hoặc chỉ đọc.",
        "Sharing on LAN (Primary Host) at {url} — Other PCs opening this file can request co-edit or open read-only.",
        "LAN 공유 중(주 호스트) {url} — 다른 PC에서 공동 편집을 요청하거나 읽기 전용으로 열 수 있습니다.",
    ),
    "status.lan_ro_banner": (
        "Đang mở ở chế độ CHỈ ĐỌC vì máy chủ {host} đang giữ tệp.",
        "Opened in READ-ONLY mode because host {host} holds this file.",
        "{host} 호스트가 파일을 사용 중이므로 읽기 전용 모드로 열렸습니다.",
    ),
    "status.lan_ro_action": ("Xin quyền cùng sửa", "Request Co-Edit", "공동 편집 요청"),
    "bs.back": ("←  Quay lại", "←  Back", "←  뒤로"),
    "bs.nav.info": ("Thông tin", "Info", "정보"),
    "bs.nav.new": ("Tạo mới", "New", "새로 만들기"),
    "bs.nav.open": ("Mở tệp", "Open", "열기"),
    "bs.nav.save": ("Lưu", "Save", "저장"),
    "bs.nav.save_as": ("Lưu thành...", "Save As...", "다른 이름으로 저장..."),
    "bs.nav.print": ("In / Xuất PDF", "Print / Export PDF", "인쇄 / PDF 내보내기"),
    "bs.nav.options": ("Tùy chọn", "Options", "옵션"),
    "bs.blank_title": ("Tài liệu trống", "Blank Document", "빈 문서"),
    "bs.blank_sub": ("Tạo mới {title}", "Create new {title}", "새 {title} 만들기"),
    "bs.new_heading": ("Chọn mẫu để tạo mới", "Choose a template", "새 문서 서식 선택"),
    "bs.recent_heading": ("Tài liệu gần đây", "Recent Documents", "최근 문서"),
    "bs.browse": ("Duyệt máy tính...", "Browse PC...", "PC 찾아보기..."),
    "bs.save_h": ("Lưu tài liệu", "Save Document", "문서 저장"),
    "bs.save_d": ("Lưu nhanh các thay đổi hiện tại vào tệp đang mở.", "Quickly save current changes to the active file.", "현재 변경 내용을 열린 파일에 바로 저장합니다."),
    "bs.save_b": ("Lưu ngay", "Save Now", "지금 저장"),
    "bs.saveas_h": ("Lưu thành bản sao", "Save a Copy", "복사본 저장"),
    "bs.saveas_d": ("Chọn thư mục và tên tệp mới để lưu bản sao.", "Choose a folder and new filename to save a copy.", "새 폴더와 파일 이름을 선택해 복사본을 저장합니다."),
    "bs.saveas_b": ("Lưu thành...", "Save As...", "다른 이름으로 저장..."),
    "bs.print_h": ("In ấn & Xuất PDF", "Print & Export PDF", "인쇄 및 PDF 내보내기"),
    "bs.print_b": ("In trực tiếp...", "Print...", "직접 인쇄..."),
    "bs.pdf_b": ("Xuất tệp PDF...", "Export PDF...", "PDF 내보내기..."),
    "bs.print_now": ("In ngay", "Print Now", "지금 인쇄"),
    "bs.print_copies": ("Số bản in:", "Copies:", "인쇄 매수:"),
    "bs.print_paper": ("Khổ giấy:", "Paper Size:", "용지 크기:"),
    "bs.print_orient": ("Hướng giấy:", "Orientation:", "용지 방향:"),
    "bs.print_portrait": ("Hướng dọc (Portrait)", "Portrait", "세로 방향"),
    "bs.print_landscape": ("Hướng ngang (Landscape)", "Landscape", "가로 방향"),
    "bs.print_margins": ("Lề trang:", "Margins:", "여백:"),
    "bs.print_margin_normal": ("Lề chuẩn", "Normal Margins", "표준 여백"),
    "bs.print_margin_narrow": ("Lề hẹp", "Narrow Margins", "좁은 여백"),
    "bs.print_margin_wide": ("Lề rộng", "Wide Margins", "넓은 여백"),
    "bs.print_preview": ("Xem trước bản in", "Print Preview", "인쇄 미리 보기"),
    "bs.info_actions": ("Thao tác nhanh", "Quick Actions", "빠른 작업"),
    "bs.info_props": ("Thuộc tính tài liệu", "Document Properties", "문서 속성"),
    "bs.info_app_type": ("Ứng dụng:", "Application:", "응용 프로그램:"),
    "bs.info_status": ("Trạng thái:", "Status:", "상태:"),
    "bs.info_clean": ("Đã lưu / Sạch", "Saved / Clean", "저장됨"),
    "bs.info_dirty": ("Có thay đổi chưa lưu", "Unsaved changes", "저장되지 않은 변경 내용"),
    "bs.info_lan": ("Chia sẻ LAN:", "LAN Co-Editing:", "LAN 공동 편집:"),
    "bs.info_lan_local": ("Cá nhân (Nội bộ)", "Private (Local)", "개인 (로컬)"),
    "bs.opt_h": ("Tùy chọn {name}", "{name} Options", "{name} 옵션"),
    "bs.opt_lang": ("Ngôn ngữ giao diện:", "UI Language:", "화면 언어:"),
    "bs.opt_theme": ("Giao diện Office:", "Office Theme:", "Office 테마:"),
    "bs.opt_autosave": ("Tự động sao lưu mỗi:", "AutoSave interval:", "자동 저장 간격:"),
    "bs.opt_minutes": (" phút", " min", " 분"),
    "bs.theme.colorful": ("Màu ứng dụng", "Colorful", "컬러풀 (앱 색상)"),
    "bs.theme.white": ("Sáng tối giản", "White", "화이트 (밝은 테마)"),
    "bs.theme.dark": ("Tối xám", "Dark Gray", "다크 그레이 (어두운 테마)"),
    "bs.doc_unsaved": ("Chưa lưu trên đĩa", "Not saved to disk", "디스크에 저장되지 않음"),
    "bs.doc_summary": ("Tài liệu: {title}\nĐường dẫn: {loc}", "Document: {title}\nPath: {loc}", "문서: {title}\n경로: {loc}"),
    "lan.open_title": ("Tệp đang được máy khác mở trong mạng LAN", "File in use on LAN", "LAN에서 다른 PC가 파일 사용 중"),
    "lan.open_body": (
        "<b>{doc}</b> hiện đang được mở bởi máy chủ <b>{host}</b> ({user}).\n\nVui lòng chọn chế độ mở tệp:",
        "<b>{doc}</b> is currently opened by host <b>{host}</b> ({user}).\n\nChoose how to open this file:",
        "<b>{doc}</b> 파일이 호스트 <b>{host}</b>({user})에서 열려 있습니다.\n\n열기 모드를 선택하세요:",
    ),
    "lan.req_coedit": ("1. Xin quyền cùng chỉnh sửa", "1. Request Co-Editing", "1. 공동 편집 요청"),
    "lan.open_ro": ("2. Mở chỉ đọc file", "2. Open Read-Only", "2. 읽기 전용으로 열기"),
    "lan.cancel": ("Hủy", "Cancel", "취소"),
    "lan.host_req_title": ("Yêu cầu cùng chỉnh sửa qua mạng LAN", "LAN Co-Editing Request", "LAN 공동 편집 요청"),
    "lan.host_req_body": (
        "Máy <b>{machine}</b> (người dùng <b>{user}</b>, IP {ip}) đang xin quyền cùng chỉnh sửa tệp <b>{doc}</b>.",
        "PC <b>{machine}</b> (user <b>{user}</b>, IP {ip}) requests permission to co-edit <b>{doc}</b>.",
        "PC <b>{machine}</b>(사용자 <b>{user}</b>, IP {ip})가 <b>{doc}</b> 공동 편집 권한을 요청합니다.",
    ),
    "lan.allow": ("Cho phép cùng sửa", "Allow Co-Edit", "공동 편집 허용"),
    "lan.ro": ("Chỉ đọc", "Read-Only", "읽기 전용"),
    "lan.deny": ("Từ chối", "Deny", "거부"),
    "close.unsaved_title": ("Lưu thay đổi?", "Save changes?", "변경 내용을 저장하시겠습니까?"),
    "close.unsaved_body": (
        "Bạn có muốn lưu các thay đổi cho \"{doc}\" trước khi đóng không?",
        "Do you want to save your changes to \"{doc}\" before closing?",
        "닫기 전에 \"{doc}\"의 변경 내용을 저장하시겠습니까?",
    ),
    "close.save": ("Lưu", "Save", "저장"),
    "close.dont_save": ("Không lưu", "Don't Save", "저장 안 함"),
    "close.cancel": ("Hủy", "Cancel", "취소"),
    "zoom.title": ("Thu phóng", "Zoom", "확대/축소"),
    "zoom.custom": ("Tỷ lệ tùy chỉnh:", "Percent:", "사용자 지정(%):"),
    "zoom.out_tip": ("Thu nhỏ (Ctrl+-)", "Zoom Out (Ctrl+-)", "축소 (Ctrl+-)"),
    "zoom.in_tip": ("Phóng to (Ctrl+=)", "Zoom In (Ctrl+=)", "확대 (Ctrl+=)"),
    "zoom.btn_tip": ("Nhấn để chọn tỷ lệ thu phóng", "Click to open Zoom dialog", "클릭하여 확대/축소 비율 선택"),
    "status.autorecovered": ("Đã tự động sao lưu khôi phục ({time})", "AutoRecover saved ({time})", "자동 복구 저장됨 ({time})"),
}


def t(key: str, *, lang: str | None = None, **kwargs: Any) -> str:
    """Lookup translation entry ``key`` and optionally format kwargs."""
    entry = _CATALOG.get(key)
    if entry is None:
        return key
    val = tr(entry[0], entry[1], entry[2], lang=lang)
    return val.format(**kwargs) if kwargs else val
