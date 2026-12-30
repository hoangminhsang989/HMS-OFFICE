"""Central brand registry, modified Office names, and recent-files store for HMS-OFICE."""

from __future__ import annotations

from dataclasses import dataclass
import json
import os
from pathlib import Path
import sys
from typing import Any

from hms_office.common.runtime_paths import portable_data_root, write_small_json

SUITE_BRAND_NAME = "HMS-ESUITE"
SUITE_VERSION = "0.1.10"


@dataclass(frozen=True, slots=True)
class AppBrandSpec:
    """Identity, naming, color accent, file types, and launch targets for an HMS-OFICE app."""

    key: str
    name: str
    replaces_label: str
    tagline: str
    monogram: str
    accent: str
    accent_dark: str
    accent_hover: str
    accent_tint: str
    exe_name: str
    icon_filename: str
    extensions: tuple[str, ...]
    module_entry: str
    prog_id: str
    default_doc_title: str
    refused_extensions: tuple[str, ...] = ()  # only opened to say why the program cannot read them


APP_SPECS: tuple[AppBrandSpec, ...] = (
    AppBrandSpec(
        key="esuite",
        name="HMS-ESUITE",
        replaces_label="Microsoft Office Hub",
        tagline="Trung tâm quản lý toàn bộ ứng dụng và tài liệu văn phòng",
        monogram="ES",
        accent="#1F2937",
        accent_dark="#111827",
        accent_hover="#374151",
        accent_tint="#E5E9F0",
        exe_name="hms-esuite.exe",
        icon_filename="hms_esuite.ico",
        extensions=(),
        module_entry="hms_office.hub",
        prog_id="HMSEsuite.Hub.1",
        default_doc_title="HMS-ESUITE",
    ),
    AppBrandSpec(
        key="edoc",
        name="HMS-EDOC",
        replaces_label="Microsoft Word",
        tagline="Soạn thảo văn bản phân trang, kiểu chữ, bảng biểu & xuất PDF",
        monogram="ED",
        accent="#0F766E",
        accent_dark="#0B5750",
        accent_hover="#12908A",
        accent_tint="#DDF3F0",
        exe_name="hms-edoc.exe",
        icon_filename="hms_edoc.ico",
        extensions=(".docx", ".dotx", ".doc", ".rtf", ".txt", ".html"),
        module_entry="hms_office.werd",
        prog_id="HMSEdoc.Document.1",
        default_doc_title="Document1",
    ),
    AppBrandSpec(
        key="ecell",
        name="HMS-ECELL",
        replaces_label="Microsoft Excel",
        tagline="Bảng tính 1 triệu dòng, công thức, Pivot, Power Query & LAN Co-Edit",
        monogram="EC",
        accent="#4338CA",
        accent_dark="#3529A0",
        accent_hover="#5B50E6",
        accent_tint="#E8E7FB",
        exe_name="hms-ecell.exe",
        icon_filename="hms_ecell.ico",
        extensions=(".xlsx", ".xlsm", ".xlsb", ".xls", ".ods", ".csv"),
        module_entry="hms_excel",
        prog_id="HMSExcel.Application",
        default_doc_title="Book1",
    ),
    AppBrandSpec(
        key="eshow",
        name="HMS-ESHOW",
        replaces_label="Microsoft PowerPoint",
        tagline="Thiết kế slide, hiệu ứng chuyển cảnh, ghi chú & trình chiếu",
        monogram="SH",
        accent="#D6246E",
        accent_dark="#A31750",
        accent_hover="#E84C8B",
        accent_tint="#FDE6EF",
        exe_name="hms-eshow.exe",
        icon_filename="hms_eshow.ico",
        extensions=(".pptx", ".potx", ".ppsx"),
        module_entry="hms_office.ppoint",
        prog_id="HMSEshow.Presentation.1",
        default_doc_title="Presentation1",
    ),
    AppBrandSpec(
        key="email",
        name="HMS-EMAIL",
        replaces_label="Microsoft Outlook",
        tagline="Email IMAP/SMTP, lịch hẹn, danh bạ & quản lý công việc",
        monogram="EM",
        accent="#C8480A",
        accent_dark="#983505",
        accent_hover="#E35F1C",
        accent_tint="#FDEBE0",
        exe_name="hms-email.exe",
        icon_filename="hms_email.ico",
        extensions=(".eml", ".msg", ".ics", ".vcf", ".hmail"),
        module_entry="hms_office.outlok",
        prog_id="HMSEmail.MailClient.1",
        default_doc_title="Hộp thư HMS-EMAIL",
    ),
    AppBrandSpec(
        key="edata",
        name="HMS-EDATA",
        replaces_label="Microsoft Access",
        tagline="Cơ sở dữ liệu, thiết kế bảng, quan hệ, SQL, Form & Báo cáo PDF",
        monogram="DB",
        accent="#8B1A87",
        accent_dark="#6A1267",
        accent_hover="#A92CA4",
        accent_tint="#F8E6F7",
        exe_name="hms-edata.exe",
        icon_filename="hms_edata.ico",
        extensions=(".hdb", ".sqlite", ".db"),
        refused_extensions=(".accdb", ".mdb"),
        module_entry="hms_office.axess",
        prog_id="HMSEdata.Database.1",
        default_doc_title="Database1.hdb",
    ),
    AppBrandSpec(
        key="eprint",
        name="HMS-EPRINT",
        replaces_label="Microsoft Publisher",
        tagline="Chế bản in ấn, lề xén Bleed/Crop Marks, mẫu tờ rơi & danh thiếp",
        monogram="PR",
        accent="#0369A1",
        accent_dark="#02507B",
        accent_hover="#0A84C6",
        accent_tint="#E0F1FA",
        exe_name="hms-eprint.exe",
        icon_filename="hms_eprint.ico",
        extensions=(".hpub",),
        module_entry="hms_office.publi",
        prog_id="HMSEprint.Publication.1",
        default_doc_title="Publication1",
    ),
    AppBrandSpec(
        key="enote",
        name="HMS-ENOTE",
        replaces_label="Microsoft OneNote",
        tagline="Sổ tay phân cấp, khung ghi chú tự do, vẽ mực Bézier & tìm kiếm nhanh",
        monogram="EN",
        accent="#4D7C0F",
        accent_dark="#39600A",
        accent_hover="#649A1C",
        accent_tint="#EEF6DE",
        exe_name="hms-enote.exe",
        icon_filename="hms_enote.ico",
        extensions=(".hnote",),
        module_entry="hms_office.onote",
        prog_id="HMSEnote.Notebook.1",
        default_doc_title="Sổ tay HMS-ENOTE",
    ),
    AppBrandSpec(
        key="epdf",
        name="HMS-EPDF",
        replaces_label="Adobe Acrobat / Foxit PDF",
        tagline="Đọc, chú thích, ký tên, gộp/tách, che mật, bảo vệ AES-256 & chuyển đổi PDF",
        monogram="PD",
        accent="#6B3410",
        accent_dark="#4E250A",
        accent_hover="#8A4A1E",
        accent_tint="#F6EADF",
        exe_name="hms-epdf.exe",
        icon_filename="hms_epdf.ico",
        extensions=(".pdf",),
        module_entry="hms_office.epdf",
        prog_id="HMSEpdf.Document.1",
        default_doc_title="Document.pdf",
    ),
)

APP_SPEC_BY_KEY: dict[str, AppBrandSpec] = {spec.key: spec for spec in APP_SPECS}

_LOCALIZED_META: dict[str, dict[str, tuple[str, str, str]]] = {
    "esuite": {
        "replaces": ("Bộ Office Hub", "Microsoft Office Hub", "Microsoft Office 허브"),
        "tagline": (
            "Trung tâm quản lý toàn bộ ứng dụng và tài liệu văn phòng",
            "Unified suite launcher and cross-app recent document hub",
            "모든 오피스 앱 및 최근 문서를 관리하는 통합 허브",
        ),
        "doc": ("HMS-ESUITE", "HMS-ESUITE", "HMS-ESUITE"),
    },
    "edoc": {
        "replaces": ("Thay thế Microsoft Word", "Replaces Microsoft Word", "Microsoft Word 대체"),
        "tagline": (
            "Soạn thảo văn bản phân trang, kiểu chữ, bảng biểu & xuất PDF",
            "Paginated word processing, styles, tables, mail merge & PDF",
            "페이지 문서 작성, 스타일, 표, 메일 병합 및 PDF 내보내기",
        ),
        "doc": ("Document1", "Document1", "문서1"),
    },
    "ecell": {
        "replaces": ("Thay thế Microsoft Excel", "Replaces Microsoft Excel", "Microsoft Excel 대체"),
        "tagline": (
            "Bảng tính 1 triệu dòng, công thức, Pivot, Power Query & LAN Co-Edit",
            "1M-row spreadsheet, formulas, Pivot, Power Query & LAN Co-Edit",
            "100만 행 스프레드시트, 수식, 피벗, 파워 쿼리 및 LAN 공동 편집",
        ),
        "doc": ("Book1", "Book1", "통합문서1"),
    },
    "eshow": {
        "replaces": ("Thay thế Microsoft PowerPoint", "Replaces Microsoft PowerPoint", "Microsoft PowerPoint 대체"),
        "tagline": (
            "Thiết kế slide, hiệu ứng chuyển cảnh, ghi chú & trình chiếu",
            "Vector slide designer, transitions, speaker notes & slideshow",
            "벡터 슬라이드 디자인, 화면 전환, 발표자 노트 및 슬라이드 쇼",
        ),
        "doc": ("Presentation1", "Presentation1", "프레젠테이션1"),
    },
    "email": {
        "replaces": ("Thay thế Microsoft Outlook", "Replaces Microsoft Outlook", "Microsoft Outlook 대체"),
        "tagline": (
            "Email IMAP/SMTP, lịch hẹn, danh bạ & quản lý công việc",
            "IMAP/SMTP email, calendar events, contacts & task organizer",
            "IMAP/SMTP 이메일, 일정, 연락처 및 작업 관리",
        ),
        "doc": ("Hộp thư HMS-EMAIL", "HMS-EMAIL Inbox", "HMS-EMAIL 받은 편지함"),
    },
    "edata": {
        "replaces": ("Thay thế Microsoft Access", "Replaces Microsoft Access", "Microsoft Access 대체"),
        "tagline": (
            "Cơ sở dữ liệu, thiết kế bảng, quan hệ, SQL, Form & Báo cáo PDF",
            "Relational database, table design, FK graph, SQL, forms & PDF",
            "관계형 데이터베이스, 테이블 설계, SQL, 폼 및 PDF 보고서",
        ),
        "doc": ("Database1.hdb", "Database1.hdb", "Database1.hdb"),
    },
    "eprint": {
        "replaces": ("Thay thế Microsoft Publisher", "Replaces Microsoft Publisher", "Microsoft Publisher 대체"),
        "tagline": (
            "Chế bản in ấn, lề xén Bleed/Crop Marks, mẫu tờ rơi & danh thiếp",
            "Print DTP layout, bleed & crop marks, flyers & business cards",
            "인쇄 DTP 레이아웃, 재단선/도련 표시, 전단지 및 명함 템플릿",
        ),
        "doc": ("Publication1", "Publication1", "출판물1"),
    },
    "enote": {
        "replaces": ("Thay thế Microsoft OneNote", "Replaces Microsoft OneNote", "Microsoft OneNote 대체"),
        "tagline": (
            "Sổ tay phân cấp, khung ghi chú tự do, vẽ mực Bézier & tìm kiếm nhanh",
            "Hierarchical notebooks, freeform containers, Bézier ink & search",
            "계층형 노트북, 자유 메모 컨테이너, 베지어 잉크 및 빠른 검색",
        ),
        "doc": ("Sổ tay HMS-ENOTE", "HMS-ENOTE Notebook", "HMS-ENOTE 전자 필기장"),
    },
    "epdf": {
        "replaces": ("Thay thế Adobe Acrobat / Foxit PDF", "Replaces Adobe Acrobat / Foxit PDF", "Adobe Acrobat / Foxit PDF 대체"),
        "tagline": (
            "Đọc, chú thích, ký tên, gộp/tách, che mật, bảo vệ AES-256 & chuyển đổi PDF",
            "View, annotate, sign, merge/split, redact, AES-256 protect & convert PDF",
            "PDF 보기, 주석, 서명, 병합/분할, 교정, AES-256 암호화 및 변환",
        ),
        "doc": ("Document.pdf", "Document.pdf", "문서.pdf"),
    },
}


def _pick_lang_tuple(tup: tuple[str, str, str], lang: str | None) -> str:
    code = (lang or "vi").strip().lower()
    if code.startswith("en"):
        return tup[1]
    if code.startswith("ko") or code.startswith("kr"):
        return tup[2]
    return tup[0]


def app_replaces_label(spec: AppBrandSpec, lang: str | None = None) -> str:
    """Return localized subtitle indicating what Office app ``spec`` replaces."""
    meta = _LOCALIZED_META.get(spec.key)
    if meta is not None:
        return _pick_lang_tuple(meta["replaces"], lang)
    return spec.replaces_label


def app_tagline(spec: AppBrandSpec, lang: str | None = None) -> str:
    """Return localized tagline for ``spec``."""
    meta = _LOCALIZED_META.get(spec.key)
    if meta is not None:
        return _pick_lang_tuple(meta["tagline"], lang)
    return spec.tagline


def app_default_doc_title(spec: AppBrandSpec, lang: str | None = None) -> str:
    """Return localized untitled document title for ``spec``."""
    meta = _LOCALIZED_META.get(spec.key)
    if meta is not None:
        return _pick_lang_tuple(meta["doc"], lang)
    return spec.default_doc_title


def get_app_spec(key: str) -> AppBrandSpec:
    """Return the brand spec for ``key`` (defaults to ``esuite`` if unknown)."""
    return APP_SPEC_BY_KEY.get(key.strip().lower(), APP_SPEC_BY_KEY["esuite"])


def resolve_app_for_extension(path: str | Path) -> AppBrandSpec | None:
    """Find the HMS-OFICE application owning ``path``'s file extension."""
    ext = Path(path).suffix.lower()
    if not ext:
        return None
    for spec in APP_SPECS:
        if ext in spec.extensions or ext in spec.refused_extensions:
            return spec
    return None


def resolve_launch_command(
    app_key: str,
    file_path: str | None = None,
    *,
    lang: str | None = None,
) -> tuple[list[str], Path | None]:
    """Return ``(argv, cwd)`` to launch an installed or source HMS-OFICE application."""
    spec = get_app_spec(app_key)
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else None
    repo_root = Path(__file__).resolve().parents[1]

    candidates: list[Path] = []
    if exe_dir is not None:
        candidates.append(exe_dir / spec.exe_name)
        candidates.append(exe_dir.parent / spec.key / spec.exe_name)
        candidates.append(exe_dir / spec.key / spec.exe_name)
    if spec.key == "ecell":
        candidates.append(repo_root / "ecell" / "dist" / "hms-ecell-windows-x64" / "hms-ecell.exe")
        candidates.append(repo_root / "dist" / "hms-esuite-win64" / "ecell" / "hms-ecell.exe")
    else:
        candidates.append(repo_root / "dist" / "hms-esuite-win64" / spec.exe_name)
        candidates.append(repo_root / "dist" / f"hms-{spec.key}-windows-x64" / spec.exe_name)
        candidates.append(repo_root / "dist" / "hms-esuite-windows-x64" / spec.exe_name)

    def _with_args(cmd: list[str]) -> list[str]:
        if lang in ("vi", "en", "ko"):
            cmd.extend(["--lang", lang])
        if file_path:
            cmd.append(file_path)
        return cmd

    for cand in candidates:
        if cand.is_file():
            return _with_args([str(cand)]), cand.parent

    if spec.key == "ecell" and (repo_root / "ecell" / "hms_excel").is_dir():
        return _with_args([sys.executable, "-m", "hms_excel"]), repo_root / "ecell"

    return _with_args([sys.executable, "-m", spec.module_entry]), repo_root


def suite_data_dir() -> Path:
    """Return user roaming data directory for HMS-ESUITE shared preferences."""
    portable = portable_data_root()
    if portable is not None:
        return portable
    appdata = os.environ.get("APPDATA")
    if appdata:
        return Path(appdata) / "HMS-ESUITE"
    return Path.home() / ".hms_esuite"


def _write_suite_recent_items(items: list[dict[str, Any]]) -> None:
    ordered = sorted(items, key=lambda x: (0 if x.get("pinned") else 1))
    write_small_json(suite_data_dir() / "recent_suite.json", ordered[:30])


def record_suite_recent_file(app_key: str, file_path: str | Path, title: str | None = None) -> None:
    """Append ``file_path`` to the cross-suite MRU list stored in ``recent_suite.json``."""
    items = load_suite_recent_files()
    p_str = str(Path(file_path).resolve()) if Path(file_path).exists() else str(file_path)
    was_pinned = any(str(x.get("path", "")).lower() == p_str.lower() and bool(x.get("pinned")) for x in items)
    items = [x for x in items if str(x.get("path", "")).lower() != p_str.lower()]
    entry: dict[str, Any] = {
        "app": app_key,
        "path": p_str,
        "title": title or Path(p_str).name,
    }
    if was_pinned:
        entry["pinned"] = True
    items.insert(0, entry)
    _write_suite_recent_items(items)


def load_suite_recent_files() -> list[dict[str, Any]]:
    """Return recent documents recorded across all HMS-OFICE apps (pinned first)."""
    mru_file = suite_data_dir() / "recent_suite.json"
    if not mru_file.is_file():
        return []
    try:
        raw = json.loads(mru_file.read_text(encoding="utf-8"))
        valid = [x for x in raw if isinstance(x, dict)] if isinstance(raw, list) else []
        return sorted(valid, key=lambda x: (0 if x.get("pinned") else 1))
    except (OSError, ValueError):
        return []


def toggle_suite_recent_pin(file_path: str | Path) -> bool:
    """Toggle the ``pinned`` favorite flag for ``file_path`` in ``recent_suite.json``."""
    items = load_suite_recent_files()
    target = str(file_path).lower()
    new_state = False
    found = False
    for entry in items:
        if str(entry.get("path", "")).lower() == target:
            new_state = not bool(entry.get("pinned"))
            entry["pinned"] = new_state
            found = True
            break
    if found:
        _write_suite_recent_items(items)
    return new_state


def clear_suite_recent_files(*, keep_pinned: bool = True) -> int:
    """Clear recent file entries (preserving pinned favorites by default)."""
    items = load_suite_recent_files()
    kept = [x for x in items if keep_pinned and bool(x.get("pinned"))]
    removed = len(items) - len(kept)
    if removed > 0 or not items:
        _write_suite_recent_items(kept)
    return removed


def remove_suite_recent_file(file_path: str | Path) -> bool:
    """Remove ``file_path`` from ``recent_suite.json`` if present."""
    items = load_suite_recent_files()
    target = str(file_path).lower()
    kept = [x for x in items if str(x.get("path", "")).lower() != target]
    if len(kept) == len(items):
        return False
    _write_suite_recent_items(kept)
    return True
