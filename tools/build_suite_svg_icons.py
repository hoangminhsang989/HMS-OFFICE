"""Offline Fluent SVG command icon generator (zero <text> tags) for all HMS-OFICE apps."""

from __future__ import annotations

from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = REPO_ROOT / "resources" / "icons" / "commands"


def _wrap(body: str) -> str:
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">{body}</svg>\n'


_ICONS: dict[str, str] = {
    # Shared File / Edit / View / Collab
    "new_doc": '<path d="M6 3 H14 L19 8 V21 H6 Z" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.7" stroke-linejoin="round"/><path d="M14 3 V8 H19" fill="none" stroke="{{FG}}" stroke-width="1.5"/>',
    "open": '<path d="M3 7 H9 L11 9 H21 V19 H3 Z" fill="{{TINT}}" stroke="{{GOLD}}" stroke-width="1.7" stroke-linejoin="round"/>',
    "save": '<rect x="4" y="4" width="16" height="16" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><rect x="7" y="4" width="10" height="6" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.3"/><rect x="7" y="13" width="10" height="7" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.3"/>',
    "export_pdf": '<path d="M6 3 H14 L18 7 V21 H6 Z" fill="{{SURFACE}}" stroke="{{DANGER}}" stroke-width="1.7"/><path d="M9 13 H15 M9 16.5 H14" stroke="{{DANGER}}" stroke-width="1.8" stroke-linecap="round"/>',
    "print": '<rect x="6" y="3" width="12" height="5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/><rect x="3" y="8" width="18" height="8" rx="2" fill="{{TINT}}" stroke="{{FG}}" stroke-width="1.6"/><rect x="6" y="13" width="12" height="8" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/>',
    "undo": '<path d="M9 8 H4 V3 M4 8 C7 4.5 14 4.5 18 8 C21 11 20 17 15 19.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "redo": '<path d="M15 8 H20 V3 M20 8 C17 4.5 10 4.5 6 8 C3 11 4 17 9 19.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "cut": '<circle cx="7" cy="18" r="2.5" fill="none" stroke="{{FG}}" stroke-width="1.6"/><circle cx="17" cy="18" r="2.5" fill="none" stroke="{{FG}}" stroke-width="1.6"/><path d="M8.5 16 L16 4 M15.5 16 L8 4" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>',
    "copy": '<rect x="8" y="7" width="11" height="14" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/><path d="M6 16 H5 V4 H15 V6" fill="none" stroke="{{MUTED}}" stroke-width="1.6" stroke-linecap="round"/>',
    "paste": '<rect x="5" y="5" width="14" height="16" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/><rect x="9" y="3" width="6" height="4" rx="1" fill="{{GOLD}}"/><path d="M8 11 H16 M8 14.5 H16 M8 18 H13" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round"/>',
    "find": '<circle cx="10.5" cy="10.5" r="5.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.8"/><path d="M15 15 L20 20" stroke="{{ACCENT}}" stroke-width="2.1" stroke-linecap="round"/>',
    "replace": '<circle cx="9" cy="9" r="4.5" fill="none" stroke="{{FG}}" stroke-width="1.6"/><path d="M12.5 12.5 L15.5 15.5" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/><path d="M13 19 H20 L17.5 16.5 M20 19 L17.5 21.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>',
    "lan_share": '<circle cx="6.5" cy="7.5" r="2.5" fill="{{ACCENT}}"/><circle cx="17.5" cy="7.5" r="2.5" fill="{{BLUE}}"/><circle cx="12" cy="17.5" r="2.5" fill="{{GOLD}}"/><path d="M8.5 9.2 L11 15.2 M15.5 9.2 L13 15.2 M9 7.5 H15" stroke="{{FG}}" stroke-width="1.5"/>',
    # Text Formatting
    "bold": '<path d="M7 5 V19 H13.5 C16.2 19 16.2 12 13 12 H7 M12.8 12 C15.8 12 15.8 5 12.8 5 H7" fill="none" stroke="{{FG}}" stroke-width="2.3" stroke-linecap="round" stroke-linejoin="round"/>',
    "italic": '<path d="M10 5 H17 M7 19 H14 M13.5 5 L10.5 19" fill="none" stroke="{{FG}}" stroke-width="2.0" stroke-linecap="round"/>',
    "underline": '<path d="M7 5 V12 C7 15.5 17 15.5 17 12 V5 M5.5 19 H18.5" fill="none" stroke="{{FG}}" stroke-width="1.9" stroke-linecap="round"/>',
    "strikethrough": '<path d="M4.5 12 H19.5 M16 7.5 C15 5 8 5 8 8.2 C8 11 16 11.2 16 15.2 C16 18.8 8.5 18.8 7.5 16" fill="none" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>',
    "font_color": '<path d="M7 16 L12 4 L17 16 M8.6 12 H15.4" fill="none" stroke="{{FG}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/><rect x="4" y="18.5" width="16" height="3" rx="1" fill="{{DANGER}}"/>',
    "highlight": '<path d="M14 4 L20 10 L11 19 H5 V13 Z" fill="{{GOLD}}" fill-opacity="0.35" stroke="{{FG}}" stroke-width="1.6" stroke-linejoin="round"/><rect x="4" y="19" width="16" height="2.5" rx="1" fill="{{GOLD}}"/>',
    "align_left": '<path d="M4 5 H20 M4 9.5 H14 M4 14 H20 M4 18.5 H12" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "align_center": '<path d="M4 5 H20 M7 9.5 H17 M4 14 H20 M8 18.5 H16" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "align_right": '<path d="M4 5 H20 M10 9.5 H20 M4 14 H20 M12 18.5 H20" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "align_justify": '<path d="M4 5 H20 M4 9.5 H20 M4 14 H20 M4 18.5 H20" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "bullets": '<circle cx="5.5" cy="6.5" r="1.4" fill="{{ACCENT}}"/><circle cx="5.5" cy="12" r="1.4" fill="{{ACCENT}}"/><circle cx="5.5" cy="17.5" r="1.4" fill="{{ACCENT}}"/><path d="M9.5 6.5 H20 M9.5 12 H20 M9.5 17.5 H20" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "numbering": '<path d="M4.5 5 V8.5 M4 11.5 H6.5 L4 14 H6.5 M4 17 H6.5 V19.5 H4" fill="none" stroke="{{ACCENT}}" stroke-width="1.5" stroke-linecap="round"/><path d="M9.5 6.5 H20 M9.5 12 H20 M9.5 17.5 H20" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    # Insert / Layout / Review / Media
    "insert_table": '<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M3.5 9.5 H20.5 M3.5 14.5 H20.5 M9.5 4.5 V19.5 M15 4.5 V19.5" stroke="{{FG}}" stroke-width="1.3"/>',
    "insert_image": '<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><circle cx="8.5" cy="9.5" r="2" fill="{{GOLD}}"/><path d="M5 17.5 L10.5 12 L14 15.5 L16.5 13 L19.5 17.5" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linejoin="round"/>',
    "insert_shape": '<rect x="3.5" y="4.5" width="10" height="10" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><circle cx="15" cy="14.5" r="5.5" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.7"/>',
    "insert_textbox": '<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.6" stroke-dasharray="3 2"/><path d="M7.5 8.5 H16.5 M12 8.5 V16" stroke="{{FG}}" stroke-width="1.8" stroke-linecap="round"/>',
    "header_footer": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/><rect x="7" y="5" width="10" height="3" fill="{{ACCENT}}"/><rect x="7" y="16" width="10" height="3" fill="{{BLUE}}"/>',
    "page_break": '<path d="M6 3 V9 H18 V3 M6 21 V15 H18 V21" fill="none" stroke="{{FG}}" stroke-width="1.6"/><path d="M4 12 H20" stroke="{{ACCENT}}" stroke-width="1.8" stroke-dasharray="3 2"/>',
    "comment": '<path d="M4 5 H20 V16 H10 L6 20 V16 H4 Z" fill="{{TINT}}" stroke="{{GOLD}}" stroke-width="1.7" stroke-linejoin="round"/>',
    "track_changes": '<path d="M4 6 H20 M4 11 H14 M4 16 H18" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/><path d="M14 11 L19.5 16.5 M19.5 11 L14 16.5" stroke="{{DANGER}}" stroke-width="1.8" stroke-linecap="round"/>',
    "margins": '<rect x="5" y="3.5" width="14" height="17" rx="1.5" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/><rect x="8" y="6.5" width="8" height="11" fill="none" stroke="{{ACCENT}}" stroke-width="1.4" stroke-dasharray="2.5 2"/>',
    # PowerPoint
    "new_slide": '<rect x="3" y="5" width="18" height="14" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M12 8.5 V15.5 M8.5 12 H15.5" stroke="{{ACCENT}}" stroke-width="2" stroke-linecap="round"/>',
    "slide_show": '<rect x="3" y="4" width="18" height="12" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><polygon points="10,7.5 16,10.5 10,13.5" fill="{{ACCENT}}"/><path d="M12 16 V20 M8 20 H16" stroke="{{FG}}" stroke-width="1.7" stroke-linecap="round"/>',
    "transition": '<rect x="4" y="6" width="10" height="12" rx="1.5" fill="{{SURFACE}}" stroke="{{MUTED}}" stroke-width="1.5"/><rect x="10" y="6" width="10" height="12" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M6 12 H15 L13 9.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/>',
    # Outlook
    "new_mail": '<rect x="3" y="5.5" width="18" height="13" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M4 7 L12 13.5 L20 7" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linejoin="round"/>',
    "reply": '<path d="M9 8 L4 12 L9 16 M4 12 H15 C18.5 12 20 14 20 18" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "calendar": '<rect x="3.5" y="5" width="17" height="15.5" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M3.5 9.5 H20.5 M8 3.5 V6.5 M16 3.5 V6.5" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/><rect x="7" y="12.5" width="3.5" height="3.5" fill="{{ACCENT}}"/><rect x="13" y="12.5" width="3.5" height="3.5" fill="{{BLUE}}"/>',
    "contacts": '<circle cx="11" cy="8.5" r="3.2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M5.5 19 C5.5 15 16.5 15 16.5 19" fill="none" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linecap="round"/><path d="M19 6 V18" stroke="{{GOLD}}" stroke-width="2" stroke-linecap="round"/>',
    "tasks": '<rect x="4" y="4" width="16" height="16" rx="2.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M7.5 12 L10.5 15 L16.5 8.5" fill="none" stroke="{{ACCENT}}" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/>',
    "sync_mail": '<path d="M19 9 A7.5 7.5 0 0 0 6 7 M5 15 A7.5 7.5 0 0 0 18 17" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round"/><path d="M16 9 H19.5 V5.5 M8 15 H4.5 V18.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.8" stroke-linecap="round"/>',
    # Access
    "db_table": '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><rect x="3.5" y="4" width="17" height="5" fill="{{ACCENT}}"/><path d="M3.5 13 H20.5 M10 9 V20" stroke="{{FG}}" stroke-width="1.4"/>',
    "db_query": '<rect x="3.5" y="4.5" width="11" height="10" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/><rect x="9.5" y="9.5" width="11" height="10" rx="1.5" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.6"/><path d="M12.5 14 H17.5 M12.5 16.5 H16" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round"/>',
    "db_form": '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><rect x="6.5" y="7" width="11" height="3.2" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.2"/><rect x="6.5" y="12.2" width="11" height="3.2" rx="1" fill="{{TINT}}" stroke="{{FG}}" stroke-width="1.2"/>',
    "db_relation": '<rect x="3" y="5" width="7" height="6" rx="1" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/><rect x="14" y="13" width="7" height="6" rx="1" fill="{{TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/><path d="M10 8 H17 V13" fill="none" stroke="{{FG}}" stroke-width="1.7"/>',
    "run_sql": '<polygon points="6,4 19,12 6,20" fill="{{ACCENT}}"/>',
    # Publisher
    "text_frame": '<rect x="3.5" y="4" width="17" height="16" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M7 8 H17 M7 11.5 H17 M7 15 H13" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round"/>',
    "guides": '<rect x="4" y="4" width="16" height="16" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.5"/><path d="M9 4 V20 M4 10 H20" stroke="{{ACCENT}}" stroke-width="1.5" stroke-dasharray="2.5 2"/>',
    "bleed_marks": '<rect x="6" y="6" width="12" height="12" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/><path d="M3 6 H5 M6 3 V5 M18 3 V5 M19 6 H21 M3 18 H5 M6 19 V21 M18 19 V21 M19 18 H21" stroke="{{DANGER}}" stroke-width="1.6" stroke-linecap="round"/>',
    # OneNote
    "new_section": '<rect x="4" y="4" width="14" height="16" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><rect x="16" y="6" width="4" height="4" rx="1" fill="{{ACCENT}}"/><rect x="16" y="12" width="4" height="4" rx="1" fill="{{GOLD}}"/>',
    "new_page": '<rect x="5" y="3.5" width="14" height="17" rx="2" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M12 8.5 V15.5 M8.5 12 H15.5" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round"/>',
    "ink_pen": '<path d="M15.5 4 L20 8.5 L9.5 19 H5 V14.5 Z" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7" stroke-linejoin="round"/><path d="M13 6.5 L17.5 11" stroke="{{ACCENT}}" stroke-width="1.6"/>',
    "ink_eraser": '<path d="M13 5 L19 11 L11 19 H6 L4 17 Z" fill="{{SURFACE}}" stroke="{{DANGER}}" stroke-width="1.7" stroke-linejoin="round"/><path d="M9 9 L15 15" stroke="{{DANGER}}" stroke-width="1.5"/>',
    "tag_star": '<polygon points="12,3.5 14.6,9 20.5,9.7 16,13.8 17.2,19.7 12,16.8 6.8,19.7 8,13.8 3.5,9.7 9.4,9" fill="{{GOLD}}" fill-opacity="0.35" stroke="{{GOLD}}" stroke-width="1.6" stroke-linejoin="round"/>',
    # PDF (HMS-EPDF)
    "pdf_merge": '<rect x="3.5" y="4" width="8.5" height="11" rx="1.5" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.6"/><rect x="12" y="9" width="8.5" height="11" rx="1.5" fill="{{SURFACE}}" stroke="{{BLUE}}" stroke-width="1.6"/><path d="M9 12 H15 M13 9.5 L15.5 12 L13 14.5" fill="none" stroke="{{FG}}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "pdf_split": '<rect x="3" y="5" width="7.5" height="14" rx="1.5" fill="{{SURFACE}}" stroke="{{ACCENT}}" stroke-width="1.6"/><rect x="13.5" y="5" width="7.5" height="14" rx="1.5" fill="{{TINT}}" stroke="{{BLUE}}" stroke-width="1.6"/><path d="M12 3.5 V20.5" stroke="{{DANGER}}" stroke-width="1.6" stroke-dasharray="2.5 2"/>',
    "pdf_rotate": '<path d="M19 12 A7 7 0 1 1 16.5 6.5" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round"/><path d="M17 3.5 V7.5 H13" fill="none" stroke="{{ACCENT}}" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"/>',
    "pdf_redact": '<rect x="3.5" y="4.5" width="17" height="15" rx="2" fill="{{SURFACE}}" stroke="{{FG}}" stroke-width="1.6"/><rect x="6" y="8" width="12" height="3.2" fill="{{FG}}"/><rect x="6" y="13" width="9" height="3.2" fill="{{DANGER}}"/>',
    "pdf_lock": '<rect x="5" y="10.5" width="14" height="10" rx="2" fill="{{TINT}}" stroke="{{ACCENT}}" stroke-width="1.7"/><path d="M8 10.5 V7.5 C8 5 16 5 16 7.5 V10.5" fill="none" stroke="{{FG}}" stroke-width="1.8"/><circle cx="12" cy="15.5" r="1.4" fill="{{ACCENT}}"/>',
    "pdf_sign": '<path d="M4 17.5 C6.5 13 8.5 19.5 11.5 14 C13.5 10.5 15.5 17 20 15.5" fill="none" stroke="{{ACCENT}}" stroke-width="2" stroke-linecap="round"/><path d="M4 20 H20" stroke="{{FG}}" stroke-width="1.4" stroke-linecap="round"/>',
}


def build_all(out_dir: Path = OUT_DIR) -> int:
    out_dir.mkdir(parents=True, exist_ok=True)
    for name, body in _ICONS.items():
        (out_dir / f"{name}.svg").write_text(_wrap(body), encoding="utf-8")
    return len(_ICONS)


if __name__ == "__main__":
    print(f"Generated {build_all()} SVGs in {OUT_DIR}")
