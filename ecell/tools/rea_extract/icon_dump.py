"""Pure-Python RT_GROUP_ICON / RT_ICON extractor producing standalone .ico files."""

from __future__ import annotations

import json
import re
import struct
from pathlib import Path
from typing import Any

from tools.rea_extract.pe_reader import RT_GROUP_ICON, RT_ICON, PeFile

_PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def _sanitize_id(val: int | str) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(val)).strip("_") or "icon"


def _extract_from_pe(
    pe: PeFile,
    source_tag: str,
    out_dir: Path,
) -> list[dict[str, Any]]:
    groups = pe.resources_by_type(RT_GROUP_ICON)
    icons_by_key: dict[tuple[int | str, int | str], bytes] = {}
    icons_by_id: dict[int | str, bytes] = {}
    for entry in pe.resources_by_type(RT_ICON):
        icons_by_key[(entry.name_id, entry.lang_id)] = entry.data
        icons_by_id.setdefault(entry.name_id, entry.data)

    extracted: list[dict[str, Any]] = []
    for grp in groups:
        if len(grp.data) < 6:
            continue
        reserved, res_type, count = struct.unpack_from("<HHH", grp.data, 0)
        if res_type != 1 or count == 0:
            continue

        selected: list[tuple[tuple[int, int, int, int, int, int], bytes]] = []
        frames_meta: list[dict[str, Any]] = []

        for i in range(count):
            entry_off = 6 + i * 14
            if entry_off + 14 > len(grp.data):
                break
            b_width, b_height, b_colors, b_res, w_planes, w_bpp, _, n_id = struct.unpack_from(
                "<BBBBHHIH", grp.data, entry_off
            )
            blob = icons_by_key.get((n_id, grp.lang_id)) or icons_by_id.get(n_id)
            if blob is None:
                continue

            selected.append(((b_width, b_height, b_colors, b_res, w_planes, w_bpp), blob))
            frames_meta.append(
                {
                    "icon_id": n_id,
                    "width": 256 if b_width == 0 else b_width,
                    "height": 256 if b_height == 0 else b_height,
                    "bpp": w_bpp,
                    "format": "png" if blob[:8] == _PNG_MAGIC else "bmp",
                }
            )

        if not selected:
            continue

        actual_count = len(selected)
        image_offset = 6 + actual_count * 16
        dir_entries: list[bytes] = []
        blobs: list[bytes] = []
        for (b_width, b_height, b_colors, b_res, w_planes, w_bpp), blob in selected:
            dir_entries.append(
                struct.pack(
                    "<BBBBHHII",
                    b_width,
                    b_height,
                    b_colors,
                    b_res,
                    w_planes,
                    w_bpp,
                    len(blob),
                    image_offset,
                )
            )
            blobs.append(blob)
            image_offset += len(blob)

        filename = f"{source_tag}_{_sanitize_id(grp.name_id)}.ico"
        ico_bytes = (
            struct.pack("<HHH", reserved, 1, actual_count)
            + b"".join(dir_entries)
            + b"".join(blobs)
        )
        (out_dir / filename).write_bytes(ico_bytes)
        extracted.append(
            {
                "filename": filename,
                "source": pe.path.name,
                "group_id": grp.name_id,
                "lang_id": grp.lang_id,
                "frame_count": actual_count,
                "frames": frames_meta,
            }
        )
    return extracted


def extract_icons(office_dir: Path | str, out_dir: Path | str) -> int:
    """Extract .ico icon groups from XLICONS.EXE and EXCEL.EXE into ``out_dir``."""
    base_dir = Path(office_dir)
    if not base_dir.is_dir():
        raise FileNotFoundError(f"Office directory not found: {base_dir}")

    xlicons_path = base_dir / "XLICONS.EXE"
    excel_path = base_dir / "EXCEL.EXE"
    if not xlicons_path.is_file():
        raise FileNotFoundError(f"Icon library binary not found: {xlicons_path}")
    if not excel_path.is_file():
        raise FileNotFoundError(f"Excel binary not found: {excel_path}")

    target_dir = Path(out_dir)
    target_dir.mkdir(parents=True, exist_ok=True)

    manifest_items: list[dict[str, Any]] = []
    manifest_items.extend(_extract_from_pe(PeFile.open(xlicons_path), "xlicons", target_dir))
    manifest_items.extend(_extract_from_pe(PeFile.open(excel_path), "excel", target_dir))

    manifest_payload = {
        "office_dir": str(base_dir),
        "icon_count": len(manifest_items),
        "icons": manifest_items,
    }
    (target_dir / "icon_index.json").write_text(
        json.dumps(manifest_payload, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    return len(manifest_items)
