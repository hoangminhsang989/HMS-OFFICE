"""Pure-Python read-only PE32/PE32+ resource tree reader."""

from __future__ import annotations

import struct
from dataclasses import dataclass
from pathlib import Path

RT_ICON = 3
RT_GROUP_ICON = 14


@dataclass(frozen=True)
class PeSection:
    """Metadata for a single PE section header."""

    name: str
    virtual_size: int
    virtual_address: int
    raw_size: int
    raw_offset: int


@dataclass(frozen=True)
class PeResourceEntry:
    """Single leaf entry resolved from the PE `.rsrc` directory tree."""

    type_id: int | str
    name_id: int | str
    lang_id: int | str
    file_offset: int
    size: int
    code_page: int
    data: bytes


class PeFile:
    """Read-only parser for Windows PE32 and PE32+ binaries and resources."""

    def __init__(self, path: Path, raw_bytes: bytes) -> None:
        self.path = path
        self._data = raw_bytes
        self.is_pe32, self.machine, self.sections, self._rsrc_rva, self._rsrc_size = (
            self._parse_headers()
        )
        self._resources: list[PeResourceEntry] | None = None

    @classmethod
    def open(cls, path: Path | str) -> PeFile:
        """Read a PE binary strictly in read-only mode, raising FileNotFoundError if absent."""
        resolved = Path(path)
        if not resolved.is_file():
            raise FileNotFoundError(f"PE binary not found: {resolved}")
        with resolved.open("rb") as fh:
            raw_bytes = fh.read()
        return cls(resolved, raw_bytes)

    def _parse_headers(self) -> tuple[bool, int, list[PeSection], int, int]:
        data = self._data
        if len(data) < 0x40 or data[:2] != b"MZ":
            raise ValueError(f"Invalid DOS header in {self.path}")
        e_lfanew = struct.unpack_from("<I", data, 0x3C)[0]
        if e_lfanew + 24 > len(data) or data[e_lfanew : e_lfanew + 4] != b"PE\x00\x00":
            raise ValueError(f"Invalid PE signature in {self.path}")

        machine, num_sections, _, _, _, opt_header_size, _ = struct.unpack_from(
            "<HHIIIHH", data, e_lfanew + 4
        )
        opt_off = e_lfanew + 24
        magic = struct.unpack_from("<H", data, opt_off)[0]
        if magic == 0x10B:
            is_pe32 = True
            dd_offset = opt_off + 96
        elif magic == 0x20B:
            is_pe32 = False
            dd_offset = opt_off + 112
        else:
            raise ValueError(f"Unsupported PE optional header magic 0x{magic:x} in {self.path}")

        rsrc_rva, rsrc_size = struct.unpack_from("<II", data, dd_offset + 2 * 8)

        sec_table_off = opt_off + opt_header_size
        sections: list[PeSection] = []
        for idx in range(num_sections):
            entry_off = sec_table_off + idx * 40
            raw_name = data[entry_off : entry_off + 8].split(b"\x00", 1)[0]
            name = raw_name.decode("ascii", errors="replace")
            vsize, vaddr, rsize, rptr = struct.unpack_from("<IIII", data, entry_off + 8)
            sections.append(
                PeSection(
                    name=name,
                    virtual_size=vsize,
                    virtual_address=vaddr,
                    raw_size=rsize,
                    raw_offset=rptr,
                )
            )
        return is_pe32, machine, sections, rsrc_rva, rsrc_size

    def rva_to_offset(self, rva: int) -> int:
        """Convert a Relative Virtual Address (RVA) to a raw file byte offset."""
        for sec in self.sections:
            span = max(sec.virtual_size, sec.raw_size)
            if sec.virtual_address <= rva < sec.virtual_address + span:
                return sec.raw_offset + (rva - sec.virtual_address)
        raise ValueError(f"RVA 0x{rva:x} not mapped to any section in {self.path}")

    def _read_dir_string(self, rsrc_base: int, rel_offset: int) -> str:
        str_off = rsrc_base + rel_offset
        char_len = struct.unpack_from("<H", self._data, str_off)[0]
        raw = self._data[str_off + 2 : str_off + 2 + char_len * 2]
        return raw.decode("utf-16-le", errors="replace")

    def iter_resources(self) -> list[PeResourceEntry]:
        """Walk the 3-level PE resource tree and return every resource leaf entry."""
        if self._resources is not None:
            return self._resources
        if self._rsrc_rva == 0 or self._rsrc_size == 0:
            self._resources = []
            return self._resources

        rsrc_base = self.rva_to_offset(self._rsrc_rva)
        collected: list[PeResourceEntry] = []

        def walk(dir_rel: int, keys: tuple[int | str, ...]) -> None:
            dir_off = rsrc_base + dir_rel
            n_named, n_id = struct.unpack_from("<HH", self._data, dir_off + 12)
            entries_off = dir_off + 16
            for i in range(n_named + n_id):
                name_or_id, off_to_data = struct.unpack_from("<II", self._data, entries_off + i * 8)
                if name_or_id & 0x80000000:
                    key: int | str = self._read_dir_string(rsrc_base, name_or_id & 0x7FFFFFFF)
                else:
                    key = name_or_id
                if off_to_data & 0x80000000:
                    walk(off_to_data & 0x7FFFFFFF, keys + (key,))
                else:
                    data_entry_off = rsrc_base + off_to_data
                    data_rva, size, code_page, _ = struct.unpack_from("<IIII", self._data, data_entry_off)
                    file_off = self.rva_to_offset(data_rva)
                    type_id = keys[0] if len(keys) > 0 else 0
                    name_id = keys[1] if len(keys) > 1 else 0
                    lang_id = key
                    collected.append(
                        PeResourceEntry(
                            type_id=type_id,
                            name_id=name_id,
                            lang_id=lang_id,
                            file_offset=file_off,
                            size=size,
                            code_page=code_page,
                            data=self._data[file_off : file_off + size],
                        )
                    )

        walk(0, ())
        self._resources = collected
        return collected

    def resources_by_type(self, rtype: int | str) -> list[PeResourceEntry]:
        """Return all resource entries whose root type matches ``rtype``."""
        return [res for res in self.iter_resources() if res.type_id == rtype]

    def summary(self) -> dict:
        """Return summary metadata matching REA inspect_pe_resources output."""
        resources = self.iter_resources()
        type_counts: dict[str, int] = {}
        for res in resources:
            key = str(res.type_id)
            type_counts[key] = type_counts.get(key, 0) + 1
        return {
            "path": str(self.path),
            "file_size": len(self._data),
            "is_pe32": self.is_pe32,
            "machine": f"0x{self.machine:04x}",
            "resource_count": len(resources),
            "resource_type_counts": type_counts,
            "sections": [
                {
                    "name": sec.name,
                    "virtual_size": sec.virtual_size,
                    "virtual_address": sec.virtual_address,
                    "raw_size": sec.raw_size,
                    "raw_offset": sec.raw_offset,
                }
                for sec in self.sections
            ],
        }
