"""Runtime loader for extracted Office16 Excel specs in data/excel_spec/."""

from __future__ import annotations

from dataclasses import dataclass, field
from functools import lru_cache
import json
from pathlib import Path
import sys
import threading
from typing import Any


def resource_base_dir() -> Path:
    """Return bundle root under PyInstaller ``sys._MEIPASS`` or repository root."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)  # type: ignore[attr-defined]
    return Path(__file__).resolve().parents[1]


def resolve_resource_path(rel_path: str | Path) -> Path:
    """Resolve a repository-relative or ``sys._MEIPASS``-relative resource path."""
    p = Path(rel_path)
    if p.is_absolute():
        return p
    return resource_base_dir() / p


@dataclass(frozen=True)
class RibbonCommandSpec:
    """Single executable ribbon or QAT command descriptor."""

    id: str
    label: str
    action: str
    icon: str | None
    shortcut: str
    tooltip: str
    nub_token: str
    icon_key: str = ""


@dataclass(frozen=True)
class RibbonGroupSpec:
    """Logical group inside a Ribbon tab."""

    id: str
    label: str
    commands: tuple[RibbonCommandSpec, ...]


@dataclass(frozen=True)
class RibbonTabSpec:
    """Top-level Ribbon tab containing groups and commands."""

    id: str
    label: str
    groups: tuple[RibbonGroupSpec, ...]


@dataclass(frozen=True)
class WorksheetFunctionSpec:
    """Extracted Excel worksheet function signature."""

    name: str
    com_name: str
    params: tuple[str, ...]
    min_args: int
    max_args: int
    return_type: str
    category: str
    source: str


@dataclass
class _LazySpecState:
    """Internal mutable cache for lazy-loaded heavy JSON specs."""

    lock: threading.Lock = field(default_factory=threading.Lock)
    typelib_loaded: bool = False
    typelib_type_count: int = 0
    type_infos: dict[str, dict[str, Any]] | None = None
    enums: dict[str, dict[str, int]] | None = None
    uifile_index: dict[str, Any] | None = None
    worksheet_functions: tuple[WorksheetFunctionSpec, ...] | None = None


@dataclass(frozen=True)
class ExcelUiSpec:
    """Loaded Excel TypeLib, function catalog, NUB UIFILE index, and Ribbon definition."""

    spec_dir: Path
    ribbon_tabs: tuple[RibbonTabSpec, ...]
    qat_commands: tuple[RibbonCommandSpec, ...]
    extracted_tokens: tuple[str, ...]
    app_icon: str = "resources/icons/hms_ecell.ico"
    contextual_tabs: tuple[RibbonTabSpec, ...] = ()
    _lazy: _LazySpecState = field(default_factory=_LazySpecState, init=False, repr=False, compare=False)

    @property
    def worksheet_functions(self) -> tuple[WorksheetFunctionSpec, ...]:
        """Worksheet function descriptors lazily loaded from ``worksheet_functions.json``."""
        cached = self._lazy.worksheet_functions
        if cached is not None:
            return cached
        with self._lazy.lock:
            if self._lazy.worksheet_functions is None:
                wf_data = _read_json(self.spec_dir / "worksheet_functions.json")
                self._lazy.worksheet_functions = tuple(
                    WorksheetFunctionSpec(
                        name=str(fn["name"]),
                        com_name=str(fn.get("com_name", fn["name"])),
                        params=tuple(str(p) for p in fn.get("params", [])),
                        min_args=int(fn.get("min_args", 0)),
                        max_args=int(fn.get("max_args", 0)),
                        return_type=str(fn.get("return_type", "VARIANT")),
                        category=str(fn.get("category", "Worksheet")),
                        source=str(fn.get("source", "typelib_WorksheetFunction")),
                    )
                    for fn in wf_data.get("functions", [])
                )
            return self._lazy.worksheet_functions

    def _ensure_typelib(self) -> None:
        if self._lazy.typelib_loaded:
            return
        with self._lazy.lock:
            if not self._lazy.typelib_loaded:
                typelib_data = _read_json(self.spec_dir / "typelib.json")
                type_infos_by_name = {
                    str(item["name"]): item
                    for item in typelib_data.get("type_infos", [])
                    if item.get("name")
                }
                enums = {
                    str(k): {str(mk): int(mv) for mk, mv in v.items()}
                    for k, v in typelib_data.get("enums", {}).items()
                }
                self._lazy.typelib_type_count = int(
                    typelib_data.get("type_info_count", len(type_infos_by_name))
                )
                self._lazy.type_infos = type_infos_by_name
                self._lazy.enums = enums
                self._lazy.typelib_loaded = True

    @property
    def typelib_type_count(self) -> int:
        """Total TypeInfo count lazily loaded from ``typelib.json``."""
        self._ensure_typelib()
        return self._lazy.typelib_type_count

    @property
    def type_infos(self) -> dict[str, dict[str, Any]]:
        """TypeLib interface/coclass descriptors lazily loaded from ``typelib.json``."""
        self._ensure_typelib()
        assert self._lazy.type_infos is not None
        return self._lazy.type_infos

    @property
    def enums(self) -> dict[str, dict[str, int]]:
        """Excel TypeLib enum member mappings lazily loaded from ``typelib.json``."""
        self._ensure_typelib()
        assert self._lazy.enums is not None
        return self._lazy.enums

    @property
    def uifile_index(self) -> dict[str, Any]:
        """Office16 NUB UIFILE metadata lazily loaded from ``ui_uifile_index.json``."""
        cached = self._lazy.uifile_index
        if cached is not None:
            return cached
        with self._lazy.lock:
            if self._lazy.uifile_index is None:
                self._lazy.uifile_index = _read_json(self.spec_dir / "ui_uifile_index.json")
            return self._lazy.uifile_index

    def worksheet_function_names(self) -> list[str]:
        """Return sorted uppercase worksheet function names for FormulaBar autocomplete."""
        return [fn.name for fn in self.worksheet_functions]

    def get_function(self, name: str) -> WorksheetFunctionSpec | None:
        """Look up a worksheet function by case-insensitive Excel name."""
        target = name.upper()
        for fn in self.worksheet_functions:
            if fn.name == target:
                return fn
        return None

    def get_tab(self, label: str) -> RibbonTabSpec | None:
        """Look up a Ribbon tab by case-insensitive label."""
        target = label.lower()
        for tab in (*self.ribbon_tabs, *self.contextual_tabs):
            if tab.label.lower() == target:
                return tab
        return None

    def get_enum(self, name: str) -> dict[str, int]:
        """Return enum member map for an Excel TypeLib enum, or empty dict if absent."""
        return self.enums.get(name, {})


def _parse_command(raw: dict[str, Any]) -> RibbonCommandSpec:
    raw_icon = raw.get("icon")
    return RibbonCommandSpec(
        id=str(raw["id"]),
        label=str(raw["label"]),
        action=str(raw["action"]),
        icon=str(raw_icon) if raw_icon else None,
        shortcut=str(raw.get("shortcut", "")),
        tooltip=str(raw.get("tooltip", "")),
        nub_token=str(raw.get("nub_token", "")),
        icon_key=str(raw.get("icon_key", "")),
    )


def _require_file(path: Path) -> Path:
    if not path.is_file():
        raise FileNotFoundError(f"Required Excel spec file missing: {path}")
    return path


def _read_json(path: Path) -> dict[str, Any]:
    return json.loads(_require_file(path).read_text(encoding="utf-8"))


@lru_cache(maxsize=4)
def _load_default_spec_cached(spec_dir: Path) -> ExcelUiSpec:
    return SpecLoader.load(spec_dir)


class SpecLoader:
    """Loads extracted Excel JSON specs from disk into an ``ExcelUiSpec``."""

    @classmethod
    def default_spec_dir(cls) -> Path:
        """Resolve ``data/excel_spec`` relative to ``sys._MEIPASS`` or repository root."""
        return resource_base_dir() / "data" / "excel_spec"

    @classmethod
    def clear_cache(cls) -> None:
        """Clear the cached default ``ExcelUiSpec`` (useful for bundle/MEIPASS tests)."""
        _load_default_spec_cached.cache_clear()

    @classmethod
    def default(cls) -> ExcelUiSpec:
        """Load and cache specs from the default ``data/excel_spec`` directory."""
        return _load_default_spec_cached(cls.default_spec_dir())

    @classmethod
    def load(cls, spec_dir: Path | str | None = None) -> ExcelUiSpec:
        """Load ``ExcelUiSpec`` from ``spec_dir`` (or default ``data/excel_spec`` when None)."""
        resolved_dir = Path(spec_dir) if spec_dir is not None else cls.default_spec_dir()
        if not resolved_dir.is_dir():
            raise FileNotFoundError(f"Excel spec directory not found: {resolved_dir}")

        # Verify heavy files exist upfront, but parse typelib.json, ui_uifile_index.json, and worksheet_functions.json lazily
        _require_file(resolved_dir / "typelib.json")
        _require_file(resolved_dir / "ui_uifile_index.json")
        _require_file(resolved_dir / "worksheet_functions.json")
        ribbon_data = _read_json(resolved_dir / "ribbon_commands.json")

        qat_commands = tuple(_parse_command(c) for c in ribbon_data.get("qat", []))

        def _parse_tab(tab: dict[str, Any]) -> RibbonTabSpec:
            return RibbonTabSpec(
                id=str(tab["id"]),
                label=str(tab["label"]),
                groups=tuple(
                    RibbonGroupSpec(
                        id=str(grp["id"]),
                        label=str(grp["label"]),
                        commands=tuple(_parse_command(c) for c in grp.get("commands", [])),
                    )
                    for grp in tab.get("groups", [])
                ),
            )

        ribbon_tabs = tuple(_parse_tab(tab) for tab in ribbon_data.get("tabs", []))
        contextual_tabs = tuple(_parse_tab(tab) for tab in ribbon_data.get("contextual_tabs", []))
        extracted_tokens = tuple(str(t) for t in ribbon_data.get("extracted_tokens", []))

        return ExcelUiSpec(
            spec_dir=resolved_dir,
            ribbon_tabs=ribbon_tabs,
            contextual_tabs=contextual_tabs,
            qat_commands=qat_commands,
            extracted_tokens=extracted_tokens,
            app_icon=str(ribbon_data.get("app_icon", "resources/icons/hms_ecell.ico")),
        )
