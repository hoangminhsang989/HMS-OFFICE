"""Complete Excel 16.0 TypeLib enums and flat ``constants`` namespace."""

from __future__ import annotations

from enum import IntEnum
from types import MappingProxyType
from typing import Any

from hms_excel.spec_loader import SpecLoader

__all__: list[str] = ["ENUM_NAMES", "ENUM_REGISTRY", "XlConstants", "constants"]

_SPEC_ENUMS = SpecLoader.default().enums
_ENUM_REGISTRY: dict[str, type[IntEnum]] = {}
_ALL_CONSTANTS: dict[str, IntEnum] = {}


def _build_enum_class(enum_name: str, members: dict[str, int]) -> type[IntEnum]:
    # IntEnum preserves both Excel integer codes and clean reprs.
    enum_cls = IntEnum(enum_name, members)  # type: ignore[misc]
    enum_cls.__module__ = __name__
    return enum_cls


for _enum_name, _members in _SPEC_ENUMS.items():
    _cls = _build_enum_class(_enum_name, _members)
    _ENUM_REGISTRY[_enum_name] = _cls
    globals()[_enum_name] = _cls
    __all__.append(_enum_name)
    for _member_name, _member_val in _members.items():
        if _member_name not in _ALL_CONSTANTS:
            _ALL_CONSTANTS[_member_name] = _cls(_member_val)


class _XlConstantsMeta(type):
    def __getattr__(cls, name: str) -> Any:
        if name in _ALL_CONSTANTS:
            return _ALL_CONSTANTS[name]
        raise AttributeError(f"Unknown Excel TypeLib constant {name!r}")

    def __dir__(cls) -> list[str]:
        return sorted(_ALL_CONSTANTS.keys())

    def __contains__(cls, item: object) -> bool:
        return isinstance(item, str) and item in _ALL_CONSTANTS


class XlConstants(metaclass=_XlConstantsMeta):
    """Flat Excel COM ``constants`` container exposing all 2,328 TypeLib members."""

    def __getattr__(self, name: str) -> Any:
        if name in _ALL_CONSTANTS:
            return _ALL_CONSTANTS[name]
        raise AttributeError(f"Unknown Excel TypeLib constant {name!r}")


for _const_name, _const_member in _ALL_CONSTANTS.items():
    setattr(XlConstants, _const_name, _const_member)

constants = XlConstants
ENUM_NAMES: tuple[str, ...] = tuple(_ENUM_REGISTRY.keys())
ENUM_REGISTRY = MappingProxyType(_ENUM_REGISTRY)
