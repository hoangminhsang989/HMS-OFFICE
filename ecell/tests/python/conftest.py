"""Shared by all tests: windows keep their English texts, by which the tests find them."""

from __future__ import annotations

import pytest

from hms_excel.ui import localize


@pytest.fixture(autouse=True)
def english_windows(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(localize, "enabled", False)
