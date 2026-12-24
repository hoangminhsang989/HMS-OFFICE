"""Keep tests away from the real mailbox, settings and recent files of whoever runs them."""

from __future__ import annotations

import os
import tempfile

import pytest

_app_data = tempfile.TemporaryDirectory(prefix="hms-test-appdata-", ignore_cleanup_errors=True)
os.environ["APPDATA"] = _app_data.name


@pytest.fixture(scope="session", autouse=True)
def _remove_app_data():
    yield
    _app_data.cleanup()


@pytest.fixture(autouse=True)
def _keep_language(monkeypatch):
    """A test that switches the language must not change it for the tests after it."""
    from hms_office.common import i18n

    monkeypatch.setattr(i18n, "_ACTIVE_LANGUAGE", i18n._ACTIVE_LANGUAGE)
