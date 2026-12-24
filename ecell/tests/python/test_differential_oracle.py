from __future__ import annotations

import pytest

from tests.oracle import is_excel_com_available, run_differential_suite


@pytest.mark.skipif(
    not is_excel_com_available(),
    reason="Live Microsoft EXCEL.EXE COM Automation is unavailable",
)
def test_live_excel_com_differential_oracle(tmp_path):
    report = run_differential_suite(tmp_path)
    assert report.total > 0
    assert any(c.name.startswith("phase4.") for c in report.checks)
    assert any(c.name.startswith("phase6.") for c in report.checks)
    assert any(c.name.startswith("phase7.") for c in report.checks)
    assert any(c.name.startswith("phase8.com.") for c in report.checks)
    assert any(c.name.startswith("phase8.vba.") for c in report.checks)
    assert any(c.name.startswith("phase8.recalc.") for c in report.checks)
    assert any(c.name.startswith("phase12b.") for c in report.checks)
    if report.failed > 0:
        details = "\n".join(
            f"  - [{c.direction}] {c.name}: {c.detail}" for c in report.failures
        )
        pytest.fail(
            f"Differential Oracle failed {report.failed}/{report.total} checks "
            f"against EXCEL.EXE {report.excel_version} ({report.excel_build}):\n{details}"
        )
