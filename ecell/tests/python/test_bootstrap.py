def test_core_module_imports_and_reports_excel_limits():
    import hms_excel_core

    assert hms_excel_core.version() == "0.1.11"
    assert hms_excel_core.grid_limits() == (1_048_576, 16_384)


def test_hms_excel_package_imports():
    import hms_excel

    assert hms_excel.__version__ == "0.1.11"
