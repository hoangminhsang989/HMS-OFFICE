import hms_excel_core
from hms_excel_core import PyWorkbook


def test_dynamic_arrays_spill_and_recovery_py():
    wb = PyWorkbook()
    wb.set_cell_input("Sheet1", 1, 0, "stop")  # A2 blocker
    wb.set_cell_input("Sheet1", 0, 0, "={10;20;30}")  # A1
    wb.set_cell_input("Sheet1", 0, 2, "=SUM(A1#)")  # C1

    assert wb.get_cell_value("Sheet1", 0, 0) == "#SPILL!"
    assert wb.get_cell_value("Sheet1", 0, 2) == "#SPILL!"
    assert wb.get_spill_bounds("Sheet1", 0, 0) is None

    # Clear blocker -> auto unblocks & spills A1:A3
    wb.set_cell_input("Sheet1", 1, 0, "")
    assert wb.get_cell_value("Sheet1", 0, 0) == 10.0
    assert wb.get_cell_value("Sheet1", 1, 0) == 20.0
    assert wb.get_cell_value("Sheet1", 2, 0) == 30.0
    assert wb.get_cell_value("Sheet1", 0, 2) == 60.0
    assert wb.get_spill_bounds("Sheet1", 0, 0) == (0, 0, 2, 0)
    assert wb.get_spill_origin("Sheet1", 0, 0) == (0, 0)
    assert wb.get_spill_origin("Sheet1", 2, 0) == (0, 0)
    assert wb.get_spill_origin("Sheet1", 3, 0) is None

    # Undo clearing blocker -> restores "stop" in A2, blocks A1 (#SPILL!), clears A3
    assert wb.undo()
    assert wb.get_cell_value("Sheet1", 1, 0) == "stop"
    assert wb.get_cell_value("Sheet1", 0, 0) == "#SPILL!"
    assert wb.get_cell_value("Sheet1", 2, 0) is None
    assert wb.redo()
    assert wb.get_cell_value("Sheet1", 2, 0) == 30.0

    # IFERROR array preservation & 1x1 OOXML round-trip
    wb.set_cell_input("Sheet1", 5, 0, "=IFERROR(1/{1, 0}, 99)")
    assert wb.get_cell_value("Sheet1", 5, 0) == 1.0
    assert wb.get_cell_value("Sheet1", 5, 1) == 99.0
    wb.set_cell_input("Sheet1", 6, 0, "={42}")
    wb_rt = PyWorkbook.from_xlsx_bytes(wb.save_xlsx_bytes())
    assert wb_rt.get_spill_bounds("Sheet1", 6, 0) == (6, 0, 6, 0)
    wb_rt.set_cell_input("Sheet1", 6, 1, "=A7#")
    assert wb_rt.get_cell_value("Sheet1", 6, 1) == 42.0

    # Implicit intersection `@`
    wb.set_cell_input("Sheet1", 1, 3, "=@A1:A3*2")  # D2 -> 20*2 = 40
    wb.set_cell_input("Sheet1", 4, 3, "=@A1:A3*2")  # D5 -> #VALUE!
    assert wb.get_cell_value("Sheet1", 1, 3) == 40.0
    assert wb.get_cell_value("Sheet1", 4, 3) == "#VALUE!"


def test_defined_names_undo_redo_and_ooxml_roundtrip_py():
    wb = PyWorkbook()
    wb.add_sheet("Prices")
    wb.set_defined_name("Margin", "0.2", None, "Base margin")
    wb.set_defined_name("Margin", "0.35", "Prices", "Sheet margin")
    wb.set_defined_name("GridVals", "={1,2;3,4}")

    names = wb.list_defined_names()
    assert ("Margin", None, "0.2", "Base margin") in names
    assert ("Margin", "Prices", "0.35", "Sheet margin") in names
    assert ("GridVals", None, "={1,2;3,4}", "") in names

    wb.set_cell_input("Sheet1", 0, 0, "=100*Margin")
    wb.set_cell_input("Prices", 0, 0, "=100*Margin")
    wb.set_cell_input("Sheet1", 1, 0, "=SUM(GridVals)")
    assert wb.get_cell_value("Sheet1", 0, 0) == 20.0
    assert wb.get_cell_value("Prices", 0, 0) == 35.0
    assert wb.get_cell_value("Sheet1", 1, 0) == 10.0

    wb.delete_defined_name("Margin", "Prices")
    assert wb.get_cell_value("Prices", 0, 0) == 20.0

    assert wb.undo()
    assert wb.get_cell_value("Prices", 0, 0) == 35.0

    raw = wb.save_xlsx_bytes()
    wb2 = PyWorkbook.from_xlsx_bytes(raw)
    assert wb2.get_cell_value("Sheet1", 0, 0) == 20.0
    assert wb2.get_cell_value("Prices", 0, 0) == 35.0
    assert ("Margin", "Prices", "0.35", "Sheet margin") in wb2.list_defined_names()


def test_defined_name_hidden_preserved_and_preview_unshadowed_py():
    wb = PyWorkbook()
    wb.set_defined_name("SecretName", "=10", None, "Hidden entry", hidden=True)
    wb.set_defined_name("PublicName", "=20", None, "Visible entry")

    detailed = { (d["name"], d["scope"]): d for d in wb.list_defined_names_detailed() }
    assert detailed[("SecretName", None)]["hidden"] is True
    assert detailed[("PublicName", None)]["hidden"] is False
    assert wb.is_defined_name_hidden("SecretName") is True
    assert wb.is_defined_name_hidden("PublicName") is False

    # Updating formula without specifying hidden preserves existing hidden=True
    wb.set_defined_name("SecretName", "=42", None, "Updated comment")
    assert wb.is_defined_name_hidden("SecretName") is True

    # OOXML round-trip preserves hidden flag
    wb2 = PyWorkbook.from_xlsx_bytes(wb.save_xlsx_bytes())
    assert wb2.is_defined_name_hidden("SecretName") is True
    assert wb2.is_defined_name_hidden("PublicName") is False

    # Explicitly clearing hidden sets it to False
    wb2.set_defined_name("SecretName", "=42", None, "Unhidden", hidden=False)
    assert wb2.is_defined_name_hidden("SecretName") is False

    # Previewing workbook-scoped name must not be shadowed by sheet-scoped name
    wb.set_defined_name("ShadowTest", "=10", None)
    wb.set_defined_name("ShadowTest", "=99", "Sheet1")
    assert wb.eval_defined_name_preview("ShadowTest", None, "Sheet1") == "10"
    assert wb.eval_defined_name_preview("ShadowTest", "Sheet1", "Sheet1") == "99"
