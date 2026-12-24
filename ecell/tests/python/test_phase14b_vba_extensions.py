"""Phase 14B tests: VBScript.RegExp, UDTs, GoSub/Return, extended builtins, and opt-in COM/FSO."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from hms_excel.bridge import WorkbookBridge


def test_phase14b_regexp_udt_gosub_and_builtins_bridge() -> None:
    wb = WorkbookBridge()
    vba = r'''
Public Type InvoiceRow
    Code As String
    Amount As Double
    Weights(1 To 2) As Long
End Type

Sub ComputeInvoice()
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "([A-Z]+)-(\d+)"
    rx.Global = True
    rx.IgnoreCase = True

    Dim mc As Object
    Set mc = rx.Execute("A😀B inv-104 and PO-205")
    Range("A1").Value = mc.Count
    Range("A2").Value = mc(0).FirstIndex
    Range("A3").Value = mc(1).SubMatches(0) & ":" & mc(1).SubMatches(1)
    Range("A4").Value = rx.Replace("inv-104", "$1#$2")

    Dim row1 As InvoiceRow, row2 As InvoiceRow
    row1.Code = "X"
    row1.Amount = 12.5
    row1.Weights(1) = 4
    row2 = row1
    row2.Code = "Y"
    row2.Weights(1) = 99
    Range("A5").Value = row1.Code & "|" & row2.Code & "|" & row1.Weights(1) & "|" & row2.Weights(1)

    Dim total As Long
    Dim i As Long
    For i = 1 To 3
        GoSub AddStep
    Next i
    Range("A6").Value = total

    Range("A7").Value = Hex(255) & "|" & Oct(64) & "|" & StrComp("a", "A", 1) & "|" & QBColor(14) & "|" & Partition(15, 0, 99, 10)
    Range("A8").Value = (Timer >= 0) And (Fix(-3.7) = -3) And (Rnd(-5) >= 0)
    Exit Sub

AddStep:
    total = total + i
    Return
End Sub
'''
    wb.set_vba_source_module("Module1", "Standard", vba)
    out = wb.run_vba_macro("ComputeInvoice")
    assert out["changed_cells"] == 8

    assert wb.get_cell_value("Sheet1", 0, 0) == 2
    # "A😀B " -> UTF-16 code units = 5
    assert wb.get_cell_value("Sheet1", 1, 0) == 5
    assert wb.get_cell_value("Sheet1", 2, 0) == "PO:205"
    assert wb.get_cell_value("Sheet1", 3, 0) == "inv#104"
    assert wb.get_cell_value("Sheet1", 4, 0) == "X|Y|4|99"
    assert wb.get_cell_value("Sheet1", 5, 0) == 6
    assert wb.get_cell_value("Sheet1", 6, 0) == "FF|100|0|65535| 10: 19"
    assert wb.get_cell_value("Sheet1", 7, 0) is True


def test_phase14b_sandbox_blocks_fso_by_default_and_allows_bounded_opt_in(tmp_path: Path) -> None:
    wb = WorkbookBridge()
    outside = tmp_path.parent / f"{tmp_path.name}_outside.txt"
    outside.write_text("do-not-read", encoding="utf-8")

    try:
        vba = r'''
Sub BlockedFso()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
End Sub

Sub BlockedExternal()
    Dim w As Object
    Set w = CreateObject("Custom.Tool")
End Sub

Sub TrustedFso(baseDir As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim fp As String
    fp = fso.BuildPath(baseDir, "hello.txt")
    Dim ts As Object
    Set ts = fso.CreateTextFile(fp, True)
    ts.WriteLine "Alpha"
    ts.WriteLine "Beta"
    ts.Close
    Dim rs As Object
    Set rs = fso.OpenTextFile(fp, 1)
    Range("B1").Value = rs.ReadAll
    rs.Close
End Sub

Sub EscapeFso(target As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Range("B2").Value = fso.FileExists(target)
End Sub

Sub TrustedCustomCom()
    Dim comObj As Object
    Set comObj = CreateObject("Demo.Greeter")
    comObj.Prefix = "Hello"
    Range("B3").Value = comObj.Greet("World")
    Dim subObj As Object
    Set subObj = comObj.Sub
    Range("B4").Value = subObj.Code
End Sub
'''
        wb.set_vba_source_module("Module1", "Standard", vba)

        with pytest.raises(Exception, match="blocked"):
            wb.run_vba_macro("BlockedFso")

        with pytest.raises(Exception, match="blocked"):
            wb.run_vba_macro("BlockedExternal")

        wb.run_vba_macro(
            "TrustedFso",
            [str(tmp_path)],
            trusted_external_com=True,
            fso_allowed_roots=[str(tmp_path)],
        )
        assert wb.get_cell_value("Sheet1", 0, 1) == "Alpha\r\nBeta\r\n"

        with pytest.raises(Exception, match="outside allowed roots"):
            wb.run_vba_macro(
                "EscapeFso",
                [str(outside)],
                trusted_external_com=True,
                fso_allowed_roots=[str(tmp_path)],
            )

        state: dict[str, Any] = {"prefix": ""}

        def _handler(op: str, target: Any, member: str, payload: Any) -> Any:
            if op == "create" and target == "Demo.Greeter":
                return 10
            if op == "set" and target == 10 and member.lower() == "prefix":
                state["prefix"] = str(payload["value"])
                return None
            if op == "call" and target == 10 and member.lower() == "greet":
                return f"{state['prefix']}, {payload[0]}!"
            if op == "get" and target == 10 and member.lower() == "sub":
                return {"__com_handle__": 20}
            if op == "get" and target == 20 and member.lower() == "code":
                return 2026
            raise ValueError(f"unexpected {op}/{target}/{member}")

        wb.run_vba_macro(
            "TrustedCustomCom",
            trusted_external_com=True,
            external_com_handler=_handler,
        )
        assert wb.get_cell_value("Sheet1", 2, 1) == "Hello, World!"
        assert wb.get_cell_value("Sheet1", 3, 1) == 2026
    finally:
        outside.unlink(missing_ok=True)
