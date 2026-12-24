"""Phase 13B tests: VBA Date/Time/Filter/Format$, Dynamic Controls/Activate, and Visual UserForm Designer."""

from __future__ import annotations

import warnings
from pathlib import Path

import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QKeyEvent, QMouseEvent
from PySide6.QtWidgets import QApplication, QLabel, QLineEdit, QPushButton

from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import (
    VbaCodeEditor,
    VbaInspectorDialog,
    VbaUserFormDesignerWidget,
    VbaUserFormDialog,
)


@pytest.fixture()
def qt_warnings():
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        yield caught


def test_phase13b_vba_date_time_filter_format_and_debugger(qt_warnings) -> None:
    bridge = WorkbookBridge()
    bridge.set_vba_source_module(
        "ModP13B",
        "Standard",
        '''Option Explicit
Public Function RunDateAndFormat() As String
    Dim arr, flt
    arr = Array("Alpha", "beta", "Alphabet", "Gamma")
    flt = Filter(arr, "alp", True, vbTextCompare)
    Dim d As Double, tm As Double
    d = Date
    tm = Timer
    Dim okClock As Boolean
    okClock = (Year(d) >= 2025) And (tm >= 0) And (tm < 86400)
    Dim dtAdd As Double
    dtAdd = DateAdd("m", 1, #1/31/2025#)
    Dim diffY As Long, diffWw As Long, dpWw As Long
    diffY = DateDiff("yyyy", #12/31/2024#, #1/1/2025#)
    diffWw = DateDiff("ww", #1/4/2025#, #1/5/2025#, vbSunday)
    dpWw = DatePart("ww", #1/1/2025#, vbMonday, vbFirstFourDays)
    RunDateAndFormat = okClock & "|" & Join(flt, ",") & "|" & _
        Format$(dtAdd, "yyyy-mm-dd") & "|" & diffY & "," & diffWw & "," & dpWw & "|" & _
        Format$(1234.5, "#,##0.00") & "|" & Format$(#2/5/2025 14:05:09#, "yyyy-mm-dd hh:nn:ss AM/PM") & "|" & _
        WeekdayName(1, True, vbMonday) & "|" & MonthName(2, False) & "|" & Format("Abc", ">")
End Function

Public Sub NestedFlow()
    Dim n As Long, acc As Long
    n = 0
    Do Until n >= 5
        n = n + 1
        If n = 4 Then Exit Do
        acc = acc + n
    Loop
    Dim post As Long
    Do
        post = post + 1
    Loop Until post >= 1
    Dim d As Long, r As Long
    d = 0
FixIt:
    On Error GoTo Handler
    r = 30 / d
    On Error GoTo 0
    Range("A1").Value = acc & "|" & post & "|" & r
    Exit Sub
Handler:
    d = 5
    Resume FixIt
End Sub
''',
    )

    out = bridge.eval_vba_function("RunDateAndFormat")
    assert (
        out
        == "True|Alpha,Alphabet|2025-02-28|1,1,1|1,234.50|2025-02-05 02:05:09 PM|Mon|February|ABC"
    )

    bridge.run_vba_macro("NestedFlow", module_name="ModP13B")
    assert bridge.get_cell_value(0, 0) == "6|1|6"

    # Step debugger VM + watches parity
    snap = bridge.vba_debug_start("NestedFlow", module_name="ModP13B", pause_on_entry=True)
    assert snap["paused"] is True
    watches = bridge.vba_debug_eval_watches(
        ['Format$(DateAdd("d", 7, #1/31/2025#), "yyyy-mm-dd")', "DatePart(\"q\", #5/1/2025#)"]
    )
    assert watches[0]["error"] is None
    assert watches[0]["value"] == '"2025-02-07"'
    assert watches[1]["value"] == "2"
    done = bridge.vba_debug_continue()
    assert done["finished"] is True
    assert done["error"] is None
    bridge.vba_debug_stop()
    assert not [w for w in qt_warnings if issubclass(w.category, RuntimeWarning)]


def test_phase13b_dynamic_userform_controls_and_activate(qt_warnings) -> None:
    app = QApplication.instance() or QApplication([])
    bridge = WorkbookBridge()
    bridge.set_vba_source_module(
        "FrmLive",
        "UserForm",
        '''VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmLive
   Caption         =   "Live Form"
   ClientHeight    =   3600
   ClientWidth     =   5100
   Begin MSForms.Label lblStatic
      Caption         =   "Initial"
      Left            =   180
      Top             =   180
      Width           =   1800
      Height          =   300
   End
   Begin MSForms.CommandButton btnGo
      Caption         =   "Go"
      Left            =   180
      Top             =   2400
      Width           =   1440
      Height          =   420
   End
End
Private Sub UserForm_Initialize()
    Dim lbl As Object
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblDyn", True)
    lbl.Left = 24
    lbl.Top = 64
    lbl.Width = 180
    lbl.Height = 24
    Me.Controls.Add "Forms.TextBox.1", "txtDyn", True
    Me.Controls("txtDyn").Text = "BoxVal"
    Me.Controls("txtDyn").Left = 24
    Me.Controls("txtDyn").Top = 96
    Me.Controls("txtDyn").Width = 160
    Me.Controls("txtDyn").Height = 24
    Me.Controls.Remove "lblStatic"
End Sub

Private Sub UserForm_Activate()
    Dim names As String
    Dim c As Object
    For Each c In Me.Controls
        If names <> "" Then names = names & ","
        names = names & c.Name
    Next c
    Range("B1").Value = "activated:" & Me.Controls.Count & ":" & names
    Me.Controls("lblDyn").Caption = "ActiveUpdated"
End Sub

Private Sub btnGo_Click()
    Range("B2").Value = Me.Controls("txtDyn").Text & "|" & Me.Controls("lblDyn").Left & "|" & Me.Controls.Count
    Range("B3").Value = Me.Controls.Count
End Sub
''',
    )

    dlg = VbaUserFormDialog(bridge, "FrmLive")
    try:
        # lblStatic removed in Init stays removed in Qt dialog and default lblDyn caption renders
        assert "lblstatic" not in dlg._controls
        assert "lbldyn" in dlg._controls
        assert "txtdyn" in dlg._controls
        dyn_lbl = dlg._controls["lbldyn"][1]
        dyn_txt = dlg._controls["txtdyn"][1]
        assert isinstance(dyn_lbl, QLabel)
        assert isinstance(dyn_txt, QLineEdit)
        assert dyn_lbl.text() == "lblDyn"
        assert (dyn_lbl.x(), dyn_lbl.y(), dyn_lbl.width(), dyn_lbl.height()) == (24, 64, 180, 24)
        assert dyn_txt.text() == "BoxVal"

        dlg.show()
        app.processEvents()
        # Activate sees tombstone for lblStatic (count=3, deterministic order: btnGo,lblDyn,txtDyn)
        assert bridge.get_cell_value(0, 1) == "activated:3:btnGo,lblDyn,txtDyn"
        assert "lblstatic" not in dlg._controls
        assert dyn_lbl.text() == "ActiveUpdated"

        # Calling activate() a second time is a no-op
        assert dlg.activate() is None

        # Clicking btnGo keeps lblStatic removed and preserves count=3
        dlg.trigger_control_click("btnGo")
        app.processEvents()
        assert bridge.get_cell_value(1, 1) == "BoxVal|24|3"
        assert bridge.get_cell_value(2, 1) == 3.0
        assert "lblstatic" not in dlg._controls
    finally:
        dlg.close()
        app.processEvents()
    assert not [w for w in qt_warnings if issubclass(w.category, RuntimeWarning)]


def test_phase13b_userform_designer_toolbox_canvas_properties_and_frm_sync(
    qt_warnings, tmp_path: Path
) -> None:
    app = QApplication.instance() or QApplication([])
    bridge = WorkbookBridge()
    bridge.set_vba_source_module(
        "ModStd",
        "Standard",
        "Public Function DoubleIt(ByVal x As Double) As Double\n    DoubleIt = x * 2\nEnd Function\n",
    )
    bridge.set_vba_source_module(
        "FrmDesign",
        "UserForm",
        '''VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmDesign
   Caption         =   "Order Entry"
   ClientHeight    =   3600
   ClientWidth     =   5400
End
Private Sub UserForm_Initialize()
End Sub
''',
    )

    dlg = VbaInspectorDialog(bridge)
    try:
        # Backward compatibility check for Phase 12E API contract
        assert isinstance(dlg.source_edit, VbaCodeEditor)
        assert isinstance(dlg.designer_widget, VbaUserFormDesignerWidget)

        # Standard module selected first -> Design tab disabled
        dlg.module_list.setCurrentRow(0)
        app.processEvents()
        assert not dlg.editor_tabs.isTabEnabled(1)

        # Select UserForm module -> Design tab enabled
        dlg.module_list.setCurrentRow(1)
        app.processEvents()
        assert dlg.editor_tabs.isTabEnabled(1)
        dlg.editor_tabs.setCurrentIndex(1)
        app.processEvents()

        dw = dlg.designer_widget
        # Place a Frame via canvas Toolbox click
        dw.select_tool("Frame")
        canvas = dw.canvas
        press_ev = QMouseEvent(
            QMouseEvent.Type.MouseButtonPress,
            QPointF(16 + 16, 36 + 16),
            QPointF(16 + 16, 36 + 16),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.LeftButton,
            Qt.KeyboardModifier.NoModifier,
        )
        canvas.mousePressEvent(press_ev)
        rel_ev = QMouseEvent(
            QMouseEvent.Type.MouseButtonRelease,
            QPointF(16 + 16, 36 + 16),
            QPointF(16 + 16, 36 + 16),
            Qt.MouseButton.LeftButton,
            Qt.MouseButton.NoButton,
            Qt.KeyboardModifier.NoModifier,
        )
        canvas.mouseReleaseEvent(rel_ev)
        app.processEvents()

        # Pointer auto-resets after drop
        assert dw.active_tool == "Pointer"
        spec1 = dw.current_spec()
        assert len(spec1["controls"]) == 1
        assert spec1["controls"][0]["kind"] == "Frame"

        # Add nested TextBox inside the Frame + CommandButton via designer helper & edit properties
        dw.select_tool("TextBox")
        in_frame_pt = QPointF(16 + 28, 36 + 44)
        canvas.mousePressEvent(
            QMouseEvent(
                QMouseEvent.Type.MouseButtonPress,
                in_frame_pt,
                in_frame_pt,
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.LeftButton,
                Qt.KeyboardModifier.NoModifier,
            )
        )
        canvas.mouseReleaseEvent(
            QMouseEvent(
                QMouseEvent.Type.MouseButtonRelease,
                in_frame_pt,
                in_frame_pt,
                Qt.MouseButton.LeftButton,
                Qt.MouseButton.NoButton,
                Qt.KeyboardModifier.NoModifier,
            )
        )
        app.processEvents()
        assert dw.current_spec()["controls"][1]["parent"] == "Frame1"

        dw.add_control("CommandButton", name="btnSave", left=200, top=160, caption="Save Now")
        dw.select_control("btnSave")
        dw.prop_left_spin.setValue(224)
        dw.prop_caption_edit.setText("Confirm Save")
        dw.prop_caption_edit.editingFinished.emit()
        app.processEvents()

        # Delete a temporary control via Delete key
        dw.add_control("CheckBox", name="chkTemp", left=24, top=160)
        assert len(dw.current_spec()["controls"]) == 4
        canvas.keyPressEvent(QKeyEvent(QKeyEvent.Type.KeyPress, Qt.Key.Key_Delete, Qt.KeyboardModifier.NoModifier))
        app.processEvents()
        assert len(dw.current_spec()["controls"]) == 3

        # Trigger Edit Code for btnSave -> switches to Code tab with Private Sub btnSave_Click stub
        dw.select_control("btnSave")
        dw.edit_code_btn.click()
        app.processEvents()
        assert dlg.editor_tabs.currentIndex() == 0
        assert "Private Sub btnSave_Click()" in dlg.source_edit.toPlainText()

        # Verify formatted .frm source and .xlsm roundtrip persistence
        frm_txt = bridge.format_vba_userform_source("FrmDesign")
        assert "VERSION 5.00" in frm_txt
        assert "Begin MSForms.Frame Frame1" in frm_txt
        assert "Begin MSForms.CommandButton btnSave" in frm_txt
        assert "Confirm Save" in frm_txt

        xlsm_path = tmp_path / "designed.xlsm"
        bridge.save_xlsx(xlsm_path)
        reloaded = WorkbookBridge()
        reloaded.open_file(xlsm_path)
        mods = {str(m["name"]).lower(): m for m in reloaded.list_vba_modules()}
        assert "frmdesign" in mods
        re_ctrls = {
            str(c["name"]).lower(): c for c in (mods["frmdesign"]["userform_spec"] or {})["controls"]
        }
        assert set(re_ctrls.keys()) == {"frame1", "textbox1", "btnsave"}
        assert re_ctrls["textbox1"]["parent"] == "Frame1"
        assert re_ctrls["btnsave"]["left"] == 224
        assert re_ctrls["btnsave"]["caption"] == "Confirm Save"
        assert "btnSave_Click" in reloaded.get_vba_module_source("FrmDesign")
    finally:
        dlg.close()
        app.processEvents()
    assert not [w for w in qt_warnings if issubclass(w.category, RuntimeWarning)]
