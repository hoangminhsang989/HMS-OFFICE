"""Phase 12E tests: VBA Step Debugger IDE, OOP Class/On Error/Events, and All 15 UserForm Controls."""

from __future__ import annotations

import warnings
from pathlib import Path

import pytest
from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QContextMenuEvent, QMouseEvent
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QGroupBox,
    QLabel,
    QLineEdit,
    QListWidget,
    QPushButton,
    QRadioButton,
    QScrollBar,
    QSpinBox,
    QTabBar,
    QTabWidget,
)

from hms_excel.app import ExcelMainWindow
from hms_excel.bridge import WorkbookBridge
from hms_excel.ui.dialogs import (
    VbaCodeEditor,
    VbaInspectorDialog,
    VbaSyntaxHighlighter,
    VbaUserFormDialog,
)

_TINY_PNG_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+"
    "ip1sAAAAASUVORK5CYII="
)


@pytest.fixture()
def qt_warnings():
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        yield caught


def test_phase12e_on_error_err_resume_security_inputbox_and_doevents(qt_warnings) -> None:
    bridge = WorkbookBridge()
    bridge.set_vba_input_box_handler(
        lambda prompt, title, default: f"{title}:{default}" if "Ask" in prompt else None
    )
    bridge.set_vba_source_module(
        "ModErr",
        "Standard",
        '''Option Explicit
Public Sub TestErrors()
    Dim n As Long
    On Error Resume Next
    n = 1 / 0
    Range("A1").Value = Err.Number
    Range("A2").Value = Err.Description
    Err.Clear
    Range("A3").Value = Err.Number
    Err.Raise 1234, "MySrc", "Custom boom"
    Range("A4").Value = Err.Number & ":" & Err.Source & ":" & Err.Description
    On Error GoTo Handler
    Err.Raise 555, "StepSrc", "Handled once"
    Range("A5").Value = "after-resume"
    Exit Sub
Handler:
    Range("A6").Value = Err.Number
    Resume Next
End Sub

Public Sub TestInputAndDoEvents()
    Dim a As String
    Dim b As String
    a = InputBox("Ask Name", "BoxTitle", "DefaultVal")
    b = InputBox("Cancelled Prompt", "BoxTitle", "Ignored")
    DoEvents
    Range("B1").Value = a
    Range("B2").Value = b
End Sub

Public Sub TrySecurityBypass()
    On Error Resume Next
    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")
    Range("C1").Value = "SHOULD_NOT_REACH"
End Sub
''',
    )

    bridge.run_vba_macro("TestErrors")
    assert bridge.get_cell_value(0, 0) == 11.0
    assert "division" in str(bridge.get_cell_value(1, 0)).lower()
    assert bridge.get_cell_value(2, 0) == 0.0
    assert bridge.get_cell_value(3, 0) == "1234:MySrc:Custom boom"
    assert bridge.get_cell_value(4, 0) == "after-resume"
    assert bridge.get_cell_value(5, 0) == 555.0

    bridge.run_vba_macro("TestInputAndDoEvents")
    assert bridge.get_cell_value(0, 1) == "BoxTitle:DefaultVal"
    assert bridge.get_cell_value(1, 1) in (None, "")

    with pytest.raises(ValueError, match="blocked|Security|Shell|disabled"):
        bridge.run_vba_macro("TrySecurityBypass")
    assert bridge.get_cell_value(0, 2) in (None, "")


def test_phase12e_class_module_oop_property_implements_withevents_and_with_enum(
    qapp, qt_warnings
) -> None:
    bridge = WorkbookBridge()
    dlg = VbaInspectorDialog(bridge)
    dlg.show()
    qapp.processEvents()

    # Add editable Class module from the UI selector
    dlg.module_kind_combo.setCurrentText("Class")
    dlg.module_name_edit.setText("Counter")
    assert dlg.add_module() is True
    qapp.processEvents()
    assert dlg.source_edit.isReadOnly() is False
    assert dlg.save_module_btn.isEnabled() is True

    dlg.source_edit.setPlainText(
        '''Option Explicit
Public Event ThresholdReached(ByVal val As Long)
Private mVal As Long
Private mLogSheet As String

Private Sub Class_Initialize()
    mVal = 5
    mLogSheet = "Sheet1"
End Sub

Private Sub Class_Terminate()
    Worksheets(mLogSheet).Range("D5").Value = "terminated"
End Sub

Public Property Get Count() As Long
    Count = mVal
End Property

Public Property Let Count(ByVal v As Long)
    mVal = v
    If v >= 20 Then
        RaiseEvent ThresholdReached(v)
    End If
End Property

Public Sub Bump(ByVal delta As Long)
    Me.Count = mVal + delta
End Sub
'''
    )
    assert dlg.save_current_module() is True

    bridge.set_vba_source_module(
        "IWorker",
        "Class",
        '''Public Function Work(ByVal n As Long) As Long
End Function
''',
    )
    bridge.set_vba_source_module(
        "FastWorker",
        "Class",
        '''Implements IWorker
Private Function IWorker_Work(ByVal n As Long) As Long
    IWorker_Work = n * 3
End Function
''',
    )
    bridge.set_vba_source_module(
        "Observer",
        "Class",
        '''Private WithEvents c As Counter

Public Sub Wire(ByVal target As Counter)
    Set c = target
End Sub

Private Sub c_ThresholdReached(ByVal val As Long)
    Range("D4").Value = "event:" & CStr(val)
End Sub
''',
    )
    bridge.set_vba_source_module(
        "Driver",
        "Standard",
        '''Public Enum ModeKind
    mkLow = 10
    mkHigh = 25
End Enum

Public Sub RunOop()
    Dim c As New Counter
    Dim obs As New Observer
    obs.Wire c
    c.Bump 10
    Range("D1").Value = c.Count
    c.Bump mkLow
    Range("D2").Value = c.Count
    Dim w As IWorker
    Set w = New FastWorker
    Range("D3").Value = w.Work(7)
    Set c = Nothing
End Sub
''',
    )

    bridge.run_vba_macro("RunOop", module_name="Driver")
    assert bridge.get_cell_value(0, 3) == 15.0
    assert bridge.get_cell_value(1, 3) == 25.0
    assert bridge.get_cell_value(2, 3) == 21.0
    assert bridge.get_cell_value(3, 3) == "event:25"
    assert bridge.get_cell_value(4, 3) == "terminated"
    dlg.close()


def test_phase12e_workbook_and_worksheet_events_cancel_and_ui_hooks(
    qapp, tmp_path: Path, qt_warnings
) -> None:
    win = ExcelMainWindow()
    win.show()
    win.resize(1200, 760)
    qapp.processEvents()

    bridge = win.bridge
    bridge.add_sheet("Second")
    bridge.set_active_sheet("Sheet1")
    bridge.set_trusted_macros(True)

    bridge.set_vba_source_module(
        "ThisWorkbook",
        "Document",
        '''Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    If Range("A10").Value = "BLOCK_SAVE" Then
        Range("E1").Value = IIf(SaveAsUI, "blocked-saveas", "blocked-save")
        Cancel = True
    Else
        Range("E1").Value = IIf(SaveAsUI, "ok-saveas", "ok-save")
    End If
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    If Range("A11").Value = "BLOCK_CLOSE" Then
        Range("E2").Value = "blocked-close"
        Cancel = True
    End If
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Worksheets("Sheet1").Range("E3").Value = Sh.Name & ":" & Target.Address
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Worksheets("Sheet1").Range("E4").Value = "act:" & Sh.Name
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    Worksheets("Sheet1").Range("E5").Value = "deact:" & Sh.Name
End Sub
''',
    )
    bridge.set_vba_source_module(
        "Sheet1",
        "Document",
        '''Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Range("E6").Value = "dbl:" & Target.Address
    If Target.Row = 2 Then Cancel = True
End Sub

Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    Range("E7").Value = "rclick:" & Target.Address
    If Target.Row = 3 Then Cancel = True
End Sub

Private Sub Worksheet_Deactivate()
    Worksheets("Sheet1").Range("E8").Value = "ws-deact"
End Sub
''',
    )
    bridge.set_vba_source_module(
        "Second",
        "Document",
        '''Private Sub Worksheet_Activate()
    Worksheets("Sheet1").Range("E9").Value = "ws-act-second"
End Sub
''',
    )

    # 1. SheetChange on cell edit
    bridge.set_cell_input(0, 0, "hello")
    assert bridge.get_cell_value(2, 4) == "Sheet1:$A$1"

    # 2. Activate / Deactivate
    bridge.set_active_sheet("Second")
    assert bridge.get_cell_value(3, 4, sheet="Sheet1") == "act:Second"
    assert bridge.get_cell_value(4, 4, sheet="Sheet1") == "deact:Sheet1"
    assert bridge.get_cell_value(7, 4, sheet="Sheet1") == "ws-deact"
    assert bridge.get_cell_value(8, 4, sheet="Sheet1") == "ws-act-second"
    bridge.set_active_sheet("Sheet1")

    # 3. BeforeSave Cancel=True blocks save_xlsx & win.save_file; Cancel=False saves
    bridge.set_cell_input(9, 0, "BLOCK_SAVE")
    blocked_path = tmp_path / "blocked.xlsm"
    with pytest.raises(PermissionError):
        bridge.save_xlsx(blocked_path)
    assert not blocked_path.exists()
    assert bridge.get_cell_value(0, 4) == "blocked-saveas"
    assert win.save_file(blocked_path) is None
    assert not blocked_path.exists()

    bridge.set_cell_input(9, 0, "ALLOW_SAVE")
    ok_path = tmp_path / "allowed.xlsm"
    assert win.save_file(ok_path) == str(ok_path)
    assert ok_path.exists()
    assert bridge.get_cell_value(0, 4) == "ok-saveas"

    # 4. DoubleClick & RightClick UI hooks on GridCanvas
    rect_row2 = win.grid_canvas._cell_rect(1, 0)  # A2 -> row 2 -> Cancel=True
    assert rect_row2 is not None
    dbl_evt = QMouseEvent(
        QMouseEvent.Type.MouseButtonDblClick,
        QPointF(rect_row2.center()),
        QPointF(win.grid_canvas.mapToGlobal(rect_row2.center())),
        Qt.MouseButton.LeftButton,
        Qt.MouseButton.LeftButton,
        Qt.KeyboardModifier.NoModifier,
    )
    QApplication.sendEvent(win.grid_canvas, dbl_evt)
    qapp.processEvents()
    assert bridge.get_cell_value(5, 4) == "dbl:$A$2"
    assert win.grid_canvas.is_editing() is False

    rect_row3 = win.grid_canvas._cell_rect(2, 1)  # B3 -> row 3 -> Cancel=True
    assert rect_row3 is not None
    ctx_evt = QContextMenuEvent(
        QContextMenuEvent.Reason.Mouse,
        rect_row3.center(),
        win.grid_canvas.mapToGlobal(rect_row3.center()),
    )
    QApplication.sendEvent(win.grid_canvas, ctx_evt)
    qapp.processEvents()
    assert bridge.get_cell_value(6, 4) == "rclick:$B$3"

    # 5. BeforeClose Cancel=True blocks MainWindow close; Cancel=False allows close
    bridge.set_cell_input(10, 0, "BLOCK_CLOSE")
    win.close()
    qapp.processEvents()
    assert win.isVisible() is True
    assert bridge.get_cell_value(1, 4) == "blocked-close"

    bridge.set_cell_input(10, 0, "ALLOW_CLOSE")
    win.set_unsaved_prompt_handler(lambda _action: "discard")
    win.close()
    qapp.processEvents()
    assert win.isVisible() is False


def test_phase12e_userform_all_15_controls_nesting_meta_and_queryclose(
    qapp, qt_warnings
) -> None:
    bridge = WorkbookBridge()
    bridge.set_selection((1, 1), [(1, 1, 3, 2)])  # B2:C4 for RefEdit picker

    frm_source = f'''VERSION 5.00
Begin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} AllControlsForm
   Caption         =   "All 15 Controls"
   ClientHeight    =   420
   ClientWidth     =   520
   Begin MSForms.Label lblHdr
      Caption         =   "Header"
      Left            =   8
      Top             =   8
      Width           =   120
      Height          =   20
   End
   Begin MSForms.Frame fraGroup
      Caption         =   "Customer Group"
      Left            =   8
      Top             =   34
      Width           =   240
      Height          =   120
      Begin MSForms.TextBox txtInside
         Left            =   10
         Top             =   24
         Width           =   140
         Height          =   24
      End
      Begin MSForms.CheckBox chkAgree
         Caption         =   "Agree"
         Left            =   10
         Top             =   56
         Width           =   100
         Height          =   22
      End
      Begin MSForms.OptionButton optVip
         Caption         =   "VIP"
         Left            =   120
         Top             =   56
         Width           =   80
         Height          =   22
      End
   End
   Begin MSForms.MultiPage mpgTabs
      Left            =   8
      Top             =   162
      Width           =   240
      Height          =   130
      Begin Page PageOne
         Caption         =   "Inputs"
         Begin MSForms.SpinButton spnQty
            Left            =   12
            Top             =   12
            Width           =   60
            Height          =   26
            Min             =   1
            Max             =   20
         End
         Begin MSForms.ScrollBar scrRate
            Left            =   12
            Top             =   48
            Width           =   160
            Height          =   20
            Min             =   0
            Max             =   100
         End
      End
      Begin Page PageTwo
         Caption         =   "Lists"
         Begin MSForms.ListBox lstItems
            Left            =   12
            Top             =   10
            Width           =   140
            Height          =   60
         End
      End
   End
   Begin MSForms.TabStrip tbsNav
      Left            =   260
      Top             =   8
      Width           =   200
      Height          =   28
   End
   Begin MSForms.ComboBox cmbTier
      Left            =   260
      Top             =   44
      Width           =   140
      Height          =   24
   End
   Begin MSForms.ToggleButton tglLock
      Caption         =   "Lock"
      Left            =   260
      Top             =   76
      Width           =   90
      Height          =   26
   End
   Begin MSForms.Image imgBadge
      Left            =   360
      Top             =   76
      Width           =   40
      Height          =   40
      PictureDataB64  =   "{_TINY_PNG_B64}"
      PictureSizeMode =   3
   End
   Begin MSForms.RefEdit refTarget
      Left            =   260
      Top             =   116
      Width           =   180
      Height          =   24
   End
   Begin MSForms.CommandButton btnApply
      Caption         =   "Apply"
      Left            =   260
      Top             =   154
      Width           =   90
      Height          =   28
   End
End
Private Sub UserForm_Initialize()
    txtInside.Value = "Acme"
    lstItems.AddItem "Alpha"
    lstItems.AddItem "Beta"
    lstItems.AddItem "Gamma"
    lstItems.RemoveItem 1
    cmbTier.Clear
    cmbTier.AddItem "Gold"
    cmbTier.AddItem "Silver"
    spnQty.Min = 2
    spnQty.Max = 15
    spnQty.Value = 4
    chkAgree.Enabled = False
    lblHdr.Caption = "Initialized"
End Sub

Private Sub tglLock_Change()
    Range("F1").Value = Me.tglLock.Value
End Sub

Private Sub spnQty_Change()
    Range("F2").Value = Me.spnQty.Value
End Sub

Private Sub btnApply_Click()
    Range("F3").Value = Me.txtInside.Value & "|" & Me.refTarget.Value & "|" & Me.lstItems.Value
    Range("F4").Value = Me.chkAgree.Value
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If Me.txtInside.Value = "KEEP_OPEN" Then
        Range("F5").Value = "prevented"
        Cancel = 1
    Else
        Range("F5").Value = "closed"
    End If
End Sub
'''

    bridge.set_vba_source_module("AllControlsForm", "UserForm", frm_source)
    dlg = VbaUserFormDialog(bridge, "AllControlsForm")
    dlg.show()
    qapp.processEvents()

    # Check all 15 widget types & parent container hierarchy
    fra = dlg.control_widget("fraGroup")
    txt = dlg.control_widget("txtInside")
    chk = dlg.control_widget("chkAgree")
    opt = dlg.control_widget("optVip")
    mpg = dlg.control_widget("mpgTabs")
    spn = dlg.control_widget("spnQty")
    scr = dlg.control_widget("scrRate")
    lst = dlg.control_widget("lstItems")
    tbs = dlg.control_widget("tbsNav")
    cmb = dlg.control_widget("cmbTier")
    tgl = dlg.control_widget("tglLock")
    img = dlg.control_widget("imgBadge")
    ref = dlg.control_widget("refTarget")
    btn = dlg.control_widget("btnApply")
    lbl = dlg.control_widget("lblHdr")

    assert isinstance(fra, QGroupBox)
    assert isinstance(txt, QLineEdit) and txt.parentWidget() is fra
    assert isinstance(chk, QCheckBox) and chk.parentWidget() is fra
    assert isinstance(opt, QRadioButton)
    assert isinstance(mpg, QTabWidget) and mpg.count() == 2
    assert isinstance(spn, QSpinBox) and spn.parentWidget() is mpg.widget(0)
    assert isinstance(scr, QScrollBar) and scr.parentWidget() is mpg.widget(0)
    assert isinstance(lst, QListWidget) and lst.parentWidget() is mpg.widget(1)
    assert isinstance(tbs, QTabBar)
    assert isinstance(cmb, QComboBox)
    assert isinstance(tgl, QPushButton) and tgl.isCheckable() is True
    assert isinstance(img, QLabel) and img.pixmap() is not None and not img.pixmap().isNull()
    assert isinstance(btn, QPushButton)
    assert isinstance(lbl, QLabel) and lbl.text() == "Initialized"

    # Sync from UserForm_Initialize meta (.AddItem / .RemoveItem / .Min / .Max / .Enabled / .Caption)
    assert txt.text() == "Acme"
    assert [lst.item(i).text() for i in range(lst.count())] == ["Alpha", "Gamma"]
    assert [cmb.itemText(i) for i in range(cmb.count())] == ["Gold", "Silver"]
    assert spn.minimum() == 2 and spn.maximum() == 15 and spn.value() == 4
    assert chk.isEnabled() is False

    # RefEdit selection picker populates B2:C4
    ref.pick_button.click()
    qapp.processEvents()
    assert ref.text() == "B2:C4"

    # Interactive _Change + _Click events
    lst.setCurrentRow(1)  # Gamma
    tgl.setChecked(True)
    spn.setValue(9)
    btn.click()
    qapp.processEvents()
    assert bridge.get_cell_value(0, 5) == True  # noqa: E712
    assert bridge.get_cell_value(1, 5) == 9.0
    assert bridge.get_cell_value(2, 5) == "Acme|B2:C4|Gamma"

    # UserForm_QueryClose blocking & permitting close
    txt.setText("KEEP_OPEN")
    dlg.close()
    qapp.processEvents()
    assert dlg.isVisible() is True
    assert bridge.get_cell_value(4, 5) == "prevented"

    txt.setText("DONE")
    dlg.close()
    qapp.processEvents()
    assert dlg.isVisible() is False
    assert bridge.get_cell_value(4, 5) == "closed"


def test_phase12e_vba_ide_debugger_highlighter_breakpoints_locals_watch_immediate(
    qapp, qt_warnings
) -> None:
    bridge = WorkbookBridge()
    bridge.set_vba_source_module(
        "StdHelper",
        "Standard",
        '''Public Function DoubleIt(ByVal v As Long) As Long
    DoubleIt = v * 2
End Function
''',
    )
    bridge.set_vba_source_module(
        "StdMain",
        "Standard",
        '''Public Sub StepTarget()
    Dim x As Long
    Dim y As Long
    x = 5
    y = StdHelper.DoubleIt(x)
    Range("G1").Value = y
    Debug.Print "y=" & CStr(y)
End Sub
''',
    )

    dlg = VbaInspectorDialog(bridge)
    dlg.show()
    qapp.processEvents()

    assert isinstance(dlg.source_edit, VbaCodeEditor)
    assert isinstance(dlg._highlighter, VbaSyntaxHighlighter)

    # Select StdMain
    for i in range(dlg.module_list.count()):
        if "StdMain" in dlg.module_list.item(i).text():
            dlg.module_list.setCurrentRow(i)
            break
    qapp.processEvents()

    dlg.udf_name_edit.setText("StepTarget")
    # Place cursor on line 4 ("    x = 5") and press toggle_breakpoint (F9)
    cur = dlg.source_edit.textCursor()
    cur.setPosition(dlg.source_edit.document().findBlockByNumber(3).position())
    dlg.source_edit.setTextCursor(cur)
    assert dlg.toggle_breakpoint() is True
    assert 4 in dlg.source_edit.breakpoints()

    # Run F5 Continue -> hits breakpoint at line 4
    snap = dlg.debug_continue_or_start()
    assert snap is not None and snap["paused"] is True and snap["line"] == 4
    assert dlg.debug_stop_btn.isEnabled() is True

    # Add Watch expression and inspect it
    assert dlg.add_watch("x * 10") is True
    assert dlg.watch_table.rowCount() == 1

    # F8 Step Into -> executes x = 5, pauses on line 5
    snap2 = dlg.debug_step_into()
    assert snap2 is not None and snap2["line"] == 5
    locals_map = {
        dlg.locals_table.item(r, 0).text(): dlg.locals_table.item(r, 1).text()
        for r in range(dlg.locals_table.rowCount())
    }
    assert locals_map.get("x") == "5"
    assert dlg.watch_table.item(0, 1).text() == "50"

    # Immediate Window: mutate x -> 20 & query
    imm_res = dlg.eval_immediate("x = 20")
    assert "Error" not in imm_res
    assert dlg.eval_immediate("? x * 2") == "40"

    # Test Step Into into StdHelper.DoubleIt (switches module & adds Call Stack frame!)
    snap3 = dlg.debug_step_into()
    assert snap3 is not None and snap3["paused"] is True
    if snap3["module_name"] == "StdHelper":
        assert dlg.call_stack_list.count() >= 2
        snap4 = dlg.debug_step_out()
        assert snap4 is not None

    # Abort via debug_stop -> uncommitted cell writes MUST NOT leak to G1
    dlg.debug_stop()
    assert bridge.get_cell_value(0, 6) in (None, "")

    # Now start F5 again to breakpoint line 4, then F5 Continue to completion & commit!
    dlg.debug_continue_or_start()
    fin = dlg.debug_continue_or_start()
    assert fin is not None and fin["finished"] is True
    assert bridge.get_cell_value(0, 6) == 10.0
    assert "y=10" in dlg.macro_output_edit.toPlainText()

    # Committed debug edits are atomically undoable
    assert bridge.can_undo() is True
    bridge.undo()
    assert bridge.get_cell_value(0, 6) in (None, "")

    # Read-only debug commit pushes no empty Undo entry
    bridge2 = WorkbookBridge()
    bridge2.set_vba_source_module(
        "StdRo",
        "Standard",
        "Public Sub ReadOnlySub()\n    Dim z As Long\n    z = 1 + 2\nEnd Sub\n",
    )
    bridge2.vba_debug_start("ReadOnlySub", module_name="StdRo", pause_on_entry=False)
    res_ro = bridge2.vba_debug_commit()
    assert res_ro["changed_cells"] == 0
    # Only the initial set_vba_source_module command is on the undo stack
    assert bridge2.undo() is True
    assert bridge2.can_undo() is False

    dlg.close()


def test_phase12e_review_security_isolation_userform_meta_persistence_and_cleanup(
    qapp, tmp_path: Path, qt_warnings
) -> None:
    from hms_excel_core import VbaSecurityError

    # 1. UNC & local picture_path in UserForm Image must NEVER perform disk/network I/O
    local_img = tmp_path / "secret.png"
    local_img.write_bytes(
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01"
        b"\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00"
        b"\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82"
    )
    bridge = WorkbookBridge()
    bridge.set_vba_source_module(
        "SecForm",
        "UserForm",
        f'''VERSION 5.00
Begin {{C62A69F0-16DC-11CE-9E98-00AA00574A4F}} SecForm
   Caption         =   "Security & Meta"
   ClientHeight    =   260
   ClientWidth     =   360
   Begin MSForms.Image imgUnc
      Left            =   10
      Top             =   10
      Width           =   40
      Height          =   40
      Picture         =   "\\\\127.0.0.1\\share\\leak.png"
   End
   Begin MSForms.Image imgLocal
      Left            =   60
      Top             =   10
      Width           =   40
      Height          =   40
      PicturePath     =   "{local_img}"
   End
   Begin MSForms.CheckBox chkOpt
      Caption         =   "Option"
      Left            =   10
      Top             =   60
      Width           =   100
      Height          =   24
   End
   Begin MSForms.ListBox lstChoices
      Left            =   10
      Top             =   90
      Width           =   140
      Height          =   60
   End
   Begin MSForms.CommandButton btnToggleBack
      Caption         =   "ToggleBack"
      Left            =   160
      Top             =   60
      Width           =   100
      Height          =   28
   End
   Begin MSForms.CommandButton btnDanger
      Caption         =   "Danger"
      Left            =   160
      Top             =   96
      Width           =   100
      Height          =   28
   End
End
Private Sub UserForm_Initialize()
    chkOpt.Enabled = False
    lstChoices.AddItem "One"
    lstChoices.AddItem "Two"
End Sub

Private Sub btnToggleBack_Click()
    Range("H1").Value = lstChoices.ListCount
    chkOpt.Enabled = True
End Sub

Private Sub btnDanger_Click()
    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")
End Sub
''',
    )

    uf = VbaUserFormDialog(bridge, "SecForm")
    uf.show()
    qapp.processEvents()

    img_unc = uf.control_widget("imgUnc")
    img_local = uf.control_widget("imgLocal")
    chk = uf.control_widget("chkOpt")
    assert isinstance(img_unc, QLabel) and img_unc.pixmap().isNull()
    assert isinstance(img_local, QLabel) and img_local.pixmap().isNull()
    assert isinstance(chk, QCheckBox) and chk.isEnabled() is False

    # 2. Initialize items persist into btnToggleBack_Click (ListCount == 2) AND chkOpt re-enables to design default True
    uf.control_widget("btnToggleBack").click()
    qapp.processEvents()
    assert bridge.get_cell_value(0, 7) == 2.0
    assert chk.isEnabled() is True

    # 3. VbaSecurityError in UserForm callback is NEVER swallowed
    with pytest.raises(VbaSecurityError):
        uf.trigger_control_click("btnDanger")
    uf.close()

    # 4. Watch isolation + Immediate min_frame_depth + Private/Public Const + MainWindow close cleanup
    win = ExcelMainWindow()
    win.show()
    qapp.processEvents()
    insp = win.open_vba_inspector_dialog()
    win.bridge.set_vba_source_module(
        "ModConstA",
        "Standard",
        '''Private Const SECRET_K As Long = 77
Public Function GetA() As Long
    GetA = SECRET_K
End Function
''',
    )
    win.bridge.set_vba_source_module(
        "ModConstB",
        "Standard",
        '''Public Sub StepConst()
    Dim SECRET_K As Long
    On Error Resume Next
    SECRET_K = 9
    Range("H2").Value = SECRET_K
End Sub
''',
    )
    insp.refresh()
    for i in range(insp.module_list.count()):
        if "ModConstB" in insp.module_list.item(i).text():
            insp.module_list.setCurrentRow(i)
            break
    qapp.processEvents()
    insp.udf_name_edit.setText("StepConst")
    snap_start = insp.start_debug_session(pause_on_entry=True)
    assert snap_start is not None and snap_start["paused"] is True
    win.bridge.vba_debug_step_into()
    win.bridge.vba_debug_step_into()
    # Failing watch with active On Error Resume Next MUST NOT corrupt suspended debuggee frame!
    insp.add_watch("1 / 0")
    assert "Error" in insp.watch_table.item(0, 1).text()
    fin = insp.debug_continue_or_start()
    assert fin is not None and fin["finished"] is True
    assert win.bridge.get_cell_value(1, 7) == 9.0
    assert win.bridge.eval_vba_function("GetA") == 77.0

    # Closing MainWindow cleanly closes child VbaInspectorDialog
    win.set_unsaved_prompt_handler(lambda _a: "discard")
    win.close()
    qapp.processEvents()
    assert win.isVisible() is False

