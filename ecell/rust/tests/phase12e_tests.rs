use std::collections::HashMap;
use std::sync::Arc;

use hms_excel_core::formula::EvalValue;
use hms_excel_core::grid::{CellValue, GridError, Workbook};
use hms_excel_core::vba::debugger::VbaDebugSession;
use hms_excel_core::vba::{
    run_vba_macro, run_vba_module_proc_ex, split_userform_designer_and_code, VbaInputBoxFn,
    VbaModuleInfo, VbaModuleKind, VbaProjectInfo, VbaUserFormControlKind, VbaWorkbookHost,
};

struct TestVbaHost {
    active: String,
    cells: HashMap<(String, u32, u16), CellValue>,
    logs: Vec<String>,
    do_events_calls: usize,
    input_reply: Option<String>,
}

impl TestVbaHost {
    fn new() -> Self {
        Self {
            active: "Sheet1".to_string(),
            cells: HashMap::new(),
            logs: Vec::new(),
            do_events_calls: 0,
            input_reply: Some("user-input".to_string()),
        }
    }
}

impl VbaWorkbookHost for TestVbaHost {
    fn active_sheet(&self) -> String {
        self.active.clone()
    }

    fn sheet_exists(&self, name: &str) -> bool {
        name.eq_ignore_ascii_case("Sheet1")
    }

    fn resolve_range(
        &self,
        sheet_override: Option<&str>,
        reference: &str,
    ) -> Result<(String, u32, u16, u32, u16), GridError> {
        let sh = sheet_override.unwrap_or(&self.active).to_string();
        let trimmed = reference.trim().replace('$', "");
        let coord = hms_excel_core::grid::CellCoord::from_a1(&trimmed)?;
        Ok((sh, coord.row, coord.col, coord.row, coord.col))
    }

    fn get_cell_value(&self, sheet: &str, r: u32, c: u16) -> CellValue {
        self.cells
            .get(&(sheet.to_ascii_lowercase(), r, c))
            .cloned()
            .unwrap_or(CellValue::Empty)
    }

    fn get_cell_formula(&self, _sheet: &str, _r: u32, _c: u16) -> Option<String> {
        None
    }

    fn set_cell_input(
        &mut self,
        sheet: &str,
        r: u32,
        c: u16,
        input: &str,
    ) -> Result<(), GridError> {
        let v = if let Ok(n) = input.parse::<f64>() {
            CellValue::Number(n)
        } else {
            CellValue::Text(input.to_string())
        };
        self.cells.insert((sheet.to_ascii_lowercase(), r, c), v);
        Ok(())
    }

    fn emit_log(&mut self, line: String) {
        self.logs.push(line);
    }

    fn on_input_box(
        &mut self,
        _prompt: &str,
        _title: &str,
        default_val: &str,
    ) -> Result<Option<String>, GridError> {
        Ok(Some(
            self.input_reply
                .clone()
                .unwrap_or_else(|| default_val.to_string()),
        ))
    }

    fn on_do_events(&mut self) -> Result<(), GridError> {
        self.do_events_calls += 1;
        Ok(())
    }
}

fn make_module(name: &str, kind: VbaModuleKind, source: &str) -> VbaModuleInfo {
    VbaModuleInfo {
        name: name.to_string(),
        stream_name: name.to_string(),
        kind,
        text_offset: 0,
        source: source.to_string(),
        raw_source: source.to_string(),
        attributes: Vec::new(),
        procedures: Vec::new(),
        user_edited: true,
        userform_spec: None,
    }
}

fn make_project(modules: Vec<VbaModuleInfo>) -> VbaProjectInfo {
    VbaProjectInfo {
        project_name: "VBAProject".to_string(),
        sys_kind: 3,
        lcid: 1033,
        codepage: 1252,
        doc_string: String::new(),
        modules,
        removed_modules: Vec::new(),
        references: Vec::new(),
        parse_error: None,
    }
}

#[test]
fn task1_userform_all_15_control_kinds_and_nested_frm_containers() {
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.Frame"),
        VbaUserFormControlKind::Frame
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.MultiPage"),
        VbaUserFormControlKind::MultiPage
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.TabStrip"),
        VbaUserFormControlKind::TabStrip
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.ToggleButton"),
        VbaUserFormControlKind::ToggleButton
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.SpinButton"),
        VbaUserFormControlKind::SpinButton
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.ScrollBar"),
        VbaUserFormControlKind::ScrollBar
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("MSForms.Image"),
        VbaUserFormControlKind::Image
    );
    assert_eq!(
        VbaUserFormControlKind::parse_flexible("RefEdit.Ctrl"),
        VbaUserFormControlKind::RefEdit
    );

    let frm = r#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} RichForm
   Caption         =   "Rich Controls"
   ClientHeight    =   4800
   ClientWidth     =   6600
   Begin MSForms.Frame fraOptions
      Caption      =   "Settings"
      Left         =   180
      Top          =   180
      Width        =   3000
      Height       =   1800
      Begin MSForms.ToggleButton tglActive
         Caption   =   "Enabled"
         Value     =   "True"
      End
      Begin MSForms.SpinButton spnQty
         Min       =   1
         Max       =   50
         SmallChange = 5
         Value     =   "15"
      End
   End
   Begin MSForms.MultiPage mpMain
      Left         =   180
      Top          =   2100
      Width        =   4500
      Height       =   1800
      Begin MSForms.Page Page1
         Caption   =   "General"
         Begin MSForms.RefEdit refRange
            Text   =   "$A$1:$B$5"
         End
      End
      Begin MSForms.Page Page2
         Caption   =   "Media"
         Begin MSForms.ScrollBar scrZoom
            Min    =   10
            Max    =   200
            SmallChange = 5
            LargeChange = 25
            Value  =   "100"
         End
         Begin MSForms.Image imgLogo
            Picture = "logo.png"
            PictureSizeMode = 1
         End
      End
   End
   Begin MSForms.TabStrip tsView
      Tabs         =   "Raw;Summary;Chart"
   End
End
Private Sub UserForm_Initialize()
    spnQty.Value = 20
End Sub
"#;

    let (spec_opt, code) = split_userform_designer_and_code("RichForm", frm);
    let spec = spec_opt.expect("parsed form spec");
    assert_eq!(spec.caption, "Rich Controls");
    assert!(code.contains("Private Sub UserForm_Initialize()"));
    assert_eq!(spec.controls.len(), 8);

    let fra = spec
        .controls
        .iter()
        .find(|c| c.name == "fraOptions")
        .unwrap();
    assert_eq!(fra.kind, VbaUserFormControlKind::Frame);
    assert_eq!(fra.parent, None);

    let tgl = spec
        .controls
        .iter()
        .find(|c| c.name == "tglActive")
        .unwrap();
    assert_eq!(tgl.kind, VbaUserFormControlKind::ToggleButton);
    assert_eq!(tgl.parent.as_deref(), Some("fraOptions"));
    assert_eq!(tgl.value, "True");

    let spn = spec.controls.iter().find(|c| c.name == "spnQty").unwrap();
    assert_eq!(spn.kind, VbaUserFormControlKind::SpinButton);
    assert_eq!(spn.parent.as_deref(), Some("fraOptions"));
    assert_eq!(spn.min_val, Some(1));
    assert_eq!(spn.max_val, Some(50));
    assert_eq!(spn.small_change, Some(5));

    let mp = spec.controls.iter().find(|c| c.name == "mpMain").unwrap();
    assert_eq!(mp.kind, VbaUserFormControlKind::MultiPage);
    assert_eq!(mp.items, vec!["General", "Media"]);

    let rref = spec.controls.iter().find(|c| c.name == "refRange").unwrap();
    assert_eq!(rref.kind, VbaUserFormControlKind::RefEdit);
    assert_eq!(rref.parent.as_deref(), Some("mpMain"));
    assert_eq!(rref.page_index, Some(0));
    assert_eq!(rref.value, "$A$1:$B$5");

    let scr = spec.controls.iter().find(|c| c.name == "scrZoom").unwrap();
    assert_eq!(scr.kind, VbaUserFormControlKind::ScrollBar);
    assert_eq!(scr.parent.as_deref(), Some("mpMain"));
    assert_eq!(scr.page_index, Some(1));
    assert_eq!(scr.large_change, Some(25));

    let img = spec.controls.iter().find(|c| c.name == "imgLogo").unwrap();
    assert_eq!(img.kind, VbaUserFormControlKind::Image);
    assert_eq!(img.picture_path, "logo.png");
    assert_eq!(img.picture_size_mode, 1);

    let ts = spec.controls.iter().find(|c| c.name == "tsView").unwrap();
    assert_eq!(ts.kind, VbaUserFormControlKind::TabStrip);
    assert_eq!(ts.items, vec!["Raw", "Summary", "Chart"]);
}

#[test]
fn task2_on_error_resume_goto_err_and_security_bypass() {
    let mod1 = make_module(
        "Module1",
        VbaModuleKind::Standard,
        r#"
Sub TestOnError()
    Dim x As Long
    On Error Resume Next
    x = 10 / 0
    Range("A1").Value = Err.Number
    Err.Clear
    Range("A2").Value = Err.Number

    On Error GoTo HandleErr
    Err.Raise 513, "ModSrc", "Boom"
    Range("A3").Value = "AfterRaise"
    Exit Sub

HandleErr:
    Range("A4").Value = Err.Number & ":" & Err.Source & ":" & Err.Description
    Resume Next
End Sub

Sub TestResumeRetryAndLabel()
    Dim denom As Long
    denom = 0
    On Error GoTo FixDenom
    Range("B1").Value = 20 / denom
    Exit Sub
FixDenom:
    denom = 4
    Resume
End Sub

Sub TestSecurityBypassesOnError()
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
End Sub
"#,
    );
    let proj = make_project(vec![mod1]);
    let mut host = TestVbaHost::new();

    run_vba_macro(&proj, "TestOnError", &[], &mut host).expect("TestOnError");
    assert_eq!(host.get_cell_value("Sheet1", 0, 0), CellValue::Number(11.0));
    assert_eq!(host.get_cell_value("Sheet1", 1, 0), CellValue::Number(0.0));
    assert_eq!(
        host.get_cell_value("Sheet1", 3, 0),
        CellValue::Text("513:ModSrc:Boom".to_string())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 2, 0),
        CellValue::Text("AfterRaise".to_string())
    );

    run_vba_macro(&proj, "TestResumeRetryAndLabel", &[], &mut host).expect("Resume");
    assert_eq!(host.get_cell_value("Sheet1", 0, 1), CellValue::Number(5.0));

    let err = run_vba_macro(&proj, "TestSecurityBypassesOnError", &[], &mut host)
        .expect_err("VbaSecurityError must bypass On Error Resume Next");
    assert!(matches!(err, GridError::VbaSecurityError(_)), "got {err:?}");
}

#[test]
fn task2_class_oop_props_implements_withevents_with_enum_inputbox_doevents() {
    let iface = make_module(
        "IService",
        VbaModuleKind::Class,
        r#"
Public Function Compute(ByVal x As Long) As Long
End Function
"#,
    );
    let box_cls = make_module(
        "BoxVal",
        VbaModuleKind::Class,
        r#"
Public Num As Long
"#,
    );
    let pub_cls = make_module(
        "CounterClass",
        VbaModuleKind::Class,
        r#"
Implements IService
Public Event Changed(ByVal NewVal As Long, ByRef Allow As Boolean)

Private mCount As Long
Private mChild As BoxVal
Private mLog As String

Private Sub Class_Initialize()
    mLog = mLog & "Init;"
End Sub

Private Sub Class_Terminate()
    mLog = mLog & "Term"
    Range("C1").Value = mLog
End Sub

Public Property Get Value() As Long
    Value = mCount
End Property

Public Property Let Value(ByVal v As Long)
    Dim ok As Boolean
    ok = True
    RaiseEvent Changed(v, ok)
    If ok Then
        mCount = v
    End If
End Property

Public Property Get Child() As BoxVal
    Set Child = mChild
End Property

Public Property Set Child(ByVal b As BoxVal)
    Set mChild = b
End Property

Private Function IService_Compute(ByVal x As Long) As Long
    IService_Compute = x + mCount
End Function
"#,
    );
    let mod1 = make_module(
        "Module1",
        VbaModuleKind::Standard,
        r#"
Public Enum StatusCode
    CodeOk = 10
    CodeHigh = 99
End Enum

Private WithEvents gCounter As CounterClass

Private Sub gCounter_Changed(ByVal NewVal As Long, ByRef Allow As Boolean)
    If NewVal > CodeHigh Then
        Allow = False
    End If
    Range("A1").Value = "Evt:" & NewVal & ":" & Allow
End Sub

Sub RunAll()
    Dim c As New CounterClass
    Dim svc As IService
    Dim ans As String
    Set gCounter = c
    c.Value = 25
    Range("A2").Value = c.Value
    c.Value = 150
    Range("A3").Value = c.Value

    With c
        Dim bx As New BoxVal
        bx.Num = 77
        Set .Child = bx
        Range("A4").Value = .Child.Num
    End With

    Set svc = c
    Range("A5").Value = svc.Compute(CodeOk)

    ans = InputBox("Enter?", "T", "def")
    Range("A6").Value = ans
    DoEvents

    Set gCounter = Nothing
    Set svc = Nothing
    Set c = Nothing
End Sub
"#,
    );

    let proj = make_project(vec![iface, box_cls, pub_cls, mod1]);
    let mut host = TestVbaHost::new();
    run_vba_macro(&proj, "RunAll", &[], &mut host).expect("RunAll");

    assert_eq!(
        host.get_cell_value("Sheet1", 0, 0),
        CellValue::Text("Evt:150:False".to_string())
    );
    assert_eq!(host.get_cell_value("Sheet1", 1, 0), CellValue::Number(25.0));
    assert_eq!(host.get_cell_value("Sheet1", 2, 0), CellValue::Number(25.0));
    assert_eq!(host.get_cell_value("Sheet1", 3, 0), CellValue::Number(77.0));
    assert_eq!(host.get_cell_value("Sheet1", 4, 0), CellValue::Number(35.0));
    assert_eq!(
        host.get_cell_value("Sheet1", 5, 0),
        CellValue::Text("user-input".to_string())
    );
    assert_eq!(host.do_events_calls, 1);
    assert_eq!(
        host.get_cell_value("Sheet1", 0, 2),
        CellValue::Text("Init;Term".to_string())
    );
}

#[test]
fn task2_step_debugger_breakpoints_step_modes_locals_watch_immediate_and_abort() {
    let helper_cls = make_module(
        "Calc",
        VbaModuleKind::Class,
        r#"
Public Function AddTwice(ByVal a As Long) As Long
    Dim r As Long
    r = a * 2
    AddTwice = r
End Function
"#,
    );
    let mod1 = make_module(
        "Module1",
        VbaModuleKind::Standard,
        r#"
Sub DebugDemo()
    Dim x As Long
    Dim calc As New Calc
    Dim y As Long
    x = 5
    y = calc.AddTwice(x)
    Debug.Print "y=" & y
    Range("A1").Value = y + 1
End Sub
"#,
    );
    let proj = make_project(vec![helper_cls, mod1]);
    let wb = Workbook::new();

    // Test F8 StepInto across Class method, Immediate, Watch, StepOut, and buffered commit vs abort
    let mut sess = VbaDebugSession::start(
        &proj,
        wb.clone(),
        "Sheet1".to_string(),
        "DebugDemo",
        None,
        &[],
        &[],
        Some(VbaInputBoxFn(Arc::new(|_, _, d| Ok(Some(d.to_string()))))),
        true,
    )
    .expect("start debug session");

    let snap0 = sess.snapshot();
    assert!(snap0.paused);
    assert_eq!(snap0.module_name.as_deref(), Some("Module1"));

    // Step until y = calc.AddTwice(x) steps into AddTwice
    let mut entered_calc = false;
    for _ in 0..12 {
        let s = sess.step_into();
        if s.module_name.as_deref() == Some("Calc") && s.proc_name.as_deref() == Some("AddTwice") {
            entered_calc = true;
            assert!(
                s.call_stack.len() >= 2,
                "call stack should show DebugDemo -> AddTwice"
            );
            let watches = sess.eval_watches(&["a * 10".to_string()]);
            assert_eq!(watches[0].value, "50");
            let imm = sess.eval_immediate("? a + 1").expect("immediate");
            assert_eq!(imm, "6");
            break;
        }
    }
    assert!(
        entered_calc,
        "F8 StepInto must enter Class method Calc.AddTwice"
    );

    let s_out = sess.step_out();
    assert_eq!(s_out.module_name.as_deref(), Some("Module1"));
    assert_eq!(s_out.proc_name.as_deref(), Some("DebugDemo"));

    let s_done = sess.continue_run();
    assert!(s_done.finished);
    assert_eq!(s_done.changed_cells, 1);
    assert!(s_done.logs.contains(&"y=10".to_string()));
    let pending = sess.host.pending_edits_by_sheet();
    assert_eq!(pending.len(), 1);
    // Original wb was untouched during debug session
    assert_eq!(wb.get_cell_value("Sheet1", 0, 0).unwrap(), CellValue::Empty);

    // Also test breakpoint hit directly without pause_on_entry (DebugDemo line 6 = x = 5)
    let sess_bp = VbaDebugSession::start(
        &proj,
        wb,
        "Sheet1".to_string(),
        "DebugDemo",
        None,
        &[],
        &[("Module1".to_string(), 6)],
        None,
        false,
    )
    .expect("breakpoint start");
    let sb = sess_bp.snapshot();
    assert!(sb.paused);
    assert_eq!(sb.line, Some(6));
}

#[test]
fn task2_byref_cancel_out_args_via_module_proc_ex() {
    let this_wb = make_module(
        "ThisWorkbook",
        VbaModuleKind::Document,
        r#"
Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, ByRef Cancel As Boolean)
    If SaveAsUI Then
        Cancel = True
    End If
End Sub
"#,
    );
    let proj = make_project(vec![this_wb]);
    let mut host = TestVbaHost::new();
    let out = run_vba_module_proc_ex(
        &proj,
        "ThisWorkbook",
        "Workbook_BeforeSave",
        &[
            Some(EvalValue::Scalar(CellValue::Bool(true))),
            Some(EvalValue::Scalar(CellValue::Bool(false))),
        ],
        None,
        None,
        None,
        &mut host,
    )
    .expect("BeforeSave");
    assert_eq!(
        out.out_args.get(1),
        Some(&Some(EvalValue::Scalar(CellValue::Bool(true))))
    );
}

#[test]
fn review_fixes_watch_isolation_call_resume_redos_props_consts_and_liveness() {
    // 1. Callee On Error Resume Next + Resume/Resume Next exact line semantics (no premature caller pc+1)
    // 2. Non-Class Property Get/Let order-independence, Private vs Public Const/Enum, ReDoS Like, With/Collection lifetime
    let box_cls = make_module(
        "ItemObj",
        VbaModuleKind::Class,
        r#"
Private Sub Class_Terminate()
    Range("Z1").Value = Range("Z1").Value & "T;"
End Sub
Public Sub Ping()
    Range("Z2").Value = "alive"
End Sub
"#,
    );
    let mod_a = make_module(
        "ModA",
        VbaModuleKind::Standard,
        r#"
Private Const SHARED_TAG As Long = 100
Private mProp As Long

Public Property Get PropVal() As Long
    PropVal = mProp
End Property

Public Property Let PropVal(ByVal v As Long)
    mProp = v + 5
End Property

Sub Explode()
    Err.Raise 701, "Explode", "boom"
End Sub
"#,
    );
    let mod_b = make_module(
        "ModB",
        VbaModuleKind::Standard,
        r#"
Private Const SHARED_TAG As Long = 222

Sub TestReviewAll()
    ' Check On Error Resume Next across failing Call does NOT skip next statement
    On Error Resume Next
    ModA.Explode
    Range("A1").Value = "kept-after-call"

    ' Check Resume Next after On Error GoTo across failing Call does NOT skip next statement
    On Error GoTo H1
    ModA.Explode
    Range("A2").Value = "kept-after-goto-resume-next"

    ' Check Standard Property Let does not overwrite Property Get
    ModA.PropVal = 10
    Range("A3").Value = ModA.PropVal

    ' Check Private Const scoping
    Range("A4").Value = SHARED_TAG

    ' Check non-exponential Like pattern finishes cleanly
    Dim big As String
    big = String(40, "a") & "c"
    Range("A5").Value = (big Like "*a*a*a*a*a*a*a*a*a*a*a*b")

    ' Check With + Collection hold reference across Set = Nothing without premature Terminate
    Dim col As New Collection
    Dim o As New ItemObj
    col.Add o
    Set o = Nothing
    Range("A6").Value = Range("Z1").Value
    With New ItemObj
        .Ping
        Range("A7").Value = Range("Z1").Value
    End With
    Exit Sub
H1:
    Resume Next
End Sub

Function CheckWatchDoesNotMutate() As Long
    Dim x As Long
    On Error Resume Next
    x = 5
    x = x + 7
    CheckWatchDoesNotMutate = x
End Function
"#,
    );
    let proj = make_project(vec![box_cls, mod_a, mod_b]);
    let mut host = TestVbaHost::new();
    run_vba_macro(&proj, "TestReviewAll", &[], &mut host).expect("TestReviewAll");
    assert_eq!(
        host.get_cell_value("Sheet1", 0, 0),
        CellValue::Text("kept-after-call".to_string())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 1, 0),
        CellValue::Text("kept-after-goto-resume-next".to_string())
    );
    assert_eq!(host.get_cell_value("Sheet1", 2, 0), CellValue::Number(15.0));
    assert_eq!(
        host.get_cell_value("Sheet1", 3, 0),
        CellValue::Number(222.0)
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 4, 0),
        CellValue::Text("FALSE".to_string())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 5, 0),
        CellValue::Text(String::new())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 6, 0),
        CellValue::Text(String::new())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 0, 25),
        CellValue::Text("T;T;".to_string())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 1, 25),
        CellValue::Text("alive".to_string())
    );

    // Watch error inside On Error Resume Next frame MUST NOT unwind or corrupt paused stack/cells
    let wb = Workbook::new();
    let mut sess = VbaDebugSession::start(
        &proj,
        wb,
        "Sheet1".to_string(),
        "CheckWatchDoesNotMutate",
        Some("ModB"),
        &[],
        &[],
        None,
        true,
    )
    .expect("start debug");
    sess.step_into();
    sess.step_into();
    let snap_before = sess.snapshot();
    assert!(snap_before.paused);
    let watches = sess.eval_watches(&["1 / 0".to_string(), "ModA.PropVal".to_string()]);
    assert!(watches[0].error.is_some());
    assert_eq!(watches[1].value, "0");
    let snap_after_watch = sess.snapshot();
    assert_eq!(snap_before.line, snap_after_watch.line);
    assert_eq!(snap_before.call_stack, snap_after_watch.call_stack);
    let fin = sess.continue_run();
    assert!(fin.finished);
}
