use std::collections::HashMap;

use hms_excel_core::formula::EvalValue;
use hms_excel_core::grid::{CellCoord, CellValue, GridError, Workbook};
use hms_excel_core::vba::debugger::VbaDebugSession;
use hms_excel_core::vba::{
    format_vba_userform_frm, run_vba_macro, run_vba_module_proc_with_meta,
    split_userform_designer_and_code, VbaModuleInfo, VbaModuleKind, VbaProjectInfo,
    VbaUserFormControlKind, VbaUserFormControlSpec, VbaUserFormSpec, VbaWorkbookHost,
};

struct TestVbaHost {
    active: String,
    cells: HashMap<(String, u32, u16), CellValue>,
    logs: Vec<String>,
}

impl TestVbaHost {
    fn new() -> Self {
        Self {
            active: "Sheet1".to_string(),
            cells: HashMap::new(),
            logs: Vec::new(),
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
        let coord = CellCoord::from_a1(&trimmed)?;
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
        Ok(Some(default_val.to_string()))
    }

    fn on_do_events(&mut self) -> Result<(), GridError> {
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
fn task1_vba_date_time_builtins_and_unparen_vars() {
    let proj = make_project(vec![make_module(
        "ModClock",
        VbaModuleKind::Standard,
        r###"
Public Function TestClock() As String
    Dim d As Double, n As Double, t As Double, tm As Double
    d = Date
    n = Now
    t = Time
    tm = Timer
    Dim yrOk As Boolean, tmOk As Boolean, eqOk As Boolean
    yrOk = (Year(d) >= 2025) And (Month(Date()) >= 1) And (Day(n) >= 1)
    tmOk = (tm >= 0) And (tm < 86400)
    eqOk = (Int(n) = d) And (Abs(t - (Time())) < 0.01)
    Dim ds1 As Double, ds2 As Double, ds3 As Long, ds4 As Long
    ds1 = DateSerial(2025, 13, 32)
    ds2 = DateSerial(2025, 0, 0)
    ds3 = Year(DateSerial(29, 1, 1))
    ds4 = Year(DateSerial(30, 1, 1))
    Dim ts1 As Double, ts2 As Double
    ts1 = TimeSerial(25, 70, 0)
    ts2 = TimeSerial(-1, 30, 0)
    Dim dv1 As Double, tv1 As Double, tv2 As Double
    dv1 = DateValue("2025-02-05")
    tv1 = TimeValue("14:30:15")
    tv2 = TimeValue("2:30 PM")
    Dim lit As Double
    lit = #2/5/2025 14:30:15#
    Dim shadowRes As Long
    shadowRes = ShadowDateLocal()
    TestClock = yrOk & "|" & tmOk & "|" & eqOk & "|" & _
        Format$(ds1, "yyyy-mm-dd") & "|" & Format$(ds2, "yyyy-mm-dd") & "|" & _
        ds3 & "|" & ds4 & "|" & _
        Format$(ts1, "yyyy-mm-dd hh:nn:ss") & "|" & (Abs(ts2 - (-0.0208333333333333)) < 1e-9) & "|" & _
        (dv1 = 45693) & "|" & (Abs((dv1 + tv1) - lit) < 1e-9) & "|" & (Abs(tv2 - 0.604166666666667) < 1e-9) & "|" & _
        Weekday(#1/5/2025#, vbSunday) & "," & Weekday(#1/5/2025#, vbMonday) & "|" & _
        WeekdayName(1, False, vbSunday) & "," & WeekdayName(1, True, vbMonday) & "|" & _
        MonthName(2, False) & "," & MonthName(2, True) & "|" & shadowRes
End Function

Private Function ShadowDateLocal() As Long
    Dim date As Long
    date = 77
    ShadowDateLocal = date
End Function
"###,
    )]);
    let mut host = TestVbaHost::new();
    let out = run_vba_macro(&proj, "TestClock", &[], &mut host).expect("TestClock ok");
    assert_eq!(
        out,
        EvalValue::Scalar(CellValue::Text(
            "True|True|True|2026-02-01|2024-11-30|2029|1930|1899-12-31 02:10:00|True|True|True|True|1,7|Sunday,Mon|February,Feb|77"
                .to_string()
        ))
    );
}

#[test]
fn task1_vba_dateadd_datediff_datepart_excel_parity() {
    let proj = make_project(vec![make_module(
        "ModDateCalc",
        VbaModuleKind::Standard,
        r###"
Public Function ProbeDateOps() As String
    Dim s As String
    s = ""
    s = s & Format$(DateAdd("m", 1, #1/31/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("m", -1, #3/31/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("m", 1, #1/31/2024#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("yyyy", 1, #2/29/2024#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("d", 1.9, #1/1/2025#), "yyyy-mm-dd") & ","
    s = s & Format$(DateAdd("d", -1.9, #1/5/2025#), "yyyy-mm-dd") & ","
    s = s & Format$(DateAdd("d", 2.5, #1/1/2025#), "yyyy-mm-dd") & ","
    s = s & Format$(DateAdd("d", 1.5, #1/1/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("q", 2, #1/31/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("ww", 2, #1/1/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("y", 3, #1/1/2025#), "yyyy-mm-dd") & ","
    s = s & Format$(DateAdd("w", 3, #1/1/2025#), "yyyy-mm-dd") & "|"
    s = s & Format$(DateAdd("n", 90, #1/1/2025 10:15:30#), "yyyy-mm-dd hh:nn:ss") & "|"
    s = s & DateDiff("yyyy", #12/31/2024#, #1/1/2025#) & "|"
    s = s & DateDiff("m", #12/31/2024#, #1/1/2025#) & "," & DateDiff("m", #1/31/2025#, #2/1/2025#) & "|"
    s = s & DateDiff("q", #12/31/2024#, #1/1/2025#) & "," & DateDiff("q", #3/31/2025#, #4/1/2025#) & "|"
    s = s & DateDiff("w", #1/1/2025#, #1/8/2025#) & "," & DateDiff("w", #1/1/2025#, #1/7/2025#) & "," & DateDiff("w", #1/8/2025#, #1/1/2025#) & "|"
    s = s & DateDiff("ww", #1/4/2025#, #1/5/2025#, vbSunday) & "," & DateDiff("ww", #1/4/2025#, #1/5/2025#, vbMonday) & "," & DateDiff("ww", #1/5/2025#, #1/4/2025#, vbSunday) & "|"
    s = s & DatePart("q", #4/15/2025#) & "|" & DatePart("y", #3/1/2024#) & "|"
    s = s & DatePart("w", #1/5/2025#, vbSunday) & "," & DatePart("w", #1/5/2025#, vbMonday) & "|"
    s = s & DatePart("ww", #1/1/2025#, vbSunday, vbFirstJan1) & "," & DatePart("ww", #1/1/2025#, vbMonday, vbFirstFourDays) & "," & DatePart("ww", #1/1/2025#, vbMonday, vbFirstFullWeek) & "|"
    s = s & DatePart("ww", #12/31/2024#, vbMonday, vbFirstFourDays) & "," & DatePart("ww", #1/1/2023#, vbMonday, vbFirstFourDays) & "," & DatePart("ww", #12/31/2020#, vbMonday, vbFirstFourDays)
    ProbeDateOps = s
End Function
"###,
    )]);
    let mut host = TestVbaHost::new();
    let out = run_vba_macro(&proj, "ProbeDateOps", &[], &mut host).expect("ProbeDateOps ok");
    assert_eq!(
        out,
        EvalValue::Scalar(CellValue::Text(
            "2025-02-28|2025-02-28|2024-02-29|2025-02-28|2025-01-02,2025-01-04,2025-01-03,2025-01-02|2025-07-31|2025-01-15|2025-01-04,2025-01-04|2025-01-01 11:45:30|1|1,1|1,1|1,0,-1|1,0,-1|2|61|1,7|1,1,53|1,52,53"
                .to_string()
        ))
    );
}

#[test]
fn task1_vba_filter_and_format_and_named_formats() {
    let proj = make_project(vec![make_module(
        "ModFmt",
        VbaModuleKind::Standard,
        r###"
Public Function ProbeFmtFilter() As String
    Dim arr, f1, f2, f3
    arr = Array("Alpha", "beta", "Alphabet", "Gamma")
    f1 = Filter(arr, "alp", True, vbTextCompare)
    f2 = Filter(arr, "alp", False, vbTextCompare)
    f3 = Filter(arr, "alp", True, vbBinaryCompare)
    Dim res As String
    res = LBound(f1) & ":" & UBound(f1) & ":" & Join(f1, ",") & "|"
    res = res & Join(f2, ",") & "|" & UBound(f3) & "|"
    res = res & Format(1234.5, "#,##0.00") & "|"
    res = res & Format(0.256, "0.0%") & "|"
    res = res & Format(1234.567, "Fixed") & "|"
    res = res & Format(1234.567, "Standard") & "|"
    res = res & Format(0.125, "Percent") & "|"
    res = res & Format(1234.5, "General Number") & "|"
    res = res & Format$(#2/5/2025 14:05:09#, "yyyy-mm-dd hh:nn:ss AM/PM") & "|"
    res = res & Format(#2/5/2025 14:05:09#, "yyyy-mm-dd h:m:s") & "|"
    res = res & Format(#2/5/2025#, "mmmm mmm dddd ddd") & "|"
    res = res & Format("Abc", ">") & "|" & Format$("Abc", "<")
    ProbeFmtFilter = res
End Function
"###,
    )]);
    let mut host = TestVbaHost::new();
    let out = run_vba_macro(&proj, "ProbeFmtFilter", &[], &mut host).expect("ProbeFmtFilter ok");
    assert_eq!(
        out,
        EvalValue::Scalar(CellValue::Text(
            "0:1:Alpha,Alphabet|beta,Gamma|-1|1,234.50|25.6%|1234.57|1,234.57|12.50%|1234.5|2025-02-05 02:05:09 PM|2025-02-05 14:5:9|February Feb Wednesday Wed|ABC|abc"
                .to_string()
        ))
    );
}

#[test]
fn task1_nested_control_flow_and_debugger_parity() {
    let proj = make_project(vec![
        make_module(
            "CounterBox",
            VbaModuleKind::Class,
            r###"
Private mVal As Long
Public Property Get Val() As Long
    If mVal < 0 Then
        Val = 0
        Exit Property
    End If
    Val = mVal
End Property
Public Property Let Val(ByVal v As Long)
    If v < 0 Then
        mVal = -1
        Exit Property
    End If
    mVal = v
End Property
"###,
        ),
        make_module(
            "ModFlow",
            VbaModuleKind::Standard,
            r###"
Public Function ComplexFlow() As String
    Dim box As New CounterBox
    box.Val = -5
    Dim a As Long
    a = box.Val
    Dim i As Long, total As Long
    i = 0
    Do Until i >= 10
        i = i + 1
        Dim j As Long
        For j = 1 To 3
            With box
                .Val = j
                total = total + .Val
            End With
            If i = 2 And j = 2 Then
                Exit Do
            End If
        Next j
    Loop
    Dim postRuns As Long
    Do
        postRuns = postRuns + 1
    Loop Until postRuns >= 1
    Dim d As Long, r As Long
    d = 0
RetryDiv:
    On Error GoTo FixZero
    r = 24 / d
    On Error GoTo 0
    Dim res As String
    res = a & "|" & total & "|" & postRuns & "|" & r & "|" & Format$(DateAdd("d", 5, #2/1/2025#), "yyyy-mm-dd")
    Range("B1").Value = res
    ComplexFlow = res
    Exit Function
FixZero:
    d = 3
    Resume RetryDiv
End Function
"###,
        ),
    ]);
    let mut host = TestVbaHost::new();
    let direct = run_vba_macro(&proj, "ComplexFlow", &[], &mut host).expect("ComplexFlow ok");
    let expected = EvalValue::Scalar(CellValue::Text("0|9|1|8|2025-02-06".to_string()));
    assert_eq!(direct, expected);

    // Same program stepped through VbaDebugSession bytecode VM + Watch/Immediate checks
    let wb = Workbook::new();
    let mut dbg = VbaDebugSession::start(
        &proj,
        wb,
        "Sheet1".to_string(),
        "ComplexFlow",
        None,
        &[],
        &[],
        None,
        true,
    )
    .expect("dbg start");
    let watches = dbg.eval_watches(&[
        "Format$(DateAdd(\"d\", 5, #2/1/2025#), \"yyyy-mm-dd\")".to_string(),
        "Date".to_string(),
    ]);
    assert_eq!(watches[0].error, None);
    assert_eq!(watches[0].value, "\"2025-02-06\"");
    assert_eq!(watches[1].error, None);

    let mut steps = 0usize;
    let mut snap = dbg.snapshot();
    while !snap.finished && steps < 5000 {
        snap = dbg.step_into();
        steps += 1;
    }
    assert!(snap.finished, "debugger should finish cleanly");
    assert_eq!(snap.error, None, "debugger finished without error");
    assert_eq!(snap.changed_cells, 1);
    let edits = dbg.host.pending_edits_by_sheet();
    assert_eq!(edits[0].1[0].1, "0|9|1|8|2025-02-06");
}

#[test]
fn task2_dynamic_userform_controls_add_remove_count_item_foreach_and_geometry() {
    let mut form_mod = make_module(
        "FrmDyn",
        VbaModuleKind::UserForm,
        r###"
Private Sub UserForm_Initialize()
    Dim initCnt As Long
    initCnt = Me.Controls.Count
    Range("A1").Value = initCnt & "|" & Me.Controls(0).Name & "|" & Me.Controls.Item("lblTitle").ProgID
    Dim txt As Object
    Set txt = Me.Controls.Add("Forms.TextBox.1", "txtDyn", True)
    txt.Text = "Alpha"
    txt.Left = 24
    txt.Top = 48
    txt.Width = 180
    txt.Height = 26

    Me.Controls.Add "Forms.ComboBox.1", "cboDyn", True
    Me.Controls("cboDyn").AddItem "One"
    Me.Controls("cboDyn").AddItem "Two"
    Me.Controls("cboDyn").Value = "Two"

    Dim names As String
    Dim ctl As Object
    For Each ctl In Me.Controls
        If names <> "" Then names = names & ","
        names = names & ctl.Name & ":" & ctl.ProgID
    Next ctl
    Range("A2").Value = Me.Controls.Count & "|" & names

    Me.Controls.Remove "lblTitle"
    Range("A3").Value = Me.Controls.Count
End Sub

Private Sub UserForm_Activate()
    Range("A4").Value = Me.Controls.Count & "|" & Me.Controls("txtDyn").Text & "|" & Me.Controls("txtDyn").Left & "|" & Me.Controls("cboDyn").ListCount
End Sub
"###,
    );
    form_mod.userform_spec = Some(VbaUserFormSpec {
        name: "FrmDyn".to_string(),
        caption: "Dynamic Form".to_string(),
        width: 360,
        height: 240,
        controls: vec![VbaUserFormControlSpec {
            name: "lblTitle".to_string(),
            kind: VbaUserFormControlKind::Label,
            caption: "Title".to_string(),
            left: 10,
            top: 10,
            width: 120,
            height: 20,
            ..Default::default()
        }],
    });
    let proj = make_project(vec![form_mod]);
    let mut host = TestVbaHost::new();

    let out1 = run_vba_module_proc_with_meta(
        &proj,
        "FrmDyn",
        "UserForm_Initialize",
        &[],
        None,
        None,
        None,
        None,
        &mut host,
    )
    .expect("UserForm_Initialize ok");

    assert_eq!(
        host.get_cell_value("Sheet1", 0, 0),
        CellValue::Text("1|lblTitle|Forms.Label.1".to_string())
    );
    assert_eq!(
        host.get_cell_value("Sheet1", 1, 0),
        CellValue::Text(
            "3|lblTitle:Forms.Label.1,txtDyn:Forms.TextBox.1,cboDyn:Forms.ComboBox.1".to_string()
        )
    );
    assert_eq!(host.get_cell_value("Sheet1", 2, 0), CellValue::Number(2.0));
    assert!(
        out1.form_control_meta
            .get("lbltitle")
            .is_some_and(|m| m.removed),
        "removed control must emit removed=true meta"
    );
    let txt_meta = out1.form_control_meta.get("txtdyn").expect("txtdyn meta");
    assert_eq!(txt_meta.name, "txtDyn");
    assert_eq!(txt_meta.kind, "TextBox");
    assert_eq!(
        (txt_meta.left, txt_meta.top, txt_meta.width, txt_meta.height),
        (24, 48, 180, 26)
    );
    assert!(!txt_meta.removed);
    let cbo_meta = out1.form_control_meta.get("cbodyn").expect("cbodyn meta");
    assert_eq!(cbo_meta.items, vec!["One".to_string(), "Two".to_string()]);

    let _out2 = run_vba_module_proc_with_meta(
        &proj,
        "FrmDyn",
        "UserForm_Activate",
        &[],
        None,
        None,
        Some(&out1.form_controls),
        Some(&out1.form_control_meta),
        &mut host,
    )
    .expect("UserForm_Activate ok");
    assert_eq!(
        host.get_cell_value("Sheet1", 3, 0),
        CellValue::Text("2|Alpha|24|2".to_string())
    );
}

#[test]
fn task3_frm_formatter_twips_roundtrip_and_xlsm_preservation() {
    let spec = VbaUserFormSpec {
        name: "FrmOrder".to_string(),
        caption: "Order Entry".to_string(),
        width: 360,
        height: 240,
        controls: vec![
            VbaUserFormControlSpec {
                name: "fraMain".to_string(),
                kind: VbaUserFormControlKind::Frame,
                caption: "Customer".to_string(),
                left: 10,
                top: 10,
                width: 200,
                height: 110,
                ..Default::default()
            },
            VbaUserFormControlSpec {
                name: "txtName".to_string(),
                kind: VbaUserFormControlKind::TextBox,
                value: "Ada".to_string(),
                left: 12,
                top: 24,
                width: 140,
                height: 22,
                parent: Some("fraMain".to_string()),
                ..Default::default()
            },
            VbaUserFormControlSpec {
                name: "cboTier".to_string(),
                kind: VbaUserFormControlKind::ComboBox,
                value: "Gold".to_string(),
                left: 10,
                top: 130,
                width: 120,
                height: 24,
                items: vec![
                    "Silver".to_string(),
                    "Gold".to_string(),
                    "Platinum".to_string(),
                ],
                ..Default::default()
            },
            VbaUserFormControlSpec {
                name: "btnOk".to_string(),
                kind: VbaUserFormControlKind::CommandButton,
                caption: "Submit".to_string(),
                left: 240,
                top: 190,
                width: 96,
                height: 28,
                ..Default::default()
            },
        ],
    };
    let code_body = "Private Sub btnOk_Click()\n    MsgBox txtName.Value\nEnd Sub\n";
    let frm_text = format_vba_userform_frm(&spec, code_body);
    assert!(frm_text.contains("ClientWidth     =   5400"));
    assert!(frm_text.contains("ClientHeight    =   3600"));
    assert!(frm_text.contains("Begin MSForms.Frame fraMain"));

    let (parsed_opt, parsed_code) = split_userform_designer_and_code("FrmOrder", &frm_text);
    let parsed = parsed_opt.expect("roundtripped frm must parse cleanly");
    assert_eq!(parsed.caption, "Order Entry");
    assert_eq!((parsed.width, parsed.height), (360, 240));
    assert_eq!(parsed.controls.len(), 4);
    let txt = parsed
        .controls
        .iter()
        .find(|c| c.name == "txtName")
        .unwrap();
    assert_eq!(
        (txt.left, txt.top, txt.width, txt.height),
        (12, 24, 140, 22)
    );
    assert_eq!(txt.parent.as_deref(), Some("fraMain"));
    assert_eq!(txt.value, "Ada");
    let cbo = parsed
        .controls
        .iter()
        .find(|c| c.name == "cboTier")
        .unwrap();
    assert_eq!(cbo.items, vec!["Silver", "Gold", "Platinum"]);
    assert!(parsed_code.contains("Private Sub btnOk_Click()"));

    let mut wb = Workbook::new();
    wb.set_vba_userform_spec("FrmOrder", spec.clone()).unwrap();
    wb.set_vba_source_module("FrmOrder", VbaModuleKind::UserForm, code_body)
        .unwrap();
    let exported = wb.format_vba_userform_source("FrmOrder").unwrap();
    let (re_spec, re_code) = split_userform_designer_and_code("FrmOrder", &exported);
    assert_eq!(re_spec.unwrap().controls.len(), 4);
    assert!(re_code.contains("MsgBox txtName.Value"));
}

#[test]
fn review_fixes_date_edge_cases_frm_apostrophe_and_controls_guards() {
    // 1. DateAdd crossing 1899-12-30 negative->positive, midnight carry parity, boundary years, Format("hello", "mytext@")
    let proj = make_project(vec![make_module(
        "ModReview13B",
        VbaModuleKind::Standard,
        r###"
Public Function CheckReviewDateEdges() As String
    Dim negCross As Double, monCross As Double
    negCross = DateAdd("d", 2, #12/29/1899 06:00:00#)
    monCross = DateAdd("m", 2, #12/1/1899 06:00:00#)
    Dim roll As Double
    roll = 45658.999999
    Dim rollFmt As String, rollPart As Long
    rollFmt = Format$(roll, "yyyy-mm-dd hh:nn:ss")
    rollPart = DatePart("d", roll)
    Dim strFmt As String
    strFmt = Format$("hello", "mytext@")
    Dim wJan1 As Long, wDec9999 As Long
    wJan1 = DatePart("ww", #1/1/0001#, vbMonday, vbFirstFourDays)
    wDec9999 = DatePart("ww", #12/31/9999#, vbMonday, vbFirstFourDays)
    CheckReviewDateEdges = Format$(negCross, "yyyy-mm-dd hh:nn:ss") & "|" & _
        Format$(monCross, "yyyy-mm-dd hh:nn:ss") & "|" & _
        rollFmt & ":" & rollPart & "|" & strFmt & "|" & (wJan1 >= 1) & "|" & (wDec9999 >= 1)
End Function

Public Sub TryBlockedControl()
    Dim f As Object
End Sub
"###,
    )]);
    let mut host = TestVbaHost::new();
    let out = run_vba_macro(&proj, "CheckReviewDateEdges", &[], &mut host)
        .expect("CheckReviewDateEdges ok");
    assert_eq!(
        out,
        EvalValue::Scalar(CellValue::Text(
            "1899-12-31 06:00:00|1900-02-01 06:00:00|2025-01-02 00:00:00:2|mytexth ello|True|True"
                .replace("h ello", "hello")
        ))
    );

    // 2. .frm apostrophe preservation (both literal ' and sanitized " -> ')
    let spec_apos = VbaUserFormSpec {
        name: "FrmApos".to_string(),
        caption: "User's \"Form\"".to_string(),
        width: 320,
        height: 200,
        controls: vec![VbaUserFormControlSpec {
            name: "lblApos".to_string(),
            kind: VbaUserFormControlKind::Label,
            caption: "Customer's Note".to_string(),
            left: 12,
            top: 12,
            width: 140,
            height: 22,
            ..Default::default()
        }],
    };
    let frm = format_vba_userform_frm(&spec_apos, "");
    let (parsed_opt, _) = split_userform_designer_and_code("FrmApos", &frm);
    let parsed = parsed_opt.expect("parsed apos frm");
    assert_eq!(parsed.caption, "User's 'Form'");
    assert_eq!(parsed.controls[0].caption, "Customer's Note");

    // 3. Controls.Add blocked ProgID rejection
    let mut frm_sec = make_module(
        "FrmSec",
        VbaModuleKind::UserForm,
        r###"
Private Sub UserForm_Initialize()
    Me.Controls.Add "WScript.Shell", "badCtrl"
End Sub
"###,
    );
    frm_sec.userform_spec = Some(spec_apos);
    let sec_proj = make_project(vec![frm_sec]);
    let err = run_vba_module_proc_with_meta(
        &sec_proj,
        "FrmSec",
        "UserForm_Initialize",
        &[],
        None,
        None,
        None,
        None,
        &mut host,
    )
    .expect_err("blocked ProgID must fail");
    assert!(matches!(err, GridError::VbaSecurityError(_)));
}
