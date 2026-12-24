use std::collections::HashMap;
use std::fs;
use std::path::PathBuf;
use std::sync::{Arc, Mutex};
use std::time::{SystemTime, UNIX_EPOCH};

use hms_excel_core::commands::{CommandHistory, RunVbaMacroCommand};
use hms_excel_core::formula::EvalValue;
use hms_excel_core::grid::{CellValue, GridError, Workbook};
use hms_excel_core::vba::{
    VbaExternalComFn, VbaExternalComRequest, VbaExternalComResult, VbaModuleKind,
};

fn unique_tmp_dir(tag: &str) -> PathBuf {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .expect("clock")
        .as_nanos();
    let dir = std::env::temp_dir().join(format!("hms_14b_{tag}_{}_{}", std::process::id(), nanos));
    fs::create_dir_all(&dir).expect("create temp dir");
    dir
}

#[test]
fn phase14b_vbscript_regexp_full_parity() {
    let mut wb = Workbook::new();
    let code = r#"
Function TestRegExpDefaults() As String
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    TestRegExpDefaults = rx.Pattern & "|" & CStr(rx.Global) & "|" & CStr(rx.IgnoreCase) & "|" & CStr(rx.MultiLine)
End Function

Sub RunRegExpSuite()
    Dim rx As New VBScript.RegExp
    rx.Pattern = "([A-Za-z]+)-(\d+)(?:-(OPT))?"
    rx.Global = True
    rx.IgnoreCase = True

    Range("A1").Value = rx.Test("item-42 and ITEM-99-OPT")

    Dim mc As Object
    Set mc = rx.Execute("A😀B alpha-10 beta-20-opt")
    Range("A2").Value = mc.Count
    Range("A3").Value = mc(0).Value
    Range("A4").Value = mc(0).FirstIndex
    Range("A5").Value = mc(0).Length
    Range("A6").Value = mc.Item(1).SubMatches(0)
    Range("A7").Value = mc.Item(1).SubMatches(1) & "|" & TypeName(mc.Item(1).SubMatches(1))
    Range("A8").Value = mc.Item(1).SubMatches.Count
    Range("A9").Value = IsEmpty(mc(0).SubMatches(2))

    Dim collected As String
    Dim m As Object
    For Each m In mc
        If collected <> "" Then collected = collected & ";"
        collected = collected & m & "@" & m.FirstIndex
    Next
    Range("A10").Value = collected

    Dim gJoined As String
    Dim g As Variant
    For Each g In mc(1).SubMatches
        gJoined = gJoined & "[" & CStr(g) & "]"
    Next
    Range("A11").Value = gJoined

    Range("A12").Value = rx.Replace("foo alpha-10 bar beta-20 end", "$1:$2($&)")

    rx.Global = False
    rx.Pattern = "(\d+)"
    Range("A13").Value = rx.Replace("x=12 y=34", "<$+|$$|$`|$'>")

    Dim ml As Object
    Set ml = CreateObject("VBScript.RegExp")
    ml.Pattern = "^second$"
    ml.MultiLine = True
    Range("A14").Value = ml.Test("first" & vbCrLf & "second" & vbCrLf & "third")
    ml.MultiLine = False
    Range("A15").Value = ml.Test("first" & vbCrLf & "second" & vbCrLf & "third")
End Sub
"#;
    wb.set_vba_source_module("Module1", VbaModuleKind::Standard, code)
        .unwrap();

    // RegExp must run without enabling trusted_external_com.
    let def_res = wb.eval_vba_function("TestRegExpDefaults", &[]).unwrap();
    assert_eq!(
        def_res,
        EvalValue::Scalar(CellValue::Text("|False|False|False".to_string()))
    );

    let mut hist = CommandHistory::new();
    let cmd = RunVbaMacroCommand::new("RunRegExpSuite", vec![], Some("Sheet1".into()));
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("alpha-10".to_string())
    );
    // "A😀B " is 1 + 2 (UTF-16 surrogate pair) + 1 + 1 = 5 code units!
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(5.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(8.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Text("beta".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Text("20|String".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Text("alpha-10@5;beta-20-opt@14".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 0).unwrap(),
        CellValue::Text("[beta][20][opt]".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 11, 0).unwrap(),
        CellValue::Text("foo alpha:10(alpha-10) bar beta:20(beta-20) end".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Text("x=<12|$|x=| y=34> y=34".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 0).unwrap(),
        CellValue::Bool(false)
    );
}

#[test]
fn phase14b_udt_value_copy_nested_arrays_byval_byref() {
    let mut wb = Workbook::new();
    let mod1 = r#"
Public Type Point2D
    X As Double
    Y As Double
    Tags(1 To 2) As String
End Type

Private Type Segment
    StartPt As Point2D
    EndPt As Point2D
    Label As String
End Type

Sub MutateByVal(ByVal p As Point2D)
    p.X = 999
End Sub

Sub MutateByRef(ByRef p As Point2D)
    p.Y = p.Y + 50
End Sub

Function MakePoint(x As Double, y As Double) As Point2D
    MakePoint.X = x
    MakePoint.Y = y
    MakePoint.Tags(1) = "Made"
End Function

Sub RunUdtTests()
    Dim a As Point2D, b As Point2D
    a.X = 10
    a.Y = 20
    a.Tags(1) = "Origin"
    b = a
    b.X = 77
    b.Tags(1) = "Copy"
    Range("B1").Value = a.X & "|" & b.X & "|" & a.Tags(1) & "|" & b.Tags(1)

    Dim seg As Segment, seg2 As Segment
    seg.StartPt.X = 1.5
    seg.EndPt.X = 9.5
    seg.Label = "S1"
    seg2 = seg
    seg2.StartPt.X = -4.5
    Range("B2").Value = seg.StartPt.X & "|" & seg2.StartPt.X & "|" & seg.Label

    MutateByVal a
    Range("B3").Value = a.X
    MutateByRef a
    Range("B4").Value = a.Y

    Dim pts(1 To 2) As Point2D
    pts(2).X = 42.5
    pts(2).Tags(2) = "Hi"
    Range("B5").Value = pts(2).X & "|" & pts(2).Tags(2)

    Dim c As Point2D
    c = MakePoint(3, 4)
    Range("B6").Value = c.X & "|" & c.Y & "|" & c.Tags(1)

    With c
        .X = 11
        .Y = 22
    End With
    Range("B7").Value = c.X & "|" & c.Y & "|" & TypeName(c) & "|" & VarType(c)
End Sub
"#;
    wb.set_vba_source_module("Module1", VbaModuleKind::Standard, mod1)
        .unwrap();
    let mut hist = CommandHistory::new();
    let cmd = RunVbaMacroCommand::new("RunUdtTests", vec![], Some("Sheet1".into()));
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("10|77|Origin|Copy".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Text("1.5|-4.5|S1".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Number(70.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Text("42.5|Hi".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 1).unwrap(),
        CellValue::Text("3|4|Made".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 1).unwrap(),
        CellValue::Text("11|22|Point2D|36".to_string())
    );
}

#[test]
fn phase14b_gosub_return_and_extended_builtins() {
    let mut wb = Workbook::new();
    let code = r#"
Sub RunGoSubAndBuiltins()
    Dim acc As Long
    Dim i As Long
    For i = 1 To 3
        GoSub AddDouble
    Next i
    Range("C1").Value = acc

    Dim errHit As Boolean
    On Error GoTo CaughtReturn
    Return
    Exit Sub

CaughtReturn:
    errHit = (InStr(1, Err.Description, "Return without GoSub", 1) > 0)
    Err.Clear
    On Error GoTo 0
    Range("C2").Value = errHit

    Range("C3").Value = Hex(255) & "|" & Hex$(16.6) & "|" & Oct(64) & "|" & Oct$(8)
    Range("C4").Value = StrComp("Alpha", "alpha", 0) & "|" & StrComp("Alpha", "alpha", 1)
    Range("C5").Value = QBColor(4) & "|" & QBColor(12) & "|" & QBColor(9)
    Range("C6").Value = Partition(20, 0, 99, 5) & "|" & Partition(100, 0, 99, 10) & "|" & Partition(-1, 0, 99, 10)
    Range("C7").Value = Fix(-3.9)

    Dim t As Double
    t = Timer
    Range("C8").Value = (t >= 0# And t < 86400#)

    Dim r1 As Double, r2 As Double, rRepeat As Double
    Dim seq1 As Double
    seq1 = Rnd(-12)
    r1 = Rnd()
    rRepeat = Rnd(0)
    Call Rnd(-12)
    r2 = Rnd
    Range("C9").Value = (r1 = r2) And (r1 = rRepeat) And (seq1 >= 0# And seq1 < 1#)
    Randomize 42
    Range("C10").Value = (Rnd >= 0# And Rnd < 1#)
    Exit Sub

AddDouble:
    acc = acc + i * 2
    GoSub BumpOne
    Return

BumpOne:
    acc = acc + 1
    Return
End Sub
"#;
    wb.set_vba_source_module("Module1", VbaModuleKind::Standard, code)
        .unwrap();
    let mut hist = CommandHistory::new();
    let cmd = RunVbaMacroCommand::new("RunGoSubAndBuiltins", vec![], Some("Sheet1".into()));
    hist.execute(Box::new(cmd), &mut wb).unwrap();

    // (1*2+1) + (2*2+1) + (3*2+1) = 3 + 5 + 7 = 15
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(15.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 2).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 2).unwrap(),
        CellValue::Text("FF|11|100|10".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Text("-1|0".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 2).unwrap(),
        CellValue::Text("128|255|16711680".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 2).unwrap(),
        CellValue::Text(" 20: 24|100:   |   : -1".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 2).unwrap(),
        CellValue::Number(-3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 2).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 2).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 2).unwrap(),
        CellValue::Bool(true)
    );
}

#[test]
fn phase14b_sandbox_gates_and_bounded_fso_plus_external_com() {
    let tmp = unique_tmp_dir("fso");
    let outside_dir = unique_tmp_dir("outside");
    let outside_file = outside_dir.join("secret.txt");
    fs::write(&outside_file, "top-secret").unwrap();

    let mut wb = Workbook::new();
    let code = r#"
Function TryFsoUdf() As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    TryFsoUdf = True
End Function

Sub RunFsoBlockedDefault()
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
End Sub

Sub RunArbitraryComBlockedDefault()
    Dim app As Object
    Set app = CreateObject("Word.Application")
End Sub

Sub RunBoundedFso(rootDir As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim subDir As String
    subDir = fso.BuildPath(rootDir, "sub")
    Call fso.CreateFolder(subDir)
    Dim filePath As String
    filePath = fso.BuildPath(subDir, "note.log")
    Dim ts As Object
    Set ts = fso.CreateTextFile(filePath, True)
    ts.WriteLine "Line1"
    ts.Write "Line"
    ts.WriteLine "2"
    ts.WriteBlankLines 1
    ts.Close

    Range("D1").Value = fso.FolderExists(subDir) & "|" & fso.FileExists(filePath)
    Range("D2").Value = fso.GetFileName(filePath) & "|" & fso.GetBaseName(filePath) & "|" & fso.GetExtensionName(filePath)

    Dim rs As Object
    Set rs = fso.OpenTextFile(filePath, 1)
    Dim l1 As String, l2 As String
    l1 = rs.ReadLine
    l2 = rs.ReadLine
    Range("D3").Value = l1 & "|" & l2 & "|" & rs.AtEndOfStream
    rs.Close

    Dim ap As Object
    Set ap = fso.OpenTextFile(filePath, 8)
    ap.WriteLine "Line3"
    ap.Close
    Dim r2 As Object
    Set r2 = fso.OpenTextFile(filePath, 1)
    Range("D4").Value = r2.ReadAll
    r2.Close

    Call fso.DeleteFile(filePath)
    Range("D5").Value = fso.FileExists(filePath)
End Sub

Sub TryEscapeFso(badPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Range("D6").Value = fso.FileExists(badPath)
End Sub

Sub RunTrustedCom()
    Dim calc As Object
    Set calc = CreateObject("Custom.Calc")
    calc.Seed = 100
    Range("D7").Value = calc.Seed & "|" & calc.Add(7, 8)
    Dim child As Object
    Set child = calc.Child
    Range("D8").Value = child.Tag
End Sub
"#;
    wb.set_vba_source_module("Module1", VbaModuleKind::Standard, code)
        .unwrap();

    // 1. Default sandbox rejects FSO in UDF, CreateObject, and arbitrary COM ProgIDs
    assert!(matches!(
        wb.eval_vba_function("TryFsoUdf", &[]),
        Err(GridError::VbaSecurityError(_))
    ));
    let mut hist = CommandHistory::new();
    let err1 = hist.execute(
        Box::new(RunVbaMacroCommand::new(
            "RunFsoBlockedDefault",
            vec![],
            Some("Sheet1".into()),
        )),
        &mut wb,
    );
    assert!(matches!(err1, Err(GridError::VbaSecurityError(_))));
    let err2 = hist.execute(
        Box::new(RunVbaMacroCommand::new(
            "RunArbitraryComBlockedDefault",
            vec![],
            Some("Sheet1".into()),
        )),
        &mut wb,
    );
    assert!(matches!(err2, Err(GridError::VbaSecurityError(_))));

    // 2. Trusted bounded FSO succeeds strictly inside allowed root
    let ok_cmd = RunVbaMacroCommand::new(
        "RunBoundedFso",
        vec![Some(EvalValue::Scalar(CellValue::Text(
            tmp.to_string_lossy().into_owned(),
        )))],
        Some("Sheet1".into()),
    )
    .with_trusted_external_com(true)
    .with_fso_allowed_roots(vec![tmp.clone()]);
    hist.execute(Box::new(ok_cmd), &mut wb).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("True|True".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 3).unwrap(),
        CellValue::Text("note.log|note|log".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 3).unwrap(),
        CellValue::Text("Line1|Line2|False".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 3).unwrap(),
        CellValue::Text("Line1\r\nLine2\r\n\r\nLine3\r\n".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 3).unwrap(),
        CellValue::Bool(false)
    );

    // 3. Path traversal and outside absolute paths are denied even when trusted
    for bad in [
        outside_file.to_string_lossy().into_owned(),
        "..\\outside.txt".to_string(),
    ] {
        let esc_cmd = RunVbaMacroCommand::new(
            "TryEscapeFso",
            vec![Some(EvalValue::Scalar(CellValue::Text(bad)))],
            Some("Sheet1".into()),
        )
        .with_trusted_external_com(true)
        .with_fso_allowed_roots(vec![tmp.clone()]);
        let err = hist.execute(Box::new(esc_cmd), &mut wb);
        assert!(matches!(err, Err(GridError::VbaSecurityError(_))));
    }

    // 4. Opt-in external COM callback handler
    let state: Arc<Mutex<HashMap<String, f64>>> = Arc::new(Mutex::new(HashMap::new()));
    let st_cb = state.clone();
    let com_fn = VbaExternalComFn(Arc::new(move |req: VbaExternalComRequest| match req {
        VbaExternalComRequest::Create { prog_id } => {
            assert_eq!(prog_id, "Custom.Calc");
            Ok(VbaExternalComResult::ObjectHandle(1))
        }
        VbaExternalComRequest::Set {
            handle,
            member,
            val,
            ..
        } => {
            assert_eq!(handle, 1);
            if let EvalValue::Scalar(CellValue::Number(n)) = val {
                st_cb.lock().unwrap().insert(member.to_ascii_lowercase(), n);
            }
            Ok(VbaExternalComResult::Value(EvalValue::Scalar(
                CellValue::Empty,
            )))
        }
        VbaExternalComRequest::Get { handle, member, .. } => {
            if handle == 1 && member.eq_ignore_ascii_case("Seed") {
                let n = *st_cb.lock().unwrap().get("seed").unwrap_or(&0.0);
                Ok(VbaExternalComResult::Value(EvalValue::Scalar(
                    CellValue::Number(n),
                )))
            } else if handle == 1 && member.eq_ignore_ascii_case("Child") {
                Ok(VbaExternalComResult::ObjectHandle(2))
            } else if handle == 2 && member.eq_ignore_ascii_case("Tag") {
                Ok(VbaExternalComResult::Value(EvalValue::Scalar(
                    CellValue::Text("NestedCOM".to_string()),
                )))
            } else {
                Err(hms_excel_core::grid::GridError::VbaError(
                    "unknown com prop".into(),
                ))
            }
        }
        VbaExternalComRequest::Call {
            handle,
            member,
            args,
        } => {
            if handle == 1 && member.eq_ignore_ascii_case("Add") {
                let mut sum = 0.0;
                for a in args {
                    if let EvalValue::Scalar(CellValue::Number(n)) = a {
                        sum += n;
                    }
                }
                Ok(VbaExternalComResult::Value(EvalValue::Scalar(
                    CellValue::Number(sum),
                )))
            } else {
                Err(hms_excel_core::grid::GridError::VbaError(
                    "unknown com method".into(),
                ))
            }
        }
    }));
    let com_cmd = RunVbaMacroCommand::new("RunTrustedCom", vec![], Some("Sheet1".into()))
        .with_trusted_external_com(true)
        .with_external_com_cb(Some(com_fn));
    hist.execute(Box::new(com_cmd), &mut wb).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 3).unwrap(),
        CellValue::Text("100|15".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 3).unwrap(),
        CellValue::Text("NestedCOM".to_string())
    );

    let _ = fs::remove_dir_all(&tmp);
    let _ = fs::remove_dir_all(&outside_dir);
}

#[test]
fn phase14b_review_regression_guards() {
    use std::sync::atomic::{AtomicBool, Ordering};

    // 1. MultiLine RegExp ^/$ on vbCrLf, TypeName/VarType on IRegExp2/IMatch2, Hex/Oct(Null), Partition overflow, UDT With sync
    let mut wb = Workbook::new();
    let code = r#"
Type Point2D
    X As Long
    Y As Long
End Type

Type Segment2D
    StartPt As Point2D
    EndPt As Point2D
    Tags(1 To 2) As Long
End Type

Function TestCrLfEndAnchor() As String
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "$"
    rx.Global = True
    rx.MultiLine = True
    Dim mc As Object
    Set mc = rx.Execute("a" & vbCrLf & "b")
    TestCrLfEndAnchor = CStr(mc.Count) & "|" & Replace(rx.Replace("a" & vbCrLf & "b", "X"), vbCrLf, "<CRLF>")
End Function

Function TestCrLfStartAnchor() As String
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "^"
    rx.Global = True
    rx.MultiLine = True
    Dim mc As Object
    Set mc = rx.Execute("a" & vbCrLf & "b")
    TestCrLfStartAnchor = CStr(mc.Count) & "|" & Replace(rx.Replace("a" & vbCrLf & "b", "X"), vbCrLf, "<CRLF>")
End Function

Function TestRegExpMatchTypes() As String
    Dim rx As Object, mc As Object, m As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "(\d+)"
    Set mc = rx.Execute("v=42")
    Set m = mc(0)
    TestRegExpMatchTypes = TypeName(rx) & ":" & CStr(VarType(rx)) & "|" & TypeName(m) & ":" & CStr(VarType(m))
End Function

Function TestNullHexOct() As String
    TestNullHexOct = CStr(IsNull(Hex(Null))) & "|" & CStr(IsNull(Oct(Null)))
End Function

Function TestHexDollarNullErr() As String
    TestHexDollarNullErr = Hex$(Null)
End Function

Function TestOctDollarNullErr() As String
    TestOctDollarNullErr = Oct$(Null)
End Function

Function TestPartitionOverflow() As String
    TestPartitionOverflow = Partition(1, 0, 9223372036854775807, 10)
End Function

Function TestUdtWithArrayAndNested() As String
    Dim pts(1 To 3) As Point2D
    With pts(2)
        .X = 99
        .Y = 77
        Dim insidePt As Long
        insidePt = .X
    End With

    Dim seg As Segment2D
    With seg
        .StartPt.X = 5
        .Tags(2) = 88
        With .StartPt
            .Y = 6
        End With
        Dim insideSeg As String
        insideSeg = CStr(.StartPt.X) & "," & CStr(.StartPt.Y) & "," & CStr(.Tags(2))
    End With

    TestUdtWithArrayAndNested = CStr(pts(2).X) & "," & CStr(pts(2).Y) & ";" & CStr(insidePt) & "|" & CStr(seg.StartPt.X) & "," & CStr(seg.StartPt.Y) & "," & CStr(seg.Tags(2)) & ";" & insideSeg
End Function

Function TestAssignScalarToUdtErr() As Long
    Dim p As Point2D
    p = 123
    TestAssignScalarToUdtErr = p.X
End Function

Function TestAssignMismatchedUdtErr() As Long
    Dim p As Point2D
    Dim s As Segment2D
    p = s
    TestAssignMismatchedUdtErr = p.X
End Function
"#;
    wb.set_vba_source_module("Module1", VbaModuleKind::Standard, code)
        .unwrap();

    assert_eq!(
        wb.eval_vba_function("TestCrLfEndAnchor", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Text("2|aX<CRLF>bX".into()))
    );
    assert_eq!(
        wb.eval_vba_function("TestCrLfStartAnchor", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Text("2|Xa<CRLF>Xb".into()))
    );
    assert_eq!(
        wb.eval_vba_function("TestRegExpMatchTypes", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Text("IRegExp2:9|IMatch2:9".into()))
    );
    assert_eq!(
        wb.eval_vba_function("TestNullHexOct", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Text("True|True".into()))
    );
    assert!(matches!(
        wb.eval_vba_function("TestHexDollarNullErr", &[]),
        Err(GridError::VbaError(_))
    ));
    assert!(matches!(
        wb.eval_vba_function("TestOctDollarNullErr", &[]),
        Err(GridError::VbaError(_))
    ));
    assert!(matches!(
        wb.eval_vba_function("TestPartitionOverflow", &[]),
        Err(GridError::VbaError(_))
    ));
    assert_eq!(
        wb.eval_vba_function("TestUdtWithArrayAndNested", &[])
            .unwrap(),
        EvalValue::Scalar(CellValue::Text("99,77;99|5,6,88;5,6,88".into()))
    );
    assert!(matches!(
        wb.eval_vba_function("TestAssignScalarToUdtErr", &[]),
        Err(GridError::VbaError(_))
    ));
    assert!(matches!(
        wb.eval_vba_function("TestAssignMismatchedUdtErr", &[]),
        Err(GridError::VbaError(_))
    ));

    // 2. Inverted / oversized UDT fixed-array bounds fail cleanly without panic.
    let mut wb_inv = Workbook::new();
    wb_inv
        .set_vba_source_module(
            "ModBadBounds",
            VbaModuleKind::Standard,
            r#"
Type BadBounds
    Arr(5 To 2) As Long
End Type
Function HitBadBounds() As Long
    Dim b As BadBounds
    HitBadBounds = 1
End Function
"#,
        )
        .unwrap();
    assert!(matches!(
        wb_inv.eval_vba_function("HitBadBounds", &[]),
        Err(GridError::VbaError(_))
    ));

    let mut wb_huge = Workbook::new();
    wb_huge
        .set_vba_source_module(
            "ModHugeArr",
            VbaModuleKind::Standard,
            r#"
Type HugeArr
    Arr(1 To 300000) As Long
End Type
Function HitHugeArr() As Long
    Dim h As HugeArr
    HitHugeArr = 1
End Function
"#,
        )
        .unwrap();
    assert!(matches!(
        wb_huge.eval_vba_function("HitHugeArr", &[]),
        Err(GridError::VbaError(_))
    ));

    // 3. FSO path hardening, oversized file limit, and blocked external COM ProgIDs
    let tmp = unique_tmp_dir("rev_guard");
    let outside_dir = unique_tmp_dir("rev_outside");
    let big_file = tmp.join("huge.txt");
    {
        let f = fs::OpenOptions::new()
            .write(true)
            .create(true)
            .truncate(true)
            .open(&big_file)
            .unwrap();
        f.set_len(17 * 1024 * 1024).unwrap();
    }

    let mut wb_sec = Workbook::new();
    let sec_code = r#"
Sub TryReadFso(p As String)
    Dim fso As Object, ts As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(p, 1)
    Range("A1").Value = ts.ReadAll
    ts.Close
End Sub

Sub TryBlockedExternal(progId As String)
    Dim o As Object
    Set o = CreateObject(progId)
End Sub
"#;
    wb_sec
        .set_vba_source_module("Module1", VbaModuleKind::Standard, sec_code)
        .unwrap();
    let mut hist = CommandHistory::new();

    for bad_path in ["C:rel.txt".to_string(), r"\rooted_no_drive.txt".to_string()] {
        let cmd = RunVbaMacroCommand::new(
            "TryReadFso",
            vec![Some(EvalValue::Scalar(CellValue::Text(bad_path)))],
            Some("Sheet1".into()),
        )
        .with_trusted_external_com(true)
        .with_fso_allowed_roots(vec![tmp.clone()]);
        assert!(matches!(
            hist.execute(Box::new(cmd), &mut wb_sec),
            Err(GridError::VbaSecurityError(_))
        ));
    }

    #[cfg(windows)]
    {
        let link_path = tmp.join("dangling_link.txt");
        let missing_target = outside_dir.join("missing.txt");
        if std::os::windows::fs::symlink_file(&missing_target, &link_path).is_ok() {
            let cmd = RunVbaMacroCommand::new(
                "TryReadFso",
                vec![Some(EvalValue::Scalar(CellValue::Text(
                    link_path.to_string_lossy().into_owned(),
                )))],
                Some("Sheet1".into()),
            )
            .with_trusted_external_com(true)
            .with_fso_allowed_roots(vec![tmp.clone()]);
            assert!(matches!(
                hist.execute(Box::new(cmd), &mut wb_sec),
                Err(GridError::VbaSecurityError(_))
            ));
        }
    }

    let big_cmd = RunVbaMacroCommand::new(
        "TryReadFso",
        vec![Some(EvalValue::Scalar(CellValue::Text(
            big_file.to_string_lossy().into_owned(),
        )))],
        Some("Sheet1".into()),
    )
    .with_trusted_external_com(true)
    .with_fso_allowed_roots(vec![tmp.clone()]);
    assert!(matches!(
        hist.execute(Box::new(big_cmd), &mut wb_sec),
        Err(GridError::VbaError(_))
    ));

    let cb_called = Arc::new(AtomicBool::new(false));
    let cb_flag = cb_called.clone();
    let blocked_cb = VbaExternalComFn(Arc::new(move |_| {
        cb_flag.store(true, Ordering::SeqCst);
        Ok(VbaExternalComResult::ObjectHandle(1))
    }));
    for dangerous_prog in ["WScript.Shell", "WScript.Network", "Shell"] {
        let cmd = RunVbaMacroCommand::new(
            "TryBlockedExternal",
            vec![Some(EvalValue::Scalar(CellValue::Text(
                dangerous_prog.to_string(),
            )))],
            Some("Sheet1".into()),
        )
        .with_trusted_external_com(true)
        .with_external_com_cb(Some(blocked_cb.clone()));
        assert!(matches!(
            hist.execute(Box::new(cmd), &mut wb_sec),
            Err(GridError::VbaSecurityError(_))
        ));
    }
    assert!(!cb_called.load(Ordering::SeqCst));

    let _ = fs::remove_dir_all(&tmp);
    let _ = fs::remove_dir_all(&outside_dir);
}
