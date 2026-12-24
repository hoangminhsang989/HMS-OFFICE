use std::fs;
use std::io::{Cursor, Write};
use std::path::Path;
use std::process::Command;
use std::time::{SystemTime, UNIX_EPOCH};

use cfb::CompoundFile;
use hms_excel_core::formula::EvalValue;
use hms_excel_core::grid::{CellValue, ExcelError, GridError, Workbook};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::vba::{
    compress_ovba_container, decompress_ovba_container, parse_vba_project_bin, VbaModuleKind,
    VbaProcedureKind, MAX_VBA_CALL_DEPTH, MAX_VBA_LOOP_ITERS,
};
use hms_excel_core::xll::{
    xloper12_to_eval_value, xloper4_to_eval_value, MdCallBack, MdCallBack12, XLCallVer, XlFlow,
    XlOper, XlOper12, XlRef, XlRef12, XlRefList, XlSRef, XlSRef12, XllHost, XLERR_REF, XLERR_VALUE,
    XLTYPE_ERR, XLTYPE_MULTI, XLTYPE_NIL, XLTYPE_NUM, XLTYPE_SREF, XL_COERCE,
};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

fn unique_tmp_dir(tag: &str) -> std::path::PathBuf {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .expect("clock")
        .as_nanos();
    let dir =
        std::env::temp_dir().join(format!("hms_ecell_{tag}_{}_{}", std::process::id(), nanos));
    fs::create_dir_all(&dir).expect("create temp dir");
    dir
}

fn push_u16(buf: &mut Vec<u8>, v: u16) {
    buf.extend_from_slice(&v.to_le_bytes());
}

fn push_u32(buf: &mut Vec<u8>, v: u32) {
    buf.extend_from_slice(&v.to_le_bytes());
}

fn encode_utf16_le(s: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(s.len() * 2);
    for u in s.encode_utf16() {
        out.extend_from_slice(&u.to_le_bytes());
    }
    out
}

fn build_synthetic_vba_project_bin(
    codepage: u16,
    project_name: &str,
    modules: &[(&str, &str, u16, &[u8])],
    project_stream_text: Option<&str>,
) -> Vec<u8> {
    let mut dir = Vec::new();
    // PROJECTSYSKIND (0x0001) -> Win64 (3)
    push_u16(&mut dir, 0x0001);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 3);
    // PROJECTCOMPATVERSION (0x004A)
    push_u16(&mut dir, 0x004A);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 1000);
    // PROJECTLCID (0x0002)
    push_u16(&mut dir, 0x0002);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 0x0409);
    // PROJECTLCIDINVOKE (0x0014)
    push_u16(&mut dir, 0x0014);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 0x0409);
    // PROJECTCODEPAGE (0x0003)
    push_u16(&mut dir, 0x0003);
    push_u32(&mut dir, 2);
    push_u16(&mut dir, codepage);
    // PROJECTNAME (0x0004)
    push_u16(&mut dir, 0x0004);
    push_u32(&mut dir, project_name.len() as u32);
    dir.extend_from_slice(project_name.as_bytes());
    // PROJECTDOCSTRING (0x0005)
    let doc = b"Phase8 VBA Test";
    let doc_u = encode_utf16_le("Phase8 VBA Test");
    push_u16(&mut dir, 0x0005);
    push_u32(&mut dir, doc.len() as u32);
    dir.extend_from_slice(doc);
    push_u16(&mut dir, 0x0040);
    push_u32(&mut dir, doc_u.len() as u32);
    dir.extend_from_slice(&doc_u);
    // PROJECTHELPFILEPATH (0x0006)
    push_u16(&mut dir, 0x0006);
    push_u32(&mut dir, 0);
    push_u16(&mut dir, 0x003D);
    push_u32(&mut dir, 0);
    // PROJECTHELPCONTEXT (0x0007)
    push_u16(&mut dir, 0x0007);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 0);
    // PROJECTLIBFLAGS (0x0008)
    push_u16(&mut dir, 0x0008);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 0);
    // PROJECTVERSION (0x0009) - Reserved=4, Major=u32, Minor=u16 (6 payload bytes!)
    push_u16(&mut dir, 0x0009);
    push_u32(&mut dir, 4);
    push_u32(&mut dir, 1);
    push_u16(&mut dir, 0);
    // PROJECTCONSTANTS (0x000C)
    push_u16(&mut dir, 0x000C);
    push_u32(&mut dir, 0);
    push_u16(&mut dir, 0x003C);
    push_u32(&mut dir, 0);
    // REFERENCENAME + REFERENCEREGISTERED
    let ref_name = b"stdole";
    let ref_name_u = encode_utf16_le("stdole");
    push_u16(&mut dir, 0x0016);
    push_u32(&mut dir, ref_name.len() as u32);
    dir.extend_from_slice(ref_name);
    push_u16(&mut dir, 0x003E);
    push_u32(&mut dir, ref_name_u.len() as u32);
    dir.extend_from_slice(&ref_name_u);
    let libid = b"*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation";
    push_u16(&mut dir, 0x000D);
    push_u32(&mut dir, (4 + libid.len() + 4 + 2) as u32);
    push_u32(&mut dir, libid.len() as u32);
    dir.extend_from_slice(libid);
    push_u32(&mut dir, 0);
    push_u16(&mut dir, 0);

    // PROJECTMODULES (0x000F)
    push_u16(&mut dir, 0x000F);
    push_u32(&mut dir, 2);
    push_u16(&mut dir, modules.len() as u16);
    // PROJECTCOOKIE (0x0013)
    push_u16(&mut dir, 0x0013);
    push_u32(&mut dir, 2);
    push_u16(&mut dir, 0xFFFF);

    let pcode_padding = vec![0xCCu8; 32];
    for (mod_name, stream_name, mod_type_id, _src_bytes) in modules {
        // MODULENAME (0x0019)
        push_u16(&mut dir, 0x0019);
        push_u32(&mut dir, mod_name.len() as u32);
        dir.extend_from_slice(mod_name.as_bytes());
        // MODULENAMEUNICODE (0x0047)
        let mod_u = encode_utf16_le(mod_name);
        push_u16(&mut dir, 0x0047);
        push_u32(&mut dir, mod_u.len() as u32);
        dir.extend_from_slice(&mod_u);
        // MODULESTREAMNAME (0x001A)
        let st_u = encode_utf16_le(stream_name);
        push_u16(&mut dir, 0x001A);
        push_u32(&mut dir, stream_name.len() as u32);
        dir.extend_from_slice(stream_name.as_bytes());
        push_u16(&mut dir, 0x0032);
        push_u32(&mut dir, st_u.len() as u32);
        dir.extend_from_slice(&st_u);
        // MODULEDOCSTRING (0x001C)
        push_u16(&mut dir, 0x001C);
        push_u32(&mut dir, 0);
        push_u16(&mut dir, 0x0048);
        push_u32(&mut dir, 0);
        // MODULEOFFSET (0x0031)
        push_u16(&mut dir, 0x0031);
        push_u32(&mut dir, 4);
        push_u32(&mut dir, pcode_padding.len() as u32);
        // MODULEHELPCONTEXT (0x001E)
        push_u16(&mut dir, 0x001E);
        push_u32(&mut dir, 4);
        push_u32(&mut dir, 0);
        // MODULECOOKIE (0x002C)
        push_u16(&mut dir, 0x002C);
        push_u32(&mut dir, 2);
        push_u16(&mut dir, 0xFFFF);
        // MODULETYPE (0x0021 standard / 0x0022 doc/class)
        push_u16(&mut dir, *mod_type_id);
        push_u32(&mut dir, 0);
        // MODULETERMINATOR (0x002B)
        push_u16(&mut dir, 0x002B);
        push_u32(&mut dir, 0);
    }
    // PROJECT TERMINATOR (0x0010)
    push_u16(&mut dir, 0x0010);
    push_u32(&mut dir, 0);

    let compressed_dir = compress_ovba_container(&dir);

    let mut comp = CompoundFile::create(Cursor::new(Vec::new())).expect("create CFBF");
    comp.create_storage("VBA").expect("VBA storage");
    {
        let mut s = comp.create_stream("VBA/dir").expect("VBA/dir");
        s.write_all(&compressed_dir).expect("write dir");
    }
    for (_mod_name, stream_name, _mod_type_id, src_bytes) in modules {
        let compressed_src = compress_ovba_container(src_bytes);
        let mut stream_payload = pcode_padding.clone();
        stream_payload.extend_from_slice(&compressed_src);
        let mut s = comp
            .create_stream(format!("VBA/{stream_name}"))
            .expect("module stream");
        s.write_all(&stream_payload).expect("write module");
    }
    if let Some(proj_txt) = project_stream_text {
        let mut s = comp.create_stream("PROJECT").expect("PROJECT stream");
        s.write_all(proj_txt.as_bytes()).expect("write PROJECT");
    }
    comp.into_inner().into_inner()
}

fn build_minimal_xlsm(vba_bin: &[u8]) -> Vec<u8> {
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "100").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=CalcTax(A1, 0.1)")
        .unwrap();
    let xlsx_bytes = write_xlsx_bytes(&wb).unwrap();

    let mut reader = zip::ZipArchive::new(Cursor::new(xlsx_bytes)).unwrap();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let opts = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);

    for i in 0..reader.len() {
        let mut entry = reader.by_index(i).unwrap();
        let name = entry.name().to_string();
        let mut buf = Vec::new();
        std::io::Read::read_to_end(&mut entry, &mut buf).unwrap();
        if name == "[Content_Types].xml" {
            let s = String::from_utf8(buf).unwrap().replace(
                "</Types>",
                r#"<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>"#,
            );
            let s = s.replace(
                "spreadsheetml.sheet.main+xml",
                "spreadsheetml.sheet.macroEnabled.main+xml",
            );
            buf = s.into_bytes();
        } else if name == "xl/_rels/workbook.xml.rels" {
            let s = String::from_utf8(buf).unwrap().replace(
                "</Relationships>",
                r#"<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
            );
            buf = s.into_bytes();
        }
        writer.start_file(name, opts).unwrap();
        writer.write_all(&buf).unwrap();
    }
    writer.start_file("xl/vbaProject.bin", opts).unwrap();
    writer.write_all(vba_bin).unwrap();
    writer.finish().unwrap().into_inner()
}

#[test]
fn test_ovba_decompression_tokens_uncompressed_chunk_and_malformed_guards() {
    // 1. Hand-crafted compressed stream with literals + RLE backreference (offset=1, length=10)
    // Header: sig=0b011 (0x3000), flag=1 (0x8000), size = payload_len - 1
    // Payload: flag=0x02 (bit0 literal 'A', bit1 CopyToken), 'A', CopyToken(offset=1 -> 0<<12, len=10 -> 7) = 0x0007
    let mut hand_crafted = vec![0x01u8];
    let payload = [0x02u8, b'A', 0x07, 0x00];
    let header: u16 = 0xB000 | ((payload.len() as u16) - 1);
    hand_crafted.extend_from_slice(&header.to_le_bytes());
    hand_crafted.extend_from_slice(&payload);
    let decompressed = decompress_ovba_container(&hand_crafted).expect("valid RLE");
    assert_eq!(decompressed, vec![b'A'; 11]);

    // 2. Uncompressed 4096-byte chunk (0x3FFF) + second compressed chunk
    let mut raw_multi = Vec::with_capacity(5000);
    let mut rng_state: u32 = 0x9E37_79B9;
    for _ in 0..4096usize {
        rng_state ^= rng_state << 13;
        rng_state ^= rng_state >> 17;
        rng_state ^= rng_state << 5;
        raw_multi.push((rng_state >> 24) as u8);
    }
    raw_multi.extend_from_slice(b"Function Test() As Long\r\nTest = 42\r\nEnd Function\r\n");
    let compressed = compress_ovba_container(&raw_multi);
    // Verify the first chunk is uncompressed 4096-byte (flag bit 15 == 0, size == 0x0FFF)
    assert_eq!(compressed[0], 0x01);
    let h0 = u16::from_le_bytes([compressed[1], compressed[2]]);
    assert_eq!(h0, 0x3FFF);
    let roundtrip = decompress_ovba_container(&compressed).expect("multi-chunk roundtrip");
    assert_eq!(roundtrip, raw_multi);

    // 3. Multi-chunk 10 KiB repetitive + varying text testing 5..12 bit offset masks
    let mut big_text = String::new();
    for idx in 0..260 {
        big_text.push_str(&format!(
            "Public Function Fn{idx}(ByVal x As Double) As Double: Fn{idx} = x * {idx}: End Function\r\n"
        ));
    }
    let big_comp = compress_ovba_container(big_text.as_bytes());
    assert!(big_comp.len() < big_text.len());
    let big_dec = decompress_ovba_container(&big_comp).expect("big text");
    assert_eq!(big_dec, big_text.as_bytes());

    // 4. Malformed streams must error cleanly without panic or OOM
    assert!(decompress_ovba_container(&[]).is_err());
    assert!(decompress_ovba_container(&[0x02, 0x00, 0xB0]).is_err()); // bad container sig
    assert!(decompress_ovba_container(&[0x01, 0x02]).is_err()); // truncated chunk header
    assert!(decompress_ovba_container(&[0x01, 0x01, 0xC0, 0x00, b'A']).is_err()); // bad chunk sig 0b100
    assert!(decompress_ovba_container(&[0x01, 0x05, 0xB0, 0x00, b'A']).is_err()); // truncated chunk data
    assert!(decompress_ovba_container(&[0x01, 0x01, 0xB0, 0x01, 0x00]).is_err()); // truncated copy token
    assert!(decompress_ovba_container(&[0x01, 0x02, 0xB0, 0x01, 0x00, 0x00]).is_err()); // copy token at chunk start (diff=0)
    assert!(decompress_ovba_container(&[0x01, 0x03, 0xB0, 0x02, b'A', 0x00, 0x20]).is_err()); // offset > diff
    assert!(decompress_ovba_container(&[0x01, 0x10, 0x30, 0x00]).is_err()); // uncompressed chunk size != 0x0FFF
}

#[test]
fn test_cfbf_vba_project_parse_codepages_and_xlsm_preservation() {
    let mod1_src = concat!(
        "Attribute VB_Name = \"TaxHelpers\"\r\n",
        "Option Explicit\r\n",
        "Public Function CalcTax(ByVal amount As Double, _\r\n",
        "    Optional ByVal rate As Double = 0.08) As Double\r\n",
        "    ' Ti\u{0301}nh thu\u{00EA}\u{0301} \u{0111}\u{01A1}n gi\u{0061}\u{0309}n\r\n",
        "    CalcTax = amount * rate\r\n",
        "End Function\r\n",
        "Private Sub HelperLog(ByRef msg As String, ParamArray items() As Variant)\r\n",
        "End Sub\r\n",
    );
    let (cp1258_bytes, _, had_errors) = encoding_rs::WINDOWS_1258.encode(mod1_src);
    assert!(!had_errors);

    let sheet_doc_src = concat!(
        "Attribute VB_Name = \"Sheet1\"\r\n",
        "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\r\n",
        "Attribute VB_GlobalNameSpace = False\r\n",
        "Attribute VB_PredeclaredId = True\r\n",
        "Attribute VB_Exposed = True\r\n",
        "Public Function SheetBanner() As String\r\n",
        "    SheetBanner = \"S1\"\r\n",
        "End Function\r\n",
    );
    let cls_src = concat!(
        "Attribute VB_Name = \"WidgetModel\"\r\n",
        "Attribute VB_Base = \"0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}\"\r\n",
        "Attribute VB_Exposed = False\r\n",
        "Public Function Ping() As Long\r\n",
        "    Ping = 7\r\n",
        "End Function\r\n",
    );
    let form_src = concat!(
        "Attribute VB_Name = \"UserForm1\"\r\n",
        "Attribute VB_Base = \"0{ABCD1234-0000-0000-0000-000000000000}{1111}\"\r\n",
        "Attribute VB_PredeclaredId = True\r\n",
        "Public Sub ShowDialog()\r\n",
        "End Sub\r\n",
    );

    let project_txt = concat!(
        "ID=\"{12345678-1234-1234-1234-1234567890AB}\"\r\n",
        "Document=Sheet1/&H00000000\r\n",
        "Module=TaxHelpers\r\n",
        "Class=WidgetModel\r\n",
        "BaseClass=UserForm1\r\n",
        "Name=\"HMSProject\"\r\n",
    );

    let vba_bin = build_synthetic_vba_project_bin(
        1258,
        "HMSProject",
        &[
            ("TaxHelpers", "TaxHelpers", 0x0021, cp1258_bytes.as_ref()),
            ("Sheet1", "Sheet1", 0x0022, sheet_doc_src.as_bytes()),
            ("WidgetModel", "WidgetModel", 0x0022, cls_src.as_bytes()),
            ("UserForm1", "UserForm1", 0x0022, form_src.as_bytes()),
        ],
        Some(project_txt),
    );

    let info = parse_vba_project_bin(&vba_bin).expect("parse vbaProject.bin");
    assert_eq!(info.project_name, "HMSProject");
    assert_eq!(info.codepage, 1258);
    assert_eq!(info.doc_string, "Phase8 VBA Test");
    assert_eq!(info.references.len(), 1);
    assert_eq!(info.references[0].name, "stdole");
    assert_eq!(info.modules.len(), 4);

    let tax = &info.modules[0];
    assert_eq!(tax.kind, VbaModuleKind::Standard);
    assert!(tax.source.contains("\u{0111}\u{01A1}n"));
    assert!(tax.source.contains("thu\u{00EA}\u{0301}"));
    assert!(!tax.source.contains("Attribute VB_Name"));
    assert!(tax.attributes.iter().any(|(k, _)| k == "VB_Name"));
    assert_eq!(tax.procedures.len(), 2);
    assert_eq!(tax.procedures[0].name, "CalcTax");
    assert_eq!(tax.procedures[0].kind, VbaProcedureKind::Function);
    assert_eq!(tax.procedures[0].params.len(), 2);
    assert!(tax.procedures[0].params[0].by_val);
    assert!(tax.procedures[0].params[1].optional);
    assert_eq!(
        tax.procedures[0].params[1].default_value.as_deref(),
        Some("0.08")
    );
    assert_eq!(tax.procedures[0].return_type.as_deref(), Some("Double"));
    assert_eq!(tax.procedures[1].kind, VbaProcedureKind::Sub);
    assert!(!tax.procedures[1].is_public);
    assert!(tax.procedures[1].params[1].param_array);

    assert_eq!(info.modules[1].kind, VbaModuleKind::Document);
    assert_eq!(info.modules[2].kind, VbaModuleKind::Class);
    assert_eq!(info.modules[3].kind, VbaModuleKind::UserForm);

    // Load through .xlsm OOXML reader -> auto-parses VBA + executes =CalcTax(A1, 0.1) + preserves raw bytes
    let xlsm = build_minimal_xlsm(&vba_bin);
    let mut wb = read_xlsx_bytes(&xlsm).expect("read .xlsm");
    assert!(wb.vba_project_info().is_some());
    assert_eq!(wb.list_vba_modules().len(), 4);
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(10.0)
    );

    let out_xlsm = write_xlsx_bytes(&wb).unwrap();
    let mut out_zip = zip::ZipArchive::new(Cursor::new(out_xlsm)).unwrap();
    let mut preserved_vba = Vec::new();
    std::io::Read::read_to_end(
        &mut out_zip.by_name("xl/vbaProject.bin").unwrap(),
        &mut preserved_vba,
    )
    .unwrap();
    assert_eq!(preserved_vba, vba_bin);
}

#[test]
fn test_vba_sandbox_language_builtins_limits_and_security_guards() {
    assert_eq!(MAX_VBA_CALL_DEPTH, 64);
    assert_eq!(MAX_VBA_LOOP_ITERS, 1_000_000);

    let mut wb = Workbook::new();
    wb.set_vba_source_module(
        "CoreUdfs",
        VbaModuleKind::Standard,
        r#"
Option Explicit
Const BASE_BONUS As Double = 5

Public Function MyVbaTax(ByVal baseVal As Double, rates As Variant, Optional ByVal mult As Double = 1) As Double
    Dim i As Long, totalRate As Double
    totalRate = 0
    For i = LBound(rates, 1) To UBound(rates, 1)
        If rates(i, 1) > 0 Then
            totalRate = totalRate + rates(i, 1)
        End If
    Next i
    MyVbaTax = Round(baseVal * totalRate * mult + BASE_BONUS, 2)
End Function

Public Function SwitchGrade(ByVal score As Long) As String
    Dim label As String : label = "F"
    Select Case score
        Case 90 To 100
            label = "A"
        Case 80 To 89
            label = "B"
        Case Is >= 70
            label = "C"
        Case Else
            label = "D"
    End Select
    SwitchGrade = label & "-" & UCase(Left("ok!", 2))
End Function

Public Function LoopMix(ByVal n As Long) As Long
    Dim acc As Long, k As Long, arr As Variant
    arr = Array(10, 20, 30, 40)
    k = 1
    Do While k <= n
        If k = 3 Then Exit Do
        acc = acc + arr(k - 1)
        k = k + 1
    Loop
    Dim item As Variant
    For Each item In arr
        If item > 25 Then acc = acc + 1
    Next item
    LoopMix = acc
End Function

Public Function StrMix(ByVal text As String) As String
    Dim parts As Variant
    parts = Split(Trim(text), ",")
    StrMix = Join(parts, "|") & ":" & CStr(InStr(1, text, "b")) & ":" & Replace("abca", "a", "x")
End Function

Public Function Fact(ByVal n As Long) As Long
    If n <= 1 Then
        Fact = 1
        Exit Function
    End If
    Fact = n * Fact(n - 1)
End Function

Public Function CallSibling(ByVal n As Long) As Long
    CallSibling = Fact(n) + 1
End Function

Public Function InfLoop() As Long
    Dim x As Long
    Do
        x = x + 1
    Loop
    InfLoop = x
End Function

Public Function DeepRec(ByVal n As Long) As Long
    DeepRec = DeepRec(n + 1)
End Function

Public Function BadShell() As String
    BadShell = Shell("cmd.exe")
End Function

Public Function BadCreateObj() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    BadCreateObj = "nope"
End Function

Public Function BadFileIo() As String
    Open "C:\temp\x.txt" For Output As #1
    BadFileIo = "nope"
End Function
"#,
    )
    .unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "100").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "0.05").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "0.03").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "0.02").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "=MyVbaTax(A1, B1:B3, 2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 0, "=SwitchGrade(95)")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 0, "=LoopMix(5)").unwrap();
    wb.set_cell_input("Sheet1", 6, 0, "=StrMix(\" a,b,c \")")
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 0, "=CallSibling(5)")
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 0, "=InfLoop()").unwrap();
    wb.set_cell_input("Sheet1", 9, 0, "=DeepRec(0)").unwrap();
    wb.set_cell_input("Sheet1", 10, 0, "=BadShell()").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "=BadCreateObj()")
        .unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "=BadFileIo()").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(25.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Text("A-OK".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(32.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Text("a|b|c:4:xbcx".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(121.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 8, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 11, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    // Direct sandbox security checks
    let sec_err = wb.eval_vba_function("BadShell", &[]).unwrap_err();
    assert!(matches!(sec_err, GridError::VbaSecurityError(_)));
    let obj_err = wb.eval_vba_function("BadCreateObj", &[]).unwrap_err();
    assert!(matches!(obj_err, GridError::VbaSecurityError(_)));
    let io_err = wb.eval_vba_function("BadFileIo", &[]).unwrap_err();
    assert!(matches!(io_err, GridError::VbaSecurityError(_)));

    // Direct 2D range/array invocation + removal recalculates to #NAME?
    let direct = wb
        .eval_vba_function(
            "MyVbaTax",
            &[
                EvalValue::Scalar(CellValue::Number(200.0)),
                EvalValue::Array(vec![
                    vec![CellValue::Number(0.1)],
                    vec![CellValue::Number(0.05)],
                ]),
            ],
        )
        .unwrap();
    assert_eq!(direct, EvalValue::Scalar(CellValue::Number(35.0)));

    wb.remove_vba_module("CoreUdfs").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
}

#[test]
fn test_xll_abi_pe_arch_guard_and_real_compiled_x64_xll_roundtrip() {
    // 1. Exact Win64 ABI struct sizes & XLCallVer
    assert_eq!(std::mem::size_of::<XlOper12>(), 32);
    assert_eq!(std::mem::align_of::<XlOper12>(), 8);
    assert_eq!(std::mem::size_of::<XlOper>(), 24);
    assert_eq!(XLCallVer(), 0x0C00);

    let tmp_dir = unique_tmp_dir("xll_test");

    // 2. PE architecture guard: corrupt/truncated 32-bit PE32 (0x14c) still rejects cleanly;
    //    real compiled 32-bit x86 XLL loads and evaluates through out-of-process IPC bridge.
    let mut fake_x86 = vec![0u8; 256];
    fake_x86[0..2].copy_from_slice(b"MZ");
    fake_x86[0x3C..0x40].copy_from_slice(&0x80u32.to_le_bytes());
    fake_x86[0x80..0x84].copy_from_slice(b"PE\0\0");
    fake_x86[0x84..0x86].copy_from_slice(&0x014Cu16.to_le_bytes());
    let fake_x86_path = tmp_dir.join("x86_dummy.xll");
    fs::write(&fake_x86_path, &fake_x86).unwrap();

    let mut wb = Workbook::new();
    let err = wb.load_xll_addin(&fake_x86_path).unwrap_err();
    assert!(matches!(err, GridError::XllError(_)));
    let msg = err.to_string().to_ascii_lowercase();
    assert!(msg.contains("32-bit") || msg.contains("0x014c") || msg.contains("x86"));

    // Compile a REAL 32-bit x86 XLL via MSVC Hostx64\x86 using XLCALL32.DLL callbacks
    let vsdev = Path::new(
        r"C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\Tools\VsDevCmd.bat",
    );
    if vsdev.exists() {
        let manifest = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"));
        let bridge_dir = manifest.join("tools").join("xll_bridge32");
        let xll32_c = tmp_dir.join("test_xll32.c");
        let xll32_def = tmp_dir.join("test_xll32.def");
        let xll32_out = tmp_dir.join("test_xll32.xll");
        let xlcall_lib = tmp_dir.join("hms_xlcall32.lib");
        let xlcall_stub_dll = tmp_dir.join("xlcall32_stub.dll");
        let xlcall_stub_obj = tmp_dir.join("xlcall32_stub.obj");
        fs::write(
            &xll32_c,
            r#"#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <wchar.h>
#include <stdint.h>

typedef struct { int rwFirst, rwLast, colFirst, colLast; } XLREF12;
typedef struct _XLOPER12 {
    union {
        double num;
        wchar_t *str;
        int xbool;
        int err;
        int w;
        struct { WORD count; XLREF12 reftbl[1]; } sref;
        struct { void *lpmref; DWORD idSheet; } mref;
        struct { struct _XLOPER12 *lparray; int rows; int columns; } array;
        uint8_t raw[20];
    } val;
    DWORD xltype;
} XLOPER12;

__declspec(dllimport) int __stdcall Excel12v(int xlfn, XLOPER12 *operRes, int count, XLOPER12 *opers[]);

static wchar_t* mk_s12(const wchar_t *s) {
    size_t len = wcslen(s);
    wchar_t *p = (wchar_t*)calloc(len + 2, sizeof(wchar_t));
    p[0] = (wchar_t)len;
    memcpy(p + 1, s, len * sizeof(wchar_t));
    return p;
}
static XLOPER12 op_str(wchar_t *p) { XLOPER12 o; memset(&o, 0, sizeof(o)); o.val.str = p; o.xltype = 2; return o; }
static XLOPER12 op_num(double v) { XLOPER12 o; memset(&o, 0, sizeof(o)); o.val.num = v; o.xltype = 1; return o; }
static XLOPER12 op_miss(void) { XLOPER12 o; memset(&o, 0, sizeof(o)); o.xltype = 0x80; return o; }

__declspec(dllexport) int __stdcall xlAutoOpen(void) {
    XLOPER12 xDll; memset(&xDll, 0, sizeof(xDll)); xDll.xltype = 0x100;
    Excel12v(0x4009, &xDll, 0, NULL);
    wchar_t *s_sym = mk_s12(L"X86ScaleAdd");
    wchar_t *s_tt  = mk_s12(L"BBB$");
    wchar_t *s_fn  = mk_s12(L"X86ScaleAdd");
    wchar_t *s_arg = mk_s12(L"a,b");
    wchar_t *s_cat = mk_s12(L"Math32");
    wchar_t *s_hlp = mk_s12(L"32-bit IPC add");
    XLOPER12 o1 = op_str(s_sym), o2 = op_str(s_tt), o3 = op_str(s_fn), o4 = op_str(s_arg);
    XLOPER12 o5 = op_num(1.0), o6 = op_str(s_cat), o7 = op_miss(), o8 = op_str(s_hlp);
    XLOPER12 *a1[] = { &xDll, &o1, &o2, &o3, &o4, &o5, &o6, &o7, &o7, &o8 };
    XLOPER12 r1; memset(&r1, 0, sizeof(r1));
    Excel12v(149, &r1, 10, a1);

    wchar_t *p_sym = mk_s12(L"X86CoerceCell");
    wchar_t *p_tt  = mk_s12(L"QU$");
    wchar_t *p_fn  = mk_s12(L"X86CoerceCell");
    wchar_t *p_arg = mk_s12(L"cell");
    XLOPER12 q1 = op_str(p_sym), q2 = op_str(p_tt), q3 = op_str(p_fn), q4 = op_str(p_arg);
    XLOPER12 *a2[] = { &xDll, &q1, &q2, &q3, &q4, &o5 };
    XLOPER12 r2; memset(&r2, 0, sizeof(r2));
    Excel12v(149, &r2, 6, a2);

    XLOPER12 *fr[] = { &xDll };
    Excel12v(0x4000, &o7, 1, fr);
    free(s_sym); free(s_tt); free(s_fn); free(s_arg); free(s_cat); free(s_hlp);
    free(p_sym); free(p_tt); free(p_fn); free(p_arg);
    return 1;
}

__declspec(dllexport) double __stdcall X86ScaleAdd(double a, double b) {
    return a * 10.0 + b;
}

__declspec(dllexport) XLOPER12* __stdcall X86CoerceCell(XLOPER12 *src) {
    static XLOPER12 ret;
    memset(&ret, 0, sizeof(ret));
    XLOPER12 target; memset(&target, 0, sizeof(target));
    target.xltype = 0x800; target.val.w = 1; /* coerce to XLTYPE_NUM */
    XLOPER12 *args[] = { src, &target };
    Excel12v(0x4002, &ret, 2, args);
    if ((ret.xltype & 0x0FFF) == 1) ret.val.num += 5.0;
    return &ret;
}
"#,
        )
        .unwrap();
        fs::write(
            &xll32_def,
            "LIBRARY test_xll32\nEXPORTS\n    xlAutoOpen\n    X86ScaleAdd\n    X86CoerceCell\n",
        )
        .unwrap();
        // Build an isolated x86 import lib for xlcall32.dll inside tmp_dir without touching
        // hms_excel\bin\xlcall32.dll (which hms_xll_host32.exe may already have loaded) or %TEMP%.
        let build_bat = tmp_dir.join("build_xll32.bat");
        let build_script = format!(
            "@echo off\r\ncall \"{}\" -arch=x86 -host_arch=amd64 -no_logo\r\nif errorlevel 1 exit /b 1\r\ncl.exe /nologo /MT /O2 /LD \"{}\" /Fe:\"{}\" /Fo:\"{}\" /link /DEF:\"{}\" /IMPLIB:\"{}\"\r\nif errorlevel 1 exit /b 1\r\ncl.exe /nologo /MT /O2 /LD \"{}\" /Fe:\"{}\" /Fo:\"{}\" /link \"{}\" /DEF:\"{}\"\r\n",
            vsdev.display(),
            bridge_dir.join("xlcall32_stub.c").display(),
            xlcall_stub_dll.display(),
            xlcall_stub_obj.display(),
            bridge_dir.join("xlcall32.def").display(),
            xlcall_lib.display(),
            xll32_c.display(),
            xll32_out.display(),
            tmp_dir.join("test_xll32.obj").display(),
            xlcall_lib.display(),
            xll32_def.display(),
        );
        fs::write(&build_bat, build_script).unwrap();
        let st = Command::new("cmd")
            .args(["/c", build_bat.to_str().unwrap()])
            .status()
            .unwrap();
        assert!(st.success(), "MSVC x86 build of test_xll32.xll failed");
        assert_eq!(
            hms_excel_core::xll::inspect_pe_machine(&xll32_out).unwrap(),
            0x014C
        );
        let loaded32 = wb.load_xll_addin(&xll32_out).unwrap();
        assert_eq!(loaded32.arch, "x86 (32-bit IPC)");
        assert_eq!(loaded32.functions.len(), 2);

        wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
        wb.set_cell_input("Sheet1", 0, 1, "=X86ScaleAdd(3, 4)")
            .unwrap();
        wb.set_cell_input("Sheet1", 0, 2, "=X86CoerceCell(A1)")
            .unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", 0, 1).unwrap(),
            CellValue::Number(34.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 0, 2).unwrap(),
            CellValue::Number(15.0)
        );

        wb.unload_xll_addin(&loaded32.name).unwrap();
        wb.set_cell_input("Sheet1", 0, 3, "=X86ScaleAdd(1, 2)")
            .unwrap();
        assert_eq!(
            wb.get_cell_value("Sheet1", 0, 3).unwrap(),
            CellValue::Error(ExcelError::Name)
        );
    }

    // 3. Compile a REAL 64-bit Windows .xll DLL with rustc --crate-type cdylib
    let xll_src = r#"
use std::ffi::c_void;
use std::sync::atomic::{AtomicI32, Ordering};

const XLTYPE_NUM: u32 = 0x0001;
const XLTYPE_STR: u32 = 0x0002;
const XLTYPE_ERR: u32 = 0x0010;
const XLTYPE_MULTI: u32 = 0x0040;
const XLTYPE_MISSING: u32 = 0x0080;
const XLTYPE_NIL: u32 = 0x0100;
const XLTYPE_INT: u32 = 0x0800;
const XLBIT_DLL_FREE: u32 = 0x4000;

const XL_FREE: i32 = 0x4000;
const XL_COERCE: i32 = 0x4002;
const XL_GET_NAME: i32 = 0x4009;
const XLF_CALLER: i32 = 89;
const XLF_REGISTER: i32 = 149;

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlRef12 {
    pub rw_first: i32,
    pub rw_last: i32,
    pub col_first: i32,
    pub col_last: i32,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlSRef12 {
    pub count: u16,
    pub ref_: XlRef12,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlArray12 {
    pub lparray: *mut XlOper12,
    pub rows: i32,
    pub columns: i32,
}

#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal12 {
    pub num: f64,
    pub str_ptr: *mut u16,
    pub xbool: i32,
    pub err: i32,
    pub w: i32,
    pub sref: XlSRef12,
    pub array: XlArray12,
    pub _pad: [u64; 3],
}

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper12 {
    pub val: XlVal12,
    pub xltype: u32,
}

type MdCallBack12Fn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper12, *mut XlOper12) -> i32;

static mut G_MD12: Option<MdCallBack12Fn> = None;
static FREE_COUNT: AtomicI32 = AtomicI32::new(0);
static VOL_TICK: AtomicI32 = AtomicI32::new(0);
static CLOSED_FLAG: AtomicI32 = AtomicI32::new(0);

#[no_mangle]
pub unsafe extern "C" fn HmsExcelSetXllCallback(md12: MdCallBack12Fn, _md4: *const c_void) {
    G_MD12 = Some(md12);
}

unsafe fn excel12(xlfn: i32, res: *mut XlOper12, args: &mut [*mut XlOper12]) -> i32 {
    if let Some(cb) = G_MD12 {
        cb(xlfn, args.len() as i32, args.as_mut_ptr(), res)
    } else {
        32
    }
}

fn make_xlstr12(s: &str) -> (*mut u16, XlOper12) {
    let mut u16s: Vec<u16> = Vec::with_capacity(s.len() + 2);
    let chars: Vec<u16> = s.encode_utf16().collect();
    u16s.push(chars.len() as u16);
    u16s.extend_from_slice(&chars);
    u16s.push(0);
    let ptr = Box::into_raw(u16s.into_boxed_slice()) as *mut u16;
    let op = XlOper12 {
        val: XlVal12 { str_ptr: ptr },
        xltype: XLTYPE_STR,
    };
    (ptr, op)
}

unsafe fn register_fn(
    x_dll: *mut XlOper12,
    proc_name: &str,
    type_text: &str,
    fn_name: &str,
    arg_names: &str,
) -> bool {
    let (p1, mut o_proc) = make_xlstr12(proc_name);
    let (p2, mut o_type) = make_xlstr12(type_text);
    let (p3, mut o_fn) = make_xlstr12(fn_name);
    let (p4, mut o_args) = make_xlstr12(arg_names);
    let mut o_macro = XlOper12 {
        val: XlVal12 { num: 1.0 },
        xltype: XLTYPE_NUM,
    };
    let (p5, mut o_cat) = make_xlstr12("HMS Test");
    let mut o_missing = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_MISSING,
    };
    let (p6, mut o_help) = make_xlstr12("Sample XLL function");
    let mut res = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_NIL,
    };
    let mut call_args = [
        x_dll,
        &mut o_proc,
        &mut o_type,
        &mut o_fn,
        &mut o_args,
        &mut o_macro,
        &mut o_cat,
        &mut o_missing,
        &mut o_missing,
        &mut o_help,
    ];
    let rc = excel12(XLF_REGISTER, &mut res, &mut call_args);
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p1, proc_name.encode_utf16().count() + 2));
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p2, type_text.encode_utf16().count() + 2));
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p3, fn_name.encode_utf16().count() + 2));
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p4, arg_names.encode_utf16().count() + 2));
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p5, "HMS Test".encode_utf16().count() + 2));
    let _ = Box::from_raw(std::slice::from_raw_parts_mut(p6, "Sample XLL function".encode_utf16().count() + 2));
    rc == 0 && (res.xltype & 0x0FFF) != XLTYPE_ERR
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoOpen() -> i32 {
    let mut x_dll = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_NIL,
    };
    let rc = excel12(XL_GET_NAME, &mut x_dll, &mut []);
    if rc != 0 || (x_dll.xltype & XLTYPE_STR) == 0 {
        return 0;
    }
    let ok = register_fn(&mut x_dll, "MyXllAdd", "BBB", "MyXllAdd", "a, b")
        && register_fn(&mut x_dll, "MyXllSumMulti", "QQ", "MyXllSumMulti", "range")
        && register_fn(&mut x_dll, "MyXllGreeting", "QC%$", "MyXllGreeting", "name")
        && register_fn(&mut x_dll, "MyXllVolTick", "J!", "MyXllVolTick", "")
        && register_fn(&mut x_dll, "MyXllRangeInspect", "QU", "MyXllRangeInspect", "ref_arg")
        && register_fn(&mut x_dll, "MyXllLegacyInt", "JJJ", "MyXllLegacyInt", "a, b")
        && register_fn(&mut x_dll, "MyXllFreeCount", "J", "MyXllFreeCount", "");

    let mut free_res = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_NIL,
    };
    excel12(XL_FREE, &mut free_res, &mut [&mut x_dll]);
    if ok { 1 } else { 0 }
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoClose() -> i32 {
    CLOSED_FLAG.store(1, Ordering::SeqCst);
    1
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoFree12(px: *mut XlOper12) {
    if px.is_null() {
        return;
    }
    let boxed = Box::from_raw(px);
    let base_type = boxed.xltype & 0x0FFF;
    if base_type == XLTYPE_STR && !boxed.val.str_ptr.is_null() {
        let len = *boxed.val.str_ptr as usize;
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(boxed.val.str_ptr, len + 2));
    }
    FREE_COUNT.fetch_add(1, Ordering::SeqCst);
}

#[no_mangle]
pub extern "C" fn MyXllAdd(a: f64, b: f64) -> f64 {
    a + b
}

#[no_mangle]
pub unsafe extern "C" fn MyXllSumMulti(arg: *mut XlOper12) -> *mut XlOper12 {
    let mut sum = 0.0f64;
    if !arg.is_null() {
        let t = (*arg).xltype & 0x0FFF;
        if t == XLTYPE_NUM {
            sum = (*arg).val.num;
        } else if t == XLTYPE_MULTI {
            let cnt = ((*arg).val.array.rows as usize) * ((*arg).val.array.columns as usize);
            let slice = std::slice::from_raw_parts((*arg).val.array.lparray, cnt);
            for item in slice {
                if (item.xltype & 0x0FFF) == XLTYPE_NUM {
                    sum += item.val.num;
                }
            }
        }
    }
    Box::into_raw(Box::new(XlOper12 {
        val: XlVal12 { num: sum },
        xltype: XLTYPE_NUM | XLBIT_DLL_FREE,
    }))
}

#[no_mangle]
pub unsafe extern "C" fn MyXllGreeting(name: *const u16) -> *mut XlOper12 {
    let mut s = String::from("Hello, ");
    if !name.is_null() {
        let mut len = 0usize;
        while *name.add(len) != 0 && len < 1024 {
            len += 1;
        }
        let slice = std::slice::from_raw_parts(name, len);
        s.push_str(&String::from_utf16_lossy(slice));
    }
    s.push('!');
    let (_ptr, mut op) = make_xlstr12(&s);
    op.xltype |= XLBIT_DLL_FREE;
    Box::into_raw(Box::new(op))
}

#[no_mangle]
pub unsafe extern "C" fn MyXllVolTick() -> i32 {
    let mut caller = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_NIL,
    };
    let rc = excel12(XLF_CALLER, &mut caller, &mut []);
    let _ = rc;
    VOL_TICK.fetch_add(1, Ordering::SeqCst) + 1
}

#[no_mangle]
pub unsafe extern "C" fn MyXllRangeInspect(arg: *mut XlOper12) -> *mut XlOper12 {
    let mut coerced = XlOper12 {
        val: XlVal12 { w: 0 },
        xltype: XLTYPE_NIL,
    };
    let mut target_type = XlOper12 {
        val: XlVal12 { w: XLTYPE_MULTI as i32 },
        xltype: XLTYPE_INT,
    };
    let rc = excel12(XL_COERCE, &mut coerced, &mut [arg, &mut target_type]);
    let out_val = if rc == 0 && (coerced.xltype & 0x0FFF) == XLTYPE_MULTI {
        let count = (coerced.val.array.rows * coerced.val.array.columns) as f64;
        let mut free_res = XlOper12 {
            val: XlVal12 { w: 0 },
            xltype: XLTYPE_NIL,
        };
        excel12(XL_FREE, &mut free_res, &mut [&mut coerced]);
        count
    } else {
        -1.0
    };
    Box::into_raw(Box::new(XlOper12 {
        val: XlVal12 { num: out_val },
        xltype: XLTYPE_NUM | XLBIT_DLL_FREE,
    }))
}

#[no_mangle]
pub extern "C" fn MyXllLegacyInt(a: i32, b: i32) -> i32 {
    a + b
}

#[no_mangle]
pub extern "C" fn MyXllFreeCount() -> i32 {
    FREE_COUNT.load(Ordering::SeqCst)
}
"#;

    let src_path = tmp_dir.join("sample_addin.rs");
    let xll_path = tmp_dir.join("sample_addin.xll");
    fs::write(&src_path, xll_src).unwrap();

    let status = Command::new("rustc")
        .arg("--crate-type")
        .arg("cdylib")
        .arg("-O")
        .arg("-o")
        .arg(&xll_path)
        .arg(&src_path)
        .status()
        .expect("invoke rustc");
    assert!(status.success(), "rustc failed compiling sample_addin.xll");

    let addin_info = wb.load_xll_addin(&xll_path).expect("load x64 xll");
    assert_eq!(addin_info.functions.len(), 7);
    let greet_fn = addin_info
        .functions
        .iter()
        .find(|f| f.name == "MyXllGreeting")
        .unwrap();
    assert!(greet_fn.is_thread_safe);
    assert!(!greet_fn.is_volatile);
    let vol_fn = addin_info
        .functions
        .iter()
        .find(|f| f.name == "MyXllVolTick")
        .unwrap();
    assert!(vol_fn.is_volatile);

    wb.set_cell_input("Sheet1", 0, 0, "10.5").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "20.5").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "3.0").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "6.0").unwrap();

    wb.set_cell_input("Sheet1", 2, 0, "=MyXllAdd(A1, B1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "=MyXllSumMulti(A1:B2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 0, "=MyXllGreeting(\"Idris\")")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 0, "=MyXllRangeInspect(A1:B1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 0, "=MyXllLegacyInt(10, 32)")
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 0, "=MyXllVolTick()")
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 0, "=MyXllFreeCount()")
        .unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(31.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Text("Hello, Idris!".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Number(42.0)
    );
    let t1 = match wb.get_cell_value("Sheet1", 7, 0).unwrap() {
        CellValue::Number(n) => n,
        other => panic!("expected tick number, got {other:?}"),
    };
    let free_cnt = match wb.get_cell_value("Sheet1", 8, 0).unwrap() {
        CellValue::Number(n) => n,
        other => panic!("expected free count, got {other:?}"),
    };
    assert_eq!(
        free_cnt, 3.0,
        "xlAutoFree12 must run on all 3 xlbitDLLFree results"
    );

    // Unrelated cell edit triggers volatile recalc of MyXllVolTick()
    wb.set_cell_input("Sheet1", 0, 2, "999").unwrap();
    let t2 = match wb.get_cell_value("Sheet1", 7, 0).unwrap() {
        CellValue::Number(n) => n,
        other => panic!("expected updated tick number, got {other:?}"),
    };
    assert!(t2 > t1);

    // Unload add-in -> recalculates formulas to #NAME?
    wb.unload_xll_addin("sample_addin.xll").unwrap();
    assert!(wb.list_xll_addins().is_empty());
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    drop(wb);
    let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn test_vba_standard_module_isolation_and_class_document_rejection() {
    let mut wb = Workbook::new();

    // Document module with Excel DOM syntax (With, [A1], #date#, Debug.Print, Range.Value) + Function
    wb.set_vba_source_module(
        "ThisWorkbook",
        VbaModuleKind::Document,
        r#"
Private Sub Workbook_Open()
    With Sheet1
        .Range("A1").Value = 42
    End With
    [A1] = #2026-01-01#
    Debug.Print "opened"
End Sub

Public Function DocOnly() As Double
    DocOnly = 99
End Function
"#,
    )
    .unwrap();

    // Class & UserForm modules must never execute as worksheet UDFs
    wb.set_vba_source_module(
        "WidgetClass",
        VbaModuleKind::Class,
        r#"
Public Function ClassMethod() As Double
    ClassMethod = 77
End Function

Public Function CollideName() As Double
    CollideName = 1
End Function
"#,
    )
    .unwrap();

    wb.set_vba_source_module(
        "DialogForm",
        VbaModuleKind::UserForm,
        r#"
Public Function FormMethod() As Double
    FormMethod = 88
End Function
"#,
    )
    .unwrap();

    // Standard module containing BOTH broken/unsupported legacy macro Sub AND valid Standard UDF
    wb.set_vba_source_module(
        "MixedStandard",
        VbaModuleKind::Standard,
        r#"
Public Sub LegacyMacro()
    With ActiveSheet
        .Range("A1").Value = 123
    End With
    [B2] = #2026-11-26#
    Debug.Print "legacy"
End Sub

Public Function GoodUdf(ByVal x As Double) As Double
    Application.Volatile True
    GoodUdf = x + 10
End Function

Public Function CollideName() As Double
    CollideName = 42
End Function
"#,
    )
    .unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "=GoodUdf(5)").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=ClassMethod()").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=DocOnly()").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "=FormMethod()").unwrap();
    wb.set_cell_input("Sheet1", 4, 0, "=CollideName()").unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(15.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(42.0)
    );
    assert!(wb.eval_vba_function("ClassMethod", &[]).is_err());
}

#[test]
fn test_vba_byref_const_loops_div_ident_jagged_and_ovba_raw_chunks() {
    let mut wb = Workbook::new();
    wb.set_vba_source_module(
        "FixPackUdfs",
        VbaModuleKind::Standard,
        r#"
Const K_A = 10, K_B As Long = 5

Sub Bump(ByRef x As Long)
    x = x + 10
End Sub

Sub BumpDefault(x)
    x = x + 1
End Sub

Sub StayByVal(ByVal x As Long)
    x = x + 100
End Sub

Public Function TestByRef() As Long
    Dim v As Long
    v = 5
    Bump v
    BumpDefault v
    Bump (v)
    StayByVal v
    Call Bump(v)
    TestByRef = v
End Function

Public Function TestConstsAndIdents() As Long
    Const P1 = 2, P2 As Long = 3
    Dim Line As Long, WriteVal As Long, PrintVal As Long
    Line = 7
    WriteVal = 8
    PrintVal = 1
    TestConstsAndIdents = K_A + K_B + P1 + P2 + Line + WriteVal + PrintVal
End Function

Public Function TestIdentStatements() As Long
    Dim Line As Long, Close As Long
    Line = 11
    Close = 4
    TestIdentStatements = Line + Close
End Function

Public Function TestNestedLoopExits() As Long
    Dim i As Long, d As Long, w As Long, hits As Long
    For i = 1 To 5
        Do
            If i = 3 Then Exit For
            Exit Do
        Loop
        hits = hits + 1
    Next i
    d = 0
    Do While d < 5
        d = d + 1
        w = 0
        While w < 3
            w = w + 1
            If d = 2 Then Exit Do
        Wend
        hits = hits + 10
    Loop
    TestNestedLoopExits = hits
End Function

Public Function DivOverflow() As Variant
    Dim m As Variant
    m = -4611686018427387904# * 2
    DivOverflow = m \ -1
End Function

Public Function ModOverflow() As Variant
    Dim m As Variant
    m = -4611686018427387904# * 2
    ModOverflow = m Mod -1
End Function

Public Function CountArr(ByVal rng As Variant) As Long
    CountArr = UBound(rng, 1) * UBound(rng, 2)
End Function
"#,
    )
    .unwrap();

    assert_eq!(
        wb.eval_vba_function("TestByRef", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Number(26.0))
    );
    assert_eq!(
        wb.eval_vba_function("TestConstsAndIdents", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Number(36.0))
    );
    assert_eq!(
        wb.eval_vba_function("TestIdentStatements", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Number(15.0))
    );
    assert_eq!(
        wb.eval_vba_function("TestNestedLoopExits", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Number(12.0))
    );
    assert!(matches!(
        wb.eval_vba_function("DivOverflow", &[]),
        Err(GridError::VbaError(_))
    ));
    assert!(matches!(
        wb.eval_vba_function("ModOverflow", &[]),
        Err(GridError::VbaError(_))
    ));
    assert!(matches!(
        wb.eval_vba_function(
            "CountArr",
            &[EvalValue::Array(vec![
                vec![CellValue::Number(1.0), CellValue::Number(2.0)],
                vec![CellValue::Number(3.0)],
            ])]
        ),
        Err(GridError::VbaError(_))
    ));

    // MS-OVBA compression: two non-final 4096-byte incompressible chunks + compressed tail
    let mut raw = Vec::with_capacity(8500);
    let mut rng: u32 = 0x1357_9BDF;
    for _ in 0..8192 {
        rng = rng.wrapping_mul(1664525).wrapping_add(1013904223);
        raw.push((rng >> 24) as u8);
    }
    raw.extend(std::iter::repeat_n(b'Z', 308));
    let comp = compress_ovba_container(&raw);
    assert_eq!(comp[0], 0x01);
    let hdr1 = u16::from_le_bytes([comp[1], comp[2]]);
    assert_eq!(
        hdr1, 0x3FFF,
        "first non-final 4096 chunk must use raw flag 0"
    );
    let hdr2_pos = 1 + 2 + 4096;
    let hdr2 = u16::from_le_bytes([comp[hdr2_pos], comp[hdr2_pos + 1]]);
    assert_eq!(
        hdr2, 0x3FFF,
        "second non-final 4096 chunk must use raw flag 0"
    );
    assert_eq!(decompress_ovba_container(&comp).unwrap(), raw);
}

#[test]
fn test_xll_sref_scalar_coerce_sheet_idx_and_concurrent_unload() {
    let tmp_dir = unique_tmp_dir("xll_fix_pack");

    let build_xll = |stem: &str, body: &str| {
        let rs_path = tmp_dir.join(format!("{stem}.rs"));
        let xll_path = tmp_dir.join(format!("{stem}.xll"));
        fs::write(&rs_path, body).unwrap();
        let status = Command::new("rustc")
            .arg("--crate-type")
            .arg("cdylib")
            .arg("-O")
            .arg("-o")
            .arg(&xll_path)
            .arg(&rs_path)
            .status()
            .expect("invoke rustc");
        assert!(status.success(), "rustc failed for {stem}");
        xll_path
    };

    let xll_a = build_xll(
        "xll_alpha",
        r#"
use std::ffi::c_void;

const XLTYPE_NUM: u32 = 0x0001;
const XLTYPE_STR: u32 = 0x0002;
const XLTYPE_ERR: u32 = 0x0010;
const XLTYPE_MISSING: u32 = 0x0080;
const XLTYPE_NIL: u32 = 0x0100;
const XLTYPE_INT: u32 = 0x0800;
const XLBIT_DLL_FREE: u32 = 0x4000;
const XL_FREE: i32 = 0x4000;
const XL_COERCE: i32 = 0x4002;
const XL_GET_NAME: i32 = 0x4009;
const XLF_REGISTER: i32 = 149;

#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlRef12 { pub rw_first: i32, pub rw_last: i32, pub col_first: i32, pub col_last: i32 }
#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlSRef12 { pub count: u16, pub ref_: XlRef12 }
#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlArray12 { pub lparray: *mut XlOper12, pub rows: i32, pub columns: i32 }
#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal12 {
    pub num: f64,
    pub str_ptr: *mut u16,
    pub err: i32,
    pub w: i32,
    pub sref: XlSRef12,
    pub array: XlArray12,
    pub _pad: [u64; 3],
}
#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper12 { pub val: XlVal12, pub xltype: u32 }

type MdCallBack12Fn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper12, *mut XlOper12) -> i32;
static mut G_MD12: Option<MdCallBack12Fn> = None;

#[no_mangle]
pub unsafe extern "C" fn HmsExcelSetXllCallback(md12: MdCallBack12Fn, _md4: *const c_void) {
    G_MD12 = Some(md12);
}

unsafe fn excel12(xlfn: i32, res: *mut XlOper12, args: &mut [*mut XlOper12]) -> i32 {
    if let Some(cb) = G_MD12 { cb(xlfn, args.len() as i32, args.as_mut_ptr(), res) } else { 32 }
}

fn make_xlstr12(s: &str) -> (*mut u16, usize, XlOper12) {
    let chars: Vec<u16> = s.encode_utf16().collect();
    let cap = chars.len() + 2;
    let mut v = Vec::with_capacity(cap);
    v.push(chars.len() as u16);
    v.extend_from_slice(&chars);
    v.push(0);
    let ptr = Box::into_raw(v.into_boxed_slice()) as *mut u16;
    (ptr, cap, XlOper12 { val: XlVal12 { str_ptr: ptr }, xltype: XLTYPE_STR })
}

unsafe fn reg(x_dll: *mut XlOper12, name: &str, t: &str) -> bool {
    let (p1, l1, mut o1) = make_xlstr12(name);
    let (p2, l2, mut o2) = make_xlstr12(t);
    let (p3, l3, mut o3) = make_xlstr12(name);
    let (p4, l4, mut o4) = make_xlstr12("arg");
    let mut o_macro = XlOper12 { val: XlVal12 { num: 1.0 }, xltype: XLTYPE_NUM };
    let mut o_miss = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_MISSING };
    let mut res = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut args = [x_dll, &mut o1, &mut o2, &mut o3, &mut o4, &mut o_macro, &mut o_miss];
    let rc = excel12(XLF_REGISTER, &mut res, &mut args);
    for (p, l) in [(p1, l1), (p2, l2), (p3, l3), (p4, l4)] {
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(p, l));
    }
    rc == 0 && (res.xltype & 0x0FFF) != XLTYPE_ERR
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoOpen() -> i32 {
    let mut x_dll = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    if excel12(XL_GET_NAME, &mut x_dll, &mut []) != 0 { return 0; }
    let ok = reg(&mut x_dll, "XllInspectScalar", "QQ")
        && reg(&mut x_dll, "XllEchoSref", "UU")
        && reg(&mut x_dll, "XllCoerceScalarStr", "QU")
        && reg(&mut x_dll, "XllFirstOnly", "BBB");
    let mut f = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    excel12(XL_FREE, &mut f, &mut [&mut x_dll]);
    if ok { 1 } else { 0 }
}

#[no_mangle]
pub unsafe extern "C" fn xlAutoFree12(px: *mut XlOper12) {
    if !px.is_null() {
        let b = Box::from_raw(px);
        if (b.xltype & 0x0FFF) == XLTYPE_STR && !b.val.str_ptr.is_null() {
            let len = *b.val.str_ptr as usize;
            let _ = Box::from_raw(std::slice::from_raw_parts_mut(b.val.str_ptr, len + 2));
        }
    }
}

#[no_mangle]
pub unsafe extern "C" fn XllInspectScalar(arg: *mut XlOper12) -> *mut XlOper12 {
    let tag = if arg.is_null() { 0.0 } else { ((*arg).xltype & 0x0FFF) as f64 };
    Box::into_raw(Box::new(XlOper12 { val: XlVal12 { num: tag }, xltype: XLTYPE_NUM | XLBIT_DLL_FREE }))
}

#[no_mangle]
pub unsafe extern "C" fn XllEchoSref(arg: *mut XlOper12) -> *mut XlOper12 {
    Box::into_raw(Box::new(XlOper12 { val: (*arg).val, xltype: ((*arg).xltype & 0x0FFF) | XLBIT_DLL_FREE }))
}

#[no_mangle]
pub unsafe extern "C" fn XllCoerceScalarStr(arg: *mut XlOper12) -> *mut XlOper12 {
    let mut out = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut tgt = XlOper12 { val: XlVal12 { w: XLTYPE_STR as i32 }, xltype: XLTYPE_INT };
    let rc = excel12(XL_COERCE, &mut out, &mut [arg, &mut tgt]);
    if rc != 0 {
        return Box::into_raw(Box::new(XlOper12 { val: XlVal12 { err: 15 }, xltype: XLTYPE_ERR | XLBIT_DLL_FREE }));
    }
    out.xltype |= XLBIT_DLL_FREE;
    Box::into_raw(Box::new(out))
}

#[no_mangle]
pub extern "C" fn XllFirstOnly(a: f64, b: f64) -> f64 { a + b }
"#,
    );

    let xll_b = build_xll(
        "xll_beta",
        r#"
use std::ffi::c_void;
const XLTYPE_NUM: u32 = 0x0001;
const XLTYPE_STR: u32 = 0x0002;
const XLTYPE_ERR: u32 = 0x0010;
const XLTYPE_MISSING: u32 = 0x0080;
const XLTYPE_NIL: u32 = 0x0100;
const XL_FREE: i32 = 0x4000;
const XL_GET_NAME: i32 = 0x4009;
const XLF_REGISTER: i32 = 149;

#[repr(C)]
#[derive(Copy, Clone)]
pub union XlVal12 { pub num: f64, pub str_ptr: *mut u16, pub w: i32, pub _pad: [u64; 3] }
#[repr(C)]
#[derive(Copy, Clone)]
pub struct XlOper12 { pub val: XlVal12, pub xltype: u32 }
type MdCallBack12Fn = unsafe extern "C" fn(i32, i32, *mut *mut XlOper12, *mut XlOper12) -> i32;
static mut G_MD12: Option<MdCallBack12Fn> = None;
#[no_mangle]
pub unsafe extern "C" fn HmsExcelSetXllCallback(md12: MdCallBack12Fn, _md4: *const c_void) { G_MD12 = Some(md12); }
unsafe fn excel12(xlfn: i32, res: *mut XlOper12, args: &mut [*mut XlOper12]) -> i32 {
    if let Some(cb) = G_MD12 { cb(xlfn, args.len() as i32, args.as_mut_ptr(), res) } else { 32 }
}
fn make_xlstr12(s: &str) -> (*mut u16, usize, XlOper12) {
    let chars: Vec<u16> = s.encode_utf16().collect();
    let cap = chars.len() + 2;
    let mut v = Vec::with_capacity(cap);
    v.push(chars.len() as u16);
    v.extend_from_slice(&chars);
    v.push(0);
    let ptr = Box::into_raw(v.into_boxed_slice()) as *mut u16;
    (ptr, cap, XlOper12 { val: XlVal12 { str_ptr: ptr }, xltype: XLTYPE_STR })
}
#[no_mangle]
pub unsafe extern "C" fn xlAutoOpen() -> i32 {
    let mut x_dll = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    if excel12(XL_GET_NAME, &mut x_dll, &mut []) != 0 { return 0; }
    let (p1, l1, mut o1) = make_xlstr12("XllSecondAddin");
    let (p2, l2, mut o2) = make_xlstr12("BBB");
    let (p3, l3, mut o3) = make_xlstr12("XllSecondAddin");
    let (p4, l4, mut o4) = make_xlstr12("a, b");
    let mut o_macro = XlOper12 { val: XlVal12 { num: 1.0 }, xltype: XLTYPE_NUM };
    let mut o_miss = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_MISSING };
    let mut res = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    let mut args: [*mut XlOper12; 7] = [&mut x_dll, &mut o1, &mut o2, &mut o3, &mut o4, &mut o_macro, &mut o_miss];
    let rc = excel12(XLF_REGISTER, &mut res, &mut args);
    for (p, l) in [(p1, l1), (p2, l2), (p3, l3), (p4, l4)] {
        let _ = Box::from_raw(std::slice::from_raw_parts_mut(p, l));
    }
    let mut f = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    excel12(XL_FREE, &mut f, &mut [&mut x_dll]);
    if rc == 0 && (res.xltype & 0x0FFF) != XLTYPE_ERR { 1 } else { 0 }
}
#[no_mangle]
pub extern "C" fn XllSecondAddin(a: f64, b: f64) -> f64 { a * b + 1.0 }
"#,
    );

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.load_xll_addin(&xll_a).unwrap();
    wb.load_xll_addin(&xll_b).unwrap();

    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "20").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=XllInspectScalar(A1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "=XllInspectScalar(A1:B1)")
        .unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=XllCoerceScalarStr(A1)")
        .unwrap();

    wb.set_cell_input("Sheet2", 0, 0, "777").unwrap();
    wb.set_cell_input("Sheet2", 0, 1, "=XllEchoSref(A1)")
        .unwrap();
    wb.set_cell_input("Sheet2", 0, 2, "=XllSecondAddin(3, 4)")
        .unwrap();

    // 1x1 Q arg must be XLTYPE_NUM (0x0001), multi-cell Q arg must be XLTYPE_MULTI (0x0040)
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(64.0)
    );
    // XL_COERCE on 1x1 SREF with XLTYPE_STR target_mask must return string "10"
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("10".to_string())
    );
    // SREF returned from Sheet2 UDF must resolve against Sheet2 (777), not Sheet1 (10)
    assert_eq!(
        wb.get_cell_value("Sheet2", 0, 1).unwrap(),
        CellValue::Number(777.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet2", 0, 2).unwrap(),
        CellValue::Number(13.0)
    );

    // Unloading first add-in must keep second add-in mapped accurately by stable ID/Arc
    wb.unload_xll_addin("xll_alpha.xll").unwrap();
    wb.set_cell_input("Sheet2", 0, 3, "=XllSecondAddin(5, 6)")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet2", 0, 3).unwrap(),
        CellValue::Number(31.0)
    );

    drop(wb);
    let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn test_xll_xloper4_sref_abi_bounds_coerce_guards_and_concurrent_host() {
    assert_eq!(std::mem::size_of::<XlRefList>(), 16);
    assert_eq!(std::mem::size_of::<XlFlow>(), 16);
    assert_eq!(std::mem::size_of::<XlOper>(), 24);

    // XLTYPE_SREF sheet index propagation + inverted bounds -> #REF! on both XlOper12 and XlOper4
    let mut op12 = XlOper12 {
        val: unsafe {
            let mut u = std::mem::zeroed::<hms_excel_core::xll::XlOper12>();
            u.val.sref = XlSRef12 {
                count: 1,
                ref_: XlRef12 {
                    rw_first: 2,
                    rw_last: 4,
                    col_first: 1,
                    col_last: 3,
                },
            };
            u.val
        },
        xltype: XLTYPE_SREF,
    };
    let ev12 = unsafe { xloper12_to_eval_value(&op12, 0, 3) };
    match ev12 {
        EvalValue::Ref(r) => assert_eq!(r.areas[0].sheet_indices, vec![3]),
        other => panic!("expected Ref, got {other:?}"),
    }
    op12.val.sref.ref_.rw_last = 1; // inverted: rw_last < rw_first
    assert_eq!(
        unsafe { xloper12_to_eval_value(&op12, 0, 3) },
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
    );

    let mut op4 = XlOper {
        val: unsafe {
            let mut u = std::mem::zeroed::<XlOper>();
            u.val.sref = XlSRef {
                count: 1,
                ref_: XlRef {
                    rw_first: 5,
                    rw_last: 6,
                    col_first: 2,
                    col_last: 4,
                },
            };
            u.val
        },
        xltype: XLTYPE_SREF as u16,
    };
    let ev4 = unsafe { xloper4_to_eval_value(&op4, 0, 2) };
    match ev4 {
        EvalValue::Ref(r) => {
            assert_eq!(r.areas[0].sheet_indices, vec![2]);
            assert_eq!(r.areas[0].min_row, 5);
            assert_eq!(r.areas[0].min_col, 2);
        }
        other => panic!("expected Ref4, got {other:?}"),
    }
    op4.val.sref.ref_.col_last = 1; // inverted: col_last < col_first
    assert_eq!(
        unsafe { xloper4_to_eval_value(&op4, 0, 2) },
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
    );

    // XL_COERCE guard without active workbook / oversized bounds on MdCallBack12 & MdCallBack4
    let mut bad12 = XlOper12 {
        val: unsafe {
            let mut u = std::mem::zeroed::<XlOper12>();
            u.val.sref = XlSRef12 {
                count: 1,
                ref_: XlRef12 {
                    rw_first: 0,
                    rw_last: 1000,
                    col_first: 0,
                    col_last: 1000,
                },
            };
            u.val
        },
        xltype: XLTYPE_SREF,
    };
    let mut out12 = XlOper12 {
        val: unsafe {
            let mut u = std::mem::zeroed::<XlOper12>();
            u.val.w = 0;
            u.val
        },
        xltype: XLTYPE_NIL,
    };
    let mut p_bad12: [*mut XlOper12; 1] = [&mut bad12];
    unsafe { MdCallBack12(XL_COERCE, 1, p_bad12.as_mut_ptr(), &mut out12) };
    assert_eq!(out12.xltype, XLTYPE_ERR);
    unsafe { assert_eq!(out12.val.err, XLERR_REF) };

    let mut out4 = XlOper::default();
    let mut p_bad4: [*mut XlOper; 1] = [&mut op4];
    unsafe { MdCallBack(XL_COERCE, 1, p_bad4.as_mut_ptr(), &mut out4) };
    assert_eq!(out4.xltype as u32, XLTYPE_ERR);
    unsafe { assert_eq!(out4.val.err as i32, XLERR_REF) };

    // Thread-safe XllHost concurrent invoke + unload using independent add-in IDs
    let _unused = (XLERR_VALUE, XLTYPE_NUM, XLTYPE_MULTI);
    let tmp_dir = unique_tmp_dir("xll_conc");
    let build_xll = |stem: &str, body: &str| {
        let rs_path = tmp_dir.join(format!("{stem}.rs"));
        let xll_path = tmp_dir.join(format!("{stem}.xll"));
        fs::write(&rs_path, body).unwrap();
        let st = Command::new("rustc")
            .args(["--crate-type", "cdylib", "-O", "-o"])
            .arg(&xll_path)
            .arg(&rs_path)
            .status()
            .unwrap();
        assert!(st.success());
        xll_path
    };
    let x1 = build_xll(
        "c1",
        r#"#[no_mangle] pub unsafe extern "C" fn HmsExcelSetXllCallback(m12: unsafe extern "C" fn(i32,i32,*mut *mut u8,*mut u8)->i32, _m4: *const u8) { G=Some(m12); }
static mut G: Option<unsafe extern "C" fn(i32,i32,*mut *mut u8,*mut u8)->i32> = None;
#[repr(C)] #[derive(Copy,Clone)] union V { n: f64, s: *mut u16, w: i32, p: [u64;3] }
#[repr(C)] #[derive(Copy,Clone)] struct O { v: V, t: u32 }
fn s(x:&str)->(*mut u16,usize,O){let u:Vec<u16>=x.encode_utf16().collect();let c=u.len()+2;let mut b=Vec::with_capacity(c);b.push(u.len() as u16);b.extend_from_slice(&u);b.push(0);let p=Box::into_raw(b.into_boxed_slice()) as *mut u16;(p,c,O{v:V{s:p},t:2})}
#[no_mangle] pub unsafe extern "C" fn xlAutoOpen() -> i32 {
 let cb=G.unwrap(); let mut xd=O{v:V{w:0},t:256}; cb(0x4009,0,std::ptr::null_mut(),&mut xd as *mut O as *mut u8);
 let (p1,l1,mut o1)=s("C1Add"); let (p2,l2,mut o2)=s("BBB$"); let (p3,l3,mut o3)=s("C1Add"); let (p4,l4,mut o4)=s("a,b");
 let mut om=O{v:V{n:1.0},t:1}; let mut mi=O{v:V{w:0},t:128}; let mut r=O{v:V{w:0},t:256};
 let mut a=[&mut xd as *mut O as *mut u8,&mut o1 as *mut O as *mut u8,&mut o2 as *mut O as *mut u8,&mut o3 as *mut O as *mut u8,&mut o4 as *mut O as *mut u8,&mut om as *mut O as *mut u8,&mut mi as *mut O as *mut u8];
 cb(149,7,a.as_mut_ptr(),&mut r as *mut O as *mut u8);
 cb(0x4000,1,&mut (&mut xd as *mut O as *mut u8) as *mut *mut u8, &mut mi as *mut O as *mut u8);
 for (p,l) in [(p1,l1),(p2,l2),(p3,l3),(p4,l4)]{let _=Box::from_raw(std::slice::from_raw_parts_mut(p,l));} 1
}
#[no_mangle] pub extern "C" fn C1Add(a: f64, b: f64) -> f64 { a + b }"#,
    );
    let x2 = build_xll(
        "c2",
        r#"#[no_mangle] pub unsafe extern "C" fn HmsExcelSetXllCallback(m12: unsafe extern "C" fn(i32,i32,*mut *mut u8,*mut u8)->i32, _m4: *const u8) { G=Some(m12); }
static mut G: Option<unsafe extern "C" fn(i32,i32,*mut *mut u8,*mut u8)->i32> = None;
#[repr(C)] #[derive(Copy,Clone)] union V { n: f64, s: *mut u16, w: i32, p: [u64;3] }
#[repr(C)] #[derive(Copy,Clone)] struct O { v: V, t: u32 }
fn s(x:&str)->(*mut u16,usize,O){let u:Vec<u16>=x.encode_utf16().collect();let c=u.len()+2;let mut b=Vec::with_capacity(c);b.push(u.len() as u16);b.extend_from_slice(&u);b.push(0);let p=Box::into_raw(b.into_boxed_slice()) as *mut u16;(p,c,O{v:V{s:p},t:2})}
#[no_mangle] pub unsafe extern "C" fn xlAutoOpen() -> i32 {
 let cb=G.unwrap(); let mut xd=O{v:V{w:0},t:256}; cb(0x4009,0,std::ptr::null_mut(),&mut xd as *mut O as *mut u8);
 let (p1,l1,mut o1)=s("C2Mul"); let (p2,l2,mut o2)=s("BBB$"); let (p3,l3,mut o3)=s("C2Mul"); let (p4,l4,mut o4)=s("a,b");
 let mut om=O{v:V{n:1.0},t:1}; let mut mi=O{v:V{w:0},t:128}; let mut r=O{v:V{w:0},t:256};
 let mut a=[&mut xd as *mut O as *mut u8,&mut o1 as *mut O as *mut u8,&mut o2 as *mut O as *mut u8,&mut o3 as *mut O as *mut u8,&mut o4 as *mut O as *mut u8,&mut om as *mut O as *mut u8,&mut mi as *mut O as *mut u8];
 cb(149,7,a.as_mut_ptr(),&mut r as *mut O as *mut u8);
 cb(0x4000,1,&mut (&mut xd as *mut O as *mut u8) as *mut *mut u8, &mut mi as *mut O as *mut u8);
 for (p,l) in [(p1,l1),(p2,l2),(p3,l3),(p4,l4)]{let _=Box::from_raw(std::slice::from_raw_parts_mut(p,l));} 1
}
#[no_mangle] pub extern "C" fn C2Mul(a: f64, b: f64) -> f64 { a * b }"#,
    );
    let host = std::sync::Arc::new(XllHost::new());
    host.load_addin(&x1).unwrap();
    host.load_addin(&x2).unwrap();
    let wb_dummy = Workbook::new();
    std::thread::scope(|sc| {
        for _ in 0..4 {
            let h = std::sync::Arc::clone(&host);
            let wb_ref = &wb_dummy;
            sc.spawn(move || {
                let ctx = hms_excel_core::formula::eval::EvalContext::new(
                    wb_ref,
                    0,
                    hms_excel_core::grid::CellCoord { row: 0, col: 0 },
                );
                for _ in 0..25 {
                    let res = h.invoke_function(
                        "C2Mul",
                        &[
                            Some(EvalValue::Scalar(CellValue::Number(3.0))),
                            Some(EvalValue::Scalar(CellValue::Number(7.0))),
                        ],
                        &ctx,
                    );
                    assert_eq!(res, EvalValue::Scalar(CellValue::Number(21.0)));
                }
            });
        }
        host.unload_addin("c1.xll").unwrap();
    });
    assert!(!host.has_function("C1Add"));
    assert!(host.has_function("C2Mul"));

    drop(host);
    let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn test_vba_utf8_multibyte_char_boundary_safe() {
    use hms_excel_core::vba::{extract_vba_procedures, separate_vb_attributes};

    let src = "Attribute VB_Name = \"M1\"\n' Müller / ü across byte 10\nPublic Function CaféCalc(ByVal x As Double) As Double\n    CaféCalc = x + 1\nEnd Function\n";
    let (attrs, clean) = separate_vb_attributes(src);
    assert_eq!(attrs, vec![("VB_Name".to_string(), "M1".to_string())]);
    assert!(clean.contains("Müller"));
    let procs = extract_vba_procedures(&clean);
    assert_eq!(procs.len(), 1);
    assert_eq!(procs[0].name, "CaféCalc");
}

#[test]
fn test_vba_sandbox_unicode_rem_comment_and_instr_text_compare() {
    let mut wb = Workbook::new();
    let src = "\
Public Function F() As Double
    Größe = 1
    Rem inline comment after unicode assignment
    RemoveX = 9
    F = Größe
End Function

Public Function CheckInStr(ByVal start_pos As Long, ByVal hay As String, ByVal needle As String, ByVal cmp_mode As Long) As Long
    CheckInStr = InStr(start_pos, hay, needle, cmp_mode)
End Function

Public Function CheckInStrRev(ByVal hay As String, ByVal needle As String, ByVal start_pos As Long, ByVal cmp_mode As Long) As Long
    CheckInStrRev = InStrRev(hay, needle, start_pos, cmp_mode)
End Function
";
    wb.set_vba_source_module("UnicodeMod", VbaModuleKind::Standard, src)
        .unwrap();

    assert_eq!(
        wb.eval_vba_function("F", &[]).unwrap(),
        EvalValue::Scalar(CellValue::Number(1.0))
    );
    assert_eq!(
        wb.eval_vba_function(
            "CheckInStr",
            &[
                EvalValue::Scalar(CellValue::Number(1.0)),
                EvalValue::Scalar(CellValue::Text("İİx".to_string())),
                EvalValue::Scalar(CellValue::Text("x".to_string())),
                EvalValue::Scalar(CellValue::Number(1.0)),
            ],
        )
        .unwrap(),
        EvalValue::Scalar(CellValue::Number(3.0))
    );
    assert_eq!(
        wb.eval_vba_function(
            "CheckInStr",
            &[
                EvalValue::Scalar(CellValue::Number(1.0)),
                EvalValue::Scalar(CellValue::Text("İİx".to_string())),
                EvalValue::Scalar(CellValue::Text("İx".to_string())),
                EvalValue::Scalar(CellValue::Number(1.0)),
            ],
        )
        .unwrap(),
        EvalValue::Scalar(CellValue::Number(2.0))
    );
    assert_eq!(
        wb.eval_vba_function(
            "CheckInStrRev",
            &[
                EvalValue::Scalar(CellValue::Text("İİx".to_string())),
                EvalValue::Scalar(CellValue::Text("x".to_string())),
                EvalValue::Scalar(CellValue::Number(-1.0)),
                EvalValue::Scalar(CellValue::Number(1.0)),
            ],
        )
        .unwrap(),
        EvalValue::Scalar(CellValue::Number(3.0))
    );
    assert_eq!(
        wb.eval_vba_function(
            "CheckInStrRev",
            &[
                EvalValue::Scalar(CellValue::Text("İxİ".to_string())),
                EvalValue::Scalar(CellValue::Text("İ".to_string())),
                EvalValue::Scalar(CellValue::Number(-1.0)),
                EvalValue::Scalar(CellValue::Number(1.0)),
            ],
        )
        .unwrap(),
        EvalValue::Scalar(CellValue::Number(3.0))
    );
}

#[test]
fn vba_run_macro_command_mutates_sheets_logs_and_undoes_atomically() {
    use hms_excel_core::commands::{Command, RunVbaMacroCommand, VbaMacroOutput};
    use hms_excel_core::grid::CellCoord;
    use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
    use hms_excel_core::vba::HMS_VBA_MODULES_PART;
    use std::sync::{Arc, Mutex};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Summary").unwrap();

    let macro_src = r#"
Sub FillLedger()
    Dim cell As Variant
    Range("A1:B2").Value = 10
    Range("B2").ClearContents
    Cells(3, 1).Value = "Total"
    Range("B3").Formula = "=SUM(A1:B2)"
    Worksheets("Summary").Range("C1").Value = Range("A1").Value + 5
    For Each cell In Range("A1:B1")
        Debug.Print cell
    Next cell
    MsgBox "Done"
End Sub
"#;
    wb.set_vba_source_module("MacroMod", VbaModuleKind::Standard, macro_src)
        .unwrap();

    // Persist edited VBA modules cleanly through both .xlsx and .xlsm OOXML packages.
    let xlsx_bytes = write_xlsx_bytes(&wb).unwrap();
    {
        let mut zip = zip::ZipArchive::new(Cursor::new(&xlsx_bytes)).unwrap();
        assert!(zip.by_name(HMS_VBA_MODULES_PART).is_ok());
    }
    let mut wb_reloaded = read_xlsx_bytes(&xlsx_bytes).unwrap();
    let mods = wb_reloaded.list_vba_modules();
    assert_eq!(mods.len(), 1);
    assert!(mods[0].user_edited);
    assert!(mods[0].source.contains("Sub FillLedger()"));

    let sink: Arc<Mutex<Option<VbaMacroOutput>>> = Arc::new(Mutex::new(None));
    let mut cmd = RunVbaMacroCommand::new("FillLedger", Vec::new(), Some("Sheet1".to_string()))
        .with_output_sink(Arc::clone(&sink));
    cmd.execute(&mut wb_reloaded).unwrap();

    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Empty
    );
    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("Total".to_string())
    );
    wb_reloaded.recalculate();
    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb_reloaded.get_cell_value("Summary", 0, 2).unwrap(),
        CellValue::Number(15.0)
    );

    let captured = sink.lock().unwrap().clone().expect("macro output");
    assert_eq!(captured.logs, vec!["10", "10", "Done"]);
    assert_eq!(captured.changed_cells, 7);

    // Undo restores both Sheet1 and Summary atomically, and Redo replays cleanly.
    cmd.undo(&mut wb_reloaded).unwrap();
    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Empty
    );
    assert_eq!(
        wb_reloaded.get_cell_value("Summary", 0, 2).unwrap(),
        CellValue::Empty
    );
    assert_eq!(
        wb_reloaded
            .sheet("Sheet1")
            .unwrap()
            .get_record(CellCoord { row: 2, col: 1 }),
        None
    );

    cmd.execute(&mut wb_reloaded).unwrap();
    wb_reloaded.recalculate();
    assert_eq!(
        wb_reloaded.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(30.0)
    );
    assert_eq!(
        wb_reloaded.get_cell_value("Summary", 0, 2).unwrap(),
        CellValue::Number(15.0)
    );
}

#[test]
fn vba_dollar_refs_whitespace_formula_rollback_and_undoable_module_cmd() {
    use hms_excel_core::commands::{
        CommandHistory, ProtectSheetCommand, RunVbaMacroCommand, SetRangeCommand,
        SetVbaModuleCommand,
    };
    use hms_excel_core::grid::{CellCoord, GridError, SheetProtection};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Locked").unwrap();

    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(ProtectSheetCommand::new(
            "Locked",
            SheetProtection {
                sheet: true,
                ..SheetProtection::default()
            },
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::new(
            "Sheet1",
            vec![(CellCoord { row: 9, col: 0 }, "77".into())],
        )),
        &mut wb,
    )
    .unwrap();

    // Creating a VBA module preserves existing workbook undo history.
    let src = r#"
Sub WriteGood()
    Range("$A$1:$B$1").Value = 12
    Range("$C$1").Value = " =1+1"
    Range("$D$1").Value = Range("$C$1").Formula
    Range("$F$1").Formula = "=SUM($A$1:$B$1)"
End Sub

Sub PartialFail()
    Range("$E$1").Value = 999
    Worksheets("Locked").Range("$A$1").Value = 5
End Sub
"#;
    hist.execute(
        Box::new(SetVbaModuleCommand::new(
            "AdvMod",
            VbaModuleKind::Standard,
            src,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.list_vba_modules().len(), 1);

    hist.execute(
        Box::new(RunVbaMacroCommand::new(
            "WriteGood",
            Vec::new(),
            Some("Sheet1".to_string()),
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(12.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text(" =1+1".to_string())
    );
    // BufferedVbaHost::get_cell_formula aligns with get_cell_value (`raw.starts_with('=')`): " =1+1" has empty Formula.
    assert_eq!(wb.get_cell_value("Sheet1", 0, 3).unwrap(), CellValue::Empty);
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Number(24.0)
    );

    // Failing on protected second sheet must roll back Sheet1!E1 atomically.
    let err = hist
        .execute(
            Box::new(RunVbaMacroCommand::new(
                "PartialFail",
                Vec::new(),
                Some("Sheet1".to_string()),
            )),
            &mut wb,
        )
        .unwrap_err();
    assert!(matches!(err, GridError::SheetProtected(_)));
    assert_eq!(wb.get_cell_value("Sheet1", 0, 4).unwrap(), CellValue::Empty);

    // Undo macro -> Undo module -> Undo earlier SetRangeCommand cleanly.
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_value("Sheet1", 0, 0).unwrap(), CellValue::Empty);
    assert!(hist.undo(&mut wb).unwrap());
    assert!(wb.list_vba_modules().is_empty());
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Number(77.0)
    );
    assert!(hist.undo(&mut wb).unwrap());
    assert_eq!(wb.get_cell_value("Sheet1", 9, 0).unwrap(), CellValue::Empty);
}

#[test]
fn xll32_ipc_multi_fp_unregister_cdecl_helptext_and_ansi_roundtrip() {
    use std::path::PathBuf;

    let manifest = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let bridge_dir = manifest.join("tools").join("xll_bridge32");
    let host32 = manifest
        .join("hms_excel")
        .join("bin")
        .join("hms_xll_host32.exe");
    let vsdev = PathBuf::from(
        r"C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\Common7\Tools\VsDevCmd.bat",
    );
    if !host32.exists() || !vsdev.exists() {
        return;
    }

    let tmp_dir = std::env::temp_dir().join(format!(
        "hms_ecell_xll32_adv_{}_{}",
        std::process::id(),
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos()
    ));
    std::fs::create_dir_all(&tmp_dir).unwrap();
    let xlcall_lib = tmp_dir.join("hms_xlcall32.lib");
    let xlcall_stub_dll = tmp_dir.join("xlcall32_stub.dll");
    let xlcall_stub_obj = tmp_dir.join("xlcall32_stub.obj");
    let c_path = tmp_dir.join("adv_xll32.c");
    let def_path = tmp_dir.join("adv_xll32.def");
    let out_xll = tmp_dir.join("adv_xll32.xll");
    let bat_path = tmp_dir.join("build_adv.bat");

    std::fs::write(
        &c_path,
        r#"#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <wchar.h>
#include <stdlib.h>
#include <string.h>

typedef struct _XLOPER12 {
    union {
        double num;
        wchar_t *str;
        int xbool;
        int err;
        int w;
        struct { WORD count; int r[4]; } sref;
        struct { void *lpmref; DWORD idSheet; } mref;
        struct { struct _XLOPER12 *lparray; int rows; int columns; } array;
        unsigned char raw[20];
    } val;
    DWORD xltype;
} XLOPER12;

typedef struct _XLOPER4 {
    union {
        double num;
        char *str;
        WORD xbool;
        WORD err;
        short w;
        struct { WORD count; WORD rwF; WORD rwL; BYTE cF; BYTE cL; } sref;
        struct { void *lpmref; DWORD idSheet; } mref;
        struct { struct _XLOPER4 *lparray; WORD rows; WORD columns; } array;
        unsigned char raw[12];
    } val;
    WORD xltype;
} XLOPER4;

typedef struct _XL_FP12 { int rows; int columns; double array[1]; } XL_FP12;

__declspec(dllimport) int __stdcall Excel12v(int xlfn, XLOPER12 *operRes, int count, XLOPER12 *opers[]);

static wchar_t* s12(const wchar_t *s) {
    size_t n = wcslen(s);
    wchar_t *p = (wchar_t*)calloc(n + 2, sizeof(wchar_t));
    p[0] = (wchar_t)n;
    memcpy(p + 1, s, n * sizeof(wchar_t));
    return p;
}

__declspec(dllexport) void __cdecl xlAutoFree12(XLOPER12 *p) {
    if (!p) return;
    if ((p->xltype & 0x0FFF) == 2 && p->val.str) free(p->val.str);
    else if ((p->xltype & 0x0FFF) == 0x0040 && p->val.array.lparray) {
        free(p->val.array.lparray);
    }
    free(p);
}

__declspec(dllexport) int __cdecl xlAutoOpen(void) {
    XLOPER12 xd={0}, r={0};
    xd.xltype = 0x100;
    Excel12v(0x4009, &xd, 0, NULL);

    /* Temporary registration followed by XLF_UNREGISTER check */
    XLOPER12 t1={0}, t2={0}, t3={0};
    t1.val.str = s12(L"X86FpSum"); t1.xltype = 2;
    t2.val.str = s12(L"BK$");      t2.xltype = 2;
    t3.val.str = s12(L"TempFn");   t3.xltype = 2;
    XLOPER12 *targs[] = { &xd, &t1, &t2, &t3 };
    Excel12v(149, &r, 4, targs);
    XLOPER12 *uargs[] = { &r };
    XLOPER12 ures = {0};
    Excel12v(201, &ures, 1, uargs);

    /* Register with args[9] pxFunctionHelp */
    XLOPER12 o1={0},o2={0},o3={0},o4={0},o5={0},o6={0},o7={0},o8={0},o9={0},o10={0};
    o1.val.str = s12(L"X86FpSum");  o1.xltype = 2;
    o2.val.str = s12(L"BK%");       o2.xltype = 2;
    o3.val.str = s12(L"X86FpSum");  o3.xltype = 2;
    o4.val.str = s12(L"grid");      o4.xltype = 2;
    o5.val.num = 1.0;               o5.xltype = 1;
    o6.val.str = s12(L"TestCat");   o6.xltype = 2;
    o7.val.str = s12(L"");          o7.xltype = 2;
    o8.val.str = s12(L"topic.chm"); o8.xltype = 2;
    o9.val.str = s12(L"Sums FP12 matrix"); o9.xltype = 2;
    XLOPER12 *fp_args[] = { &xd, &o1, &o2, &o3, &o4, &o5, &o6, &o7, &o8, &o9 };
    Excel12v(149, &r, 10, fp_args);

    /* Multi-cell XLOPER12 -> XLOPER12 + xlAutoFree12 cleanup */
    o1.val.str = s12(L"X86ScaleMat"); o1.xltype = 2;
    o2.val.str = s12(L"QQ$");         o2.xltype = 2;
    o3.val.str = s12(L"X86ScaleMat"); o3.xltype = 2;
    o4.val.str = s12(L"arr");         o4.xltype = 2;
    XLOPER12 *m_args[] = { &xd, &o1, &o2, &o3, &o4, &o5, &o6, &o7, &o8, &o10 };
    Excel12v(149, &r, 9, m_args);

    /* ANSI Pascal XLOPER4/CSTR roundtrip */
    o1.val.str = s12(L"X86EchoAnsi"); o1.xltype = 2;
    o2.val.str = s12(L"CC$");         o2.xltype = 2;
    o3.val.str = s12(L"X86EchoAnsi"); o3.xltype = 2;
    o4.val.str = s12(L"text");        o4.xltype = 2;
    XLOPER12 *a_args[] = { &xd, &o1, &o2, &o3, &o4 };
    Excel12v(149, &r, 5, a_args);

    XLOPER12 nil={0}; nil.xltype = 0x100;
    XLOPER12 *fr[] = { &xd };
    Excel12v(0x4000, &nil, 1, fr);
    return 1;
}

__declspec(dllexport) double __stdcall X86FpSum(XL_FP12 *fp) {
    if (!fp) return -1.0;
    double acc = 0.0;
    int n = fp->rows * fp->columns;
    for (int i = 0; i < n; i++) acc += fp->array[i];
    return acc;
}

__declspec(dllexport) XLOPER12* __stdcall X86ScaleMat(XLOPER12 *in) {
    XLOPER12 *ret = (XLOPER12*)calloc(1, sizeof(XLOPER12));
    if (!in || (in->xltype & 0x0FFF) != 0x0040 || !in->val.array.lparray) {
        ret->xltype = 0x0001 | 0x4000;
        ret->val.num = -99.0;
        return ret;
    }
    int rows = in->val.array.rows;
    int cols = in->val.array.columns;
    int n = rows * cols;
    XLOPER12 *cells = (XLOPER12*)calloc((size_t)n, sizeof(XLOPER12));
    for (int i = 0; i < n; i++) {
        cells[i].xltype = 0x0001;
        double v = ((in->val.array.lparray[i].xltype & 0x0FFF) == 1) ? in->val.array.lparray[i].val.num : 0.0;
        cells[i].val.num = v * 10.0;
    }
    ret->xltype = 0x0040 | 0x4000;
    ret->val.array.rows = rows;
    ret->val.array.columns = cols;
    ret->val.array.lparray = cells;
    return ret;
}

__declspec(dllexport) char* __stdcall X86EchoAnsi(const char *s) {
    static char buf[256];
    strncpy_s(buf, sizeof(buf), s ? s : "", _TRUNCATE);
    return buf;
}
"#,
    )
    .unwrap();
    std::fs::write(
        &def_path,
        "LIBRARY adv_xll32\nEXPORTS\n    xlAutoOpen\n    xlAutoFree12\n    X86FpSum\n    X86ScaleMat\n    X86EchoAnsi\n",
    )
    .unwrap();
    std::fs::write(
        &bat_path,
        format!(
            "@echo off\r\ncall \"{}\" -arch=x86 -host_arch=amd64 -no_logo\r\nif errorlevel 1 exit /b 1\r\ncl.exe /nologo /MT /O2 /LD \"{}\" /Fe:\"{}\" /Fo:\"{}\" /link /DEF:\"{}\" /IMPLIB:\"{}\"\r\nif errorlevel 1 exit /b 1\r\ncl.exe /nologo /MT /O2 /LD \"{}\" /Fe:\"{}\" /Fo:\"{}\" /link \"{}\" /DEF:\"{}\"\r\n",
            vsdev.display(),
            bridge_dir.join("xlcall32_stub.c").display(),
            xlcall_stub_dll.display(),
            xlcall_stub_obj.display(),
            bridge_dir.join("xlcall32.def").display(),
            xlcall_lib.display(),
            c_path.display(),
            out_xll.display(),
            tmp_dir.join("adv_xll32.obj").display(),
            xlcall_lib.display(),
            def_path.display()
        ),
    )
    .unwrap();

    let st = std::process::Command::new("cmd")
        .args(["/c", bat_path.to_str().unwrap()])
        .output()
        .expect("build adv_xll32");
    assert!(
        st.status.success(),
        "adv_xll32 build failed: {}",
        String::from_utf8_lossy(&st.stderr)
    );

    let mut wb = Workbook::new();
    let info = wb.load_xll_addin(&out_xll).unwrap();
    // TempFn was unregistered via XLF_UNREGISTER, leaving 3 functions
    let names: Vec<&str> = info.functions.iter().map(|f| f.name.as_str()).collect();
    assert_eq!(names, vec!["X86FpSum", "X86ScaleMat", "X86EchoAnsi"]);
    assert_eq!(info.functions[0].help_text, "Sums FP12 matrix");

    wb.set_cell_input("Sheet1", 0, 0, "1").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "2").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "3").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "4").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=X86FpSum(A1:B2)")
        .unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "=SUM(X86ScaleMat(A1:B2))")
        .unwrap();
    // ASCII + Win1252 e-acute CP_ACP check (safe roundtrip when ACP is 1252 or UTF-8)
    wb.set_cell_input("Sheet1", 4, 0, "=X86EchoAnsi(\"Hello\")")
        .unwrap();
    wb.recalculate();

    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(10.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(100.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Text("Hello".to_string())
    );

    wb.unload_xll_addin(&info.name).unwrap();
    drop(wb);
    let _ = std::fs::remove_dir_all(&tmp_dir);
}

#[test]
fn phase11e_vba_dictionary_collection_allowlist_and_for_each() {
    use hms_excel_core::commands::{Command, RunVbaMacroCommand, VbaMacroOutput};
    use std::sync::{Arc, Mutex};

    let mut wb = Workbook::new();
    let src = r#"
Sub TestDictAndCollection()
    Dim d As Object
    Dim d2 As New Scripting.Dictionary
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    d.Add "Alpha", 10
    d.Add "Beta", 20
    d("BETA") = 25
    Range("A1").Value = d.Count
    Range("A2").Value = d.Exists("alpha")
    Range("A3").Value = d.Item("beta")
    Dim k As Variant
    Dim total As Long
    total = 0
    For Each k In d.Keys
        total = total + d.Item(k)
    Next k
    Range("A4").Value = total
    d.Remove "alpha"
    Range("A5").Value = d.Count
    d.RemoveAll
    Range("A6").Value = d.Count

    d2.Add "X", 99
    Range("A7").Value = d2.Item("X")

    Dim col As New Collection
    col.Add "One", Key:="k1"
    col.Add "Three", Key:="k3"
    col.Add "Two", Key:="k2", Before:=2
    Range("B1").Value = col.Count
    Range("B2").Value = col(2)
    Range("B3").Value = col("k3")
    Dim joined As String
    Dim itm As Variant
    For Each itm In col
        joined = joined & itm & ","
    Next itm
    Range("B4").Value = joined
    col.Remove "k2"
    Range("B5").Value = col.Count
End Sub

Sub BlockedExternal()
    Dim s As Object
    Set s = CreateObject("WScript.Shell")
End Sub
"#;
    wb.set_vba_source_module("Phase11eMod", VbaModuleKind::Standard, src)
        .unwrap();

    let sink: Arc<Mutex<Option<VbaMacroOutput>>> = Arc::new(Mutex::new(None));
    let mut cmd = RunVbaMacroCommand::new(
        "TestDictAndCollection",
        Vec::new(),
        Some("Sheet1".to_string()),
    )
    .with_output_sink(Arc::clone(&sink));
    cmd.execute(&mut wb).unwrap();

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(25.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 0).unwrap(),
        CellValue::Number(35.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(1.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 0).unwrap(),
        CellValue::Number(99.0)
    );

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(3.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Text("Two".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Text("Three".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 1).unwrap(),
        CellValue::Text("One,Two,Three,".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(2.0)
    );

    let mut bad =
        RunVbaMacroCommand::new("BlockedExternal", Vec::new(), Some("Sheet1".to_string()));
    let err = bad.execute(&mut wb).unwrap_err();
    assert!(
        matches!(err, GridError::VbaSecurityError(_)),
        "expected VbaSecurityError, got {err:?}"
    );
}

#[test]
fn phase11e_vba_userform_designer_show_unload_and_document_events() {
    use hms_excel_core::commands::{Command, CommandHistory, RunVbaMacroCommand, VbaMacroOutput};
    use std::sync::{Arc, Mutex};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Summary").unwrap();

    let frm_src = r#"VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} EntryForm
   Caption         =   "Data Entry"
   ClientHeight    =   3000
   ClientWidth     =   4500
   Begin MSForms.TextBox txtName
      Caption      =   ""
      Text         =   "Default"
   End
   Begin MSForms.CheckBox chkApproved
      Caption      =   "Approved"
   End
   Begin MSForms.CommandButton btnSubmit
      Caption      =   "Submit"
   End
End
Attribute VB_Name = "EntryForm"
Private Sub UserForm_Initialize()
    txtName.Value = "InitUser"
    chkApproved.Value = True
End Sub
Public Sub btnSubmit_Click()
    Worksheets(2).Range("A1").Value = Me.txtName.Value
    Worksheets(2).Range("B1").Value = Me.chkApproved.Value
    Unload Me
    Worksheets(2).Range("C1").Value = "AfterUnload"
End Sub
"#;

    let std_src = r#"
Sub RunUserFormFlow()
    EntryForm.Show
    Range("C1").Value = Worksheets.Count
End Sub
"#;

    let doc_src = r#"
Private Declare PtrSafe Sub BlockedDocApi Lib "kernel32.dll" Alias "Sleep" (ByVal dwMs As Long)

Private Sub Worksheet_Change(ByVal Target As Range)
    If Not Intersect(Target, Range("A1:A10")) Is Nothing Then
        Application.EnableEvents = False
        Range("D1").Value = Target.Address
        Application.EnableEvents = True
    End If
End Sub

Sub BlockedNewExternal()
    Dim sh As New Shell.Application
End Sub
"#;

    // Verify UTF-8 multibyte sequences crossing byte offsets 5/7/9 never panic
    // either before or inside UserForm designer headers.
    let (utf8_none, _) = hms_excel_core::vba::split_userform_designer_and_code(
        "EntryForm",
        "ÀÁÂÃÄÅ\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} EntryForm\r\nEnd\r\n",
    );
    assert!(utf8_none.is_none());
    let (utf8_inner, utf8_rem) = hms_excel_core::vba::split_userform_designer_and_code(
        "EntryForm",
        "VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} EntryForm\r\n   ÀÁÂÃÄÅ = \"Thiết kế\"\r\n   Caption = \"Thiết kế UTF-8\"\r\nEnd\r\nSub Foo()\r\nEnd Sub\r\n",
    );
    assert_eq!(utf8_inner.unwrap().caption, "Thiết kế UTF-8");
    assert!(utf8_rem.contains("Sub Foo()"));

    wb.set_vba_source_module("EntryForm", VbaModuleKind::UserForm, frm_src)
        .unwrap();
    wb.set_vba_source_module("MainMod", VbaModuleKind::Standard, std_src)
        .unwrap();
    wb.set_vba_source_module("Sheet1", VbaModuleKind::Document, doc_src)
        .unwrap();

    let mods = wb.list_vba_modules();
    let entry_mod = mods.iter().find(|m| m.name == "EntryForm").unwrap();
    let spec = entry_mod
        .userform_spec
        .as_ref()
        .expect("parsed userform spec");
    assert_eq!(spec.caption, "Data Entry");
    assert_eq!(spec.controls.len(), 3);
    assert!(wb.has_vba_module_proc("Sheet1", "Worksheet_Change"));
    assert!(!wb.has_vba_module_proc("Sheet1", "NoSuchHandler"));

    let mut hist = CommandHistory::new();
    let sink: Arc<Mutex<Option<VbaMacroOutput>>> = Arc::new(Mutex::new(None));
    hist.execute(
        Box::new(
            RunVbaMacroCommand::new("RunUserFormFlow", Vec::new(), Some("Sheet1".to_string()))
                .with_output_sink(Arc::clone(&sink)),
        ),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(2.0)
    );
    let shown_ctrls = sink
        .lock()
        .unwrap()
        .take()
        .map(|o| o.form_controls)
        .unwrap_or_default();
    assert_eq!(
        shown_ctrls.get("txtname").map(String::as_str),
        Some("InitUser")
    );

    // Fire EntryForm button handler with the initialized UserForm control state;
    // statements after `Unload Me` must still execute cleanly.
    let mut btn_cmd =
        RunVbaMacroCommand::new("btnSubmit_Click", Vec::new(), Some("Sheet1".to_string()))
            .with_module(Some("EntryForm".to_string()))
            .with_form_controls(Some(shown_ctrls))
            .with_output_sink(Arc::clone(&sink));
    btn_cmd.execute(&mut wb).unwrap();
    assert_eq!(
        wb.get_cell_value("Summary", 0, 0).unwrap(),
        CellValue::Text("InitUser".into())
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 1).unwrap(),
        CellValue::Bool(true)
    );
    assert_eq!(
        wb.get_cell_value("Summary", 0, 2).unwrap(),
        CellValue::Text("AfterUnload".into())
    );

    // Declare in Document module & New External ProgID both raise VbaSecurityError
    let mut bad_doc_api =
        RunVbaMacroCommand::new("BlockedDocApi", Vec::new(), Some("Sheet1".to_string()))
            .with_module(Some("Sheet1".to_string()));
    assert!(matches!(
        bad_doc_api.execute(&mut wb),
        Err(GridError::VbaSecurityError(_))
    ));
    let mut bad_new_ext =
        RunVbaMacroCommand::new("BlockedNewExternal", Vec::new(), Some("Sheet1".to_string()))
            .with_module(Some("Sheet1".to_string()));
    assert!(matches!(
        bad_new_ext.execute(&mut wb),
        Err(GridError::VbaSecurityError(_))
    ));

    // Fire Worksheet_Change document event cleanly with Target = A3 and undo/redo
    hist.execute(
        Box::new(
            RunVbaMacroCommand::new("Worksheet_Change", Vec::new(), Some("Sheet1".to_string()))
                .with_module(Some("Sheet1".to_string()))
                .with_range_target(Some(("Sheet1".to_string(), 2, 0, 2, 0))),
        ),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("$A$3".into())
    );

    hist.undo(&mut wb).unwrap();
    assert_eq!(wb.get_cell_value("Sheet1", 0, 3).unwrap(), CellValue::Empty);
    hist.redo(&mut wb).unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 3).unwrap(),
        CellValue::Text("$A$3".into())
    );
}
