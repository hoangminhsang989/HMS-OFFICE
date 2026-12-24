use std::fs;
use std::process::Command;
use std::time::{SystemTime, UNIX_EPOCH};

use hms_excel_core::commands::{
    CommandHistory, CreateTableCommand, SetRangeCommand, UpdateTableCommand,
};
use hms_excel_core::formula::eval::EvalContext;
use hms_excel_core::grid::{
    CalcMode, CellCoord, CellValue, ExcelError, TotalsCalculation, Workbook,
};
use hms_excel_core::ooxml::{read_xlsx_bytes, write_xlsx_bytes};
use hms_excel_core::vba::{CompiledVbaProject, VbaModuleKind};
use hms_excel_core::xll::XllHost;
use hms_excel_core::MAX_ROWS;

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

#[test]
fn test_sync_and_send_bounds() {
    fn assert_send_sync<T: Send + Sync>() {}
    assert_send_sync::<Workbook>();
    assert_send_sync::<CompiledVbaProject>();
    assert_send_sync::<XllHost>();
    assert_send_sync::<EvalContext<'static>>();
}

#[test]
fn test_deep_dependency_chain_zero_stack_overflow_on_1mb_stack() {
    let handle = std::thread::Builder::new()
        .name("deep_chain_1mb".into())
        .stack_size(1024 * 1024)
        .spawn(|| {
            const CHAIN_LEN: u32 = 120_000;
            let mut wb = Workbook::new();
            let mut entries: Vec<(u32, u16, String)> = Vec::with_capacity(CHAIN_LEN as usize);
            entries.push((0, 0, "1".to_string()));
            for r in 1..CHAIN_LEN {
                entries.push((r, 0, format!("=A{}+1", r)));
            }
            wb.set_cells_bulk("Sheet1", &entries).unwrap();
            wb.recalculate();

            assert_eq!(
                wb.get_cell_value("Sheet1", CHAIN_LEN - 1, 0).unwrap(),
                CellValue::Number(CHAIN_LEN as f64)
            );
            assert_eq!(wb.formula_cell_count(), (CHAIN_LEN - 1) as usize);
            assert_eq!(wb.last_eval_cell_count(), (CHAIN_LEN - 1) as usize);
        })
        .expect("spawn 1MB thread");

    handle
        .join()
        .expect("deep dependency chain must not overflow 1MB stack");
}

#[test]
fn test_parallel_vs_sequential_parity_complex_workbook_vba_xll_spills_cycles() {
    let tmp_dir = unique_tmp_dir("par_xll");
    let rs_path = tmp_dir.join("par_test_xll.rs");
    let xll_path = tmp_dir.join("par_test_xll.xll");

    let xll_src = r#"
use std::ffi::c_void;
use std::sync::atomic::{AtomicUsize, Ordering};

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
static NTS_INFLIGHT: AtomicUsize = AtomicUsize::new(0);
static NTS_MAX_INFLIGHT: AtomicUsize = AtomicUsize::new(0);
static NTS_CALL_COUNT: AtomicUsize = AtomicUsize::new(0);
static TS_CALL_COUNT: AtomicUsize = AtomicUsize::new(0);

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
    let (p4, l4, mut o4) = make_xlstr12("x");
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
    let ok = reg(&mut x_dll, "XllSafeDouble", "BB$")
        && reg(&mut x_dll, "XllUnsafeTriple", "BB");
    let mut f = XlOper12 { val: XlVal12 { w: 0 }, xltype: XLTYPE_NIL };
    excel12(XL_FREE, &mut f, &mut [&mut x_dll]);
    if ok { 1 } else { 0 }
}

#[no_mangle]
pub extern "C" fn XllSafeDouble(x: f64) -> f64 {
    TS_CALL_COUNT.fetch_add(1, Ordering::Relaxed);
    x * 2.0 + 1.0
}

#[no_mangle]
pub extern "C" fn XllUnsafeTriple(x: f64) -> f64 {
    let cur = NTS_INFLIGHT.fetch_add(1, Ordering::SeqCst) + 1;
    NTS_MAX_INFLIGHT.fetch_max(cur, Ordering::SeqCst);
    NTS_CALL_COUNT.fetch_add(1, Ordering::SeqCst);
    let out = x * 3.0 + 2.0;
    NTS_INFLIGHT.fetch_sub(1, Ordering::SeqCst);
    out
}

#[no_mangle]
pub extern "C" fn QueryMaxNtsInflight() -> usize {
    NTS_MAX_INFLIGHT.load(Ordering::SeqCst)
}

#[no_mangle]
pub extern "C" fn QueryCallCounts() -> u64 {
    ((TS_CALL_COUNT.load(Ordering::Relaxed) as u64) << 32)
        | (NTS_CALL_COUNT.load(Ordering::Relaxed) as u64)
}
"#;
    fs::write(&rs_path, xll_src).unwrap();
    let status = Command::new("rustc")
        .arg("--crate-type")
        .arg("cdylib")
        .arg("-O")
        .arg("-o")
        .arg(&xll_path)
        .arg(&rs_path)
        .status()
        .expect("compile xll");
    assert!(status.success(), "rustc xll build failed");

    let build_wb = |parallel: bool| -> Workbook {
        let mut wb = Workbook::new();
        wb.set_calc_mode(CalcMode::Manual);
        wb.set_parallel_recalc(parallel);
        wb.set_parallel_recalc_threshold(16);
        wb.add_sheet_direct("Data").unwrap();
        wb.set_vba_source_module(
            "Module1",
            VbaModuleKind::Standard,
            r#"
Public Function VbaMix(ByVal x As Double, ByVal y As Double) As Double
    Dim i As Long
    Dim acc As Double
    acc = x * 1.5 + y
    For i = 1 To 3
        acc = acc + i
    Next i
    VbaMix = acc
End Function
"#,
        )
        .unwrap();
        wb.load_xll_addin(&xll_path).unwrap();
        wb.set_defined_name_direct(hms_excel_core::grid::DefinedName {
            name: "ScaleLam".into(),
            scope: None,
            formula_or_ref: "=LAMBDA(v, v * 10 + 5)".into(),
            comment: String::new(),
            hidden: false,
        })
        .unwrap();

        let mut data_entries = Vec::new();
        let mut sheet1_entries = Vec::new();
        for r in 0..300u32 {
            data_entries.push((r, 0, format!("{}", r + 1)));
            sheet1_entries.push((r, 0, format!("=Data!A{}*2", r + 1)));
            sheet1_entries.push((r, 1, format!("=ScaleLam(A{})", r + 1)));
            sheet1_entries.push((r, 2, format!("=VbaMix(A{}, B{})", r + 1, r + 1)));
            sheet1_entries.push((r, 3, format!("=XllSafeDouble(C{})", r + 1)));
            sheet1_entries.push((r, 4, format!("=XllUnsafeTriple(D{})", r + 1)));
            sheet1_entries.push((r, 5, format!("=INDIRECT(\"Sheet1!E\" & {})", r + 1)));
        }
        // Dynamic spill + blocker + downstream spill ref
        sheet1_entries.push((0, 7, "=SEQUENCE(4,1,10,5)".to_string()));
        sheet1_entries.push((0, 8, "=SUM(H1#)".to_string()));
        // Blocked spill
        sheet1_entries.push((10, 7, "=SEQUENCE(3,1,1,1)".to_string()));
        sheet1_entries.push((11, 7, "999".to_string()));
        // Cycle
        sheet1_entries.push((20, 7, "=H22+1".to_string()));
        sheet1_entries.push((21, 7, "=H21+1".to_string()));
        // Downstream of cycle
        sheet1_entries.push((22, 7, "=IFERROR(H21, -77)".to_string()));

        wb.set_cells_bulk("Data", &data_entries).unwrap();
        wb.set_cells_bulk("Sheet1", &sheet1_entries).unwrap();
        wb.recalculate();
        wb
    };

    let wb_seq = build_wb(false);
    let wb_par = build_wb(true);

    assert!(!wb_seq.is_parallel_recalc_enabled());
    assert!(wb_par.is_parallel_recalc_enabled());
    assert_eq!(wb_seq.last_recalc_threads(), 1);
    assert!(wb_par.last_recalc_threads() >= 1);
    assert_eq!(wb_seq.formula_cell_count(), wb_par.formula_cell_count());
    assert_eq!(wb_seq.last_eval_cell_count(), wb_par.last_eval_cell_count());

    for r in 0..300u32 {
        for c in 0..6u16 {
            assert_eq!(
                wb_par.get_cell_value("Sheet1", r, c).unwrap(),
                wb_seq.get_cell_value("Sheet1", r, c).unwrap(),
                "parity mismatch at ({r}, {c})"
            );
        }
    }
    for r in 0..4u32 {
        assert_eq!(
            wb_par.get_cell_value("Sheet1", r, 7).unwrap(),
            wb_seq.get_cell_value("Sheet1", r, 7).unwrap()
        );
    }
    assert_eq!(
        wb_par.get_cell_value("Sheet1", 0, 8).unwrap(),
        CellValue::Number(70.0)
    );
    assert_eq!(
        wb_par.get_cell_value("Sheet1", 10, 7).unwrap(),
        CellValue::Error(ExcelError::Spill)
    );
    // P49-T01/T02: Real Excel 16 non-iterative circular ref loaded via bulk insert (`H21 = H22+1`,
    // `H22 = H21+1`, both initially `Empty`) aborts to `0.0`, so `H23 = IFERROR(H21, -77)` yields
    // `0.0` while `has_circular_ref("Sheet1", 20, 7)` remains `true` and `wb_par == wb_seq`.
    assert_eq!(
        wb_par.get_cell_value("Sheet1", 20, 7).unwrap(),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb_par.get_cell_value("Sheet1", 20, 7).unwrap(),
        wb_seq.get_cell_value("Sheet1", 20, 7).unwrap()
    );
    assert!(wb_par.has_circular_ref("Sheet1", 20, 7).unwrap());
    assert_eq!(
        wb_par.get_cell_value("Sheet1", 22, 7).unwrap(),
        CellValue::Number(0.0)
    );

    // Inspect compiled XLL concurrency counter via libloading
    unsafe {
        let lib = libloading::Library::new(&xll_path).unwrap();
        let max_fn = lib
            .get::<extern "C" fn() -> usize>(b"QueryMaxNtsInflight\0")
            .unwrap();
        let cnt_fn = lib
            .get::<extern "C" fn() -> u64>(b"QueryCallCounts\0")
            .unwrap();
        assert_eq!(
            max_fn(),
            1,
            "non-thread-safe XLL UDF must never overlap concurrently"
        );
        let packed = cnt_fn();
        let ts = (packed >> 32) as usize;
        let nts = (packed & 0xFFFF_FFFF) as usize;
        assert_eq!(ts, 600);
        assert_eq!(nts, 600);
    }

    // Unload XLL DLL handles held by both workbooks before deleting the temporary directory on Windows.
    drop(wb_seq);
    drop(wb_par);
    let _ = fs::remove_dir_all(&tmp_dir);
}

#[test]
fn test_one_million_formula_cells_bulk_insert_and_parallel_recalc() {
    const N: u32 = 1_000_000;
    let mut wb = Workbook::new();
    wb.set_calc_mode(CalcMode::Manual);
    wb.set_parallel_recalc(true);

    let mut entries: Vec<(u32, u16, String)> = Vec::with_capacity(N as usize + 1);
    entries.push((0, 0, "1".to_string()));
    // 1,000,000 formulas across col 1 (level 0) and col 2 (level 1):
    // 500,000 in B1:B500000 and 500,000 in C1:C500000 depending on B
    for r in 0..500_000u32 {
        entries.push((r, 1, format!("={}+1", r + 1)));
        entries.push((r, 2, format!("=B{}*2", r + 1)));
    }

    let inserted = wb.set_cells_bulk("Sheet1", &entries).unwrap();
    assert_eq!(inserted, N as usize + 1);
    assert_eq!(wb.formula_cell_count(), N as usize);

    wb.recalculate();
    assert_eq!(wb.last_eval_cell_count(), N as usize);
    assert!(wb.last_recalc_ms() >= 0.0);
    assert!(wb.last_recalc_threads() >= 1);

    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Number(4.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 499_999, 1).unwrap(),
        CellValue::Number(500_001.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 499_999, 2).unwrap(),
        CellValue::Number(1_000_002.0)
    );
}

#[test]
fn test_ooxml_half_sheet_row_band_threshold_exact_half_plus_one() {
    // Task 1 review fix: threshold must be MAX_ROWS / 2 + 1 (524_289), NOT 500_000.
    assert_eq!(MAX_ROWS / 2 + 1, 524_289);
    let mut wb = Workbook::new();
    // Set two 500,000-row bands with distinct non-default heights; neither is >= 524_289!
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_heights_range(0, 499_999, Some(30.0))
        .unwrap();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_row_heights_range(500_000, 999_999, Some(40.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "top").unwrap();

    let bytes = write_xlsx_bytes(&wb).unwrap();
    let rt = read_xlsx_bytes(&bytes).unwrap();
    let ws = rt.sheet("Sheet1").unwrap();
    assert!((ws.get_row_height(0).unwrap() - 30.0).abs() < 0.25);
    assert!((ws.get_row_height(499_999).unwrap() - 30.0).abs() < 0.25);
    assert!((ws.get_row_height(500_000).unwrap() - 40.0).abs() < 0.25);
    assert!((ws.get_row_height(999_999).unwrap() - 40.0).abs() < 0.25);
}

#[test]
fn test_command_history_clear_undo_redo_preserves_macro_recorder() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    assert!(!history.is_in_group());

    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![(CellCoord { row: 0, col: 0 }, "initial".to_string())],
            )),
            &mut wb,
        )
        .unwrap();
    history.start_macro_recording();
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![(CellCoord { row: 0, col: 1 }, "42".to_string())],
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![(CellCoord { row: 0, col: 2 }, "99".to_string())],
            )),
            &mut wb,
        )
        .unwrap();
    assert!(history.can_undo());
    history.undo(&mut wb).unwrap();
    assert!(history.can_undo());
    assert!(history.can_redo());
    let recorded_before = history.recorded_macro_actions().len();
    assert!(recorded_before >= 1);

    history.clear_undo_redo();
    assert!(!history.can_undo());
    assert!(!history.can_redo());
    assert!(history.is_macro_recording());
    assert_eq!(history.recorded_macro_actions().len(), recorded_before);
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![(CellCoord { row: 0, col: 3 }, "7".to_string())],
            )),
            &mut wb,
        )
        .unwrap();
    assert!(history.recorded_macro_actions().len() > recorded_before);
}

#[test]
fn test_bulk_insert_table_auto_expand_and_totals_sync() {
    let mut wb = Workbook::new();
    let mut history = CommandHistory::new();
    history
        .execute(
            Box::new(SetRangeCommand::new(
                "Sheet1",
                vec![
                    (CellCoord { row: 0, col: 0 }, "Item".to_string()),
                    (CellCoord { row: 0, col: 1 }, "Qty".to_string()),
                    (CellCoord { row: 0, col: 2 }, "DoubleQty".to_string()),
                    (CellCoord { row: 1, col: 0 }, "Pen".to_string()),
                    (CellCoord { row: 1, col: 1 }, "5".to_string()),
                    (CellCoord { row: 1, col: 2 }, "=B2*2".to_string()),
                    (CellCoord { row: 2, col: 0 }, "Book".to_string()),
                    (CellCoord { row: 2, col: 1 }, "10".to_string()),
                    (CellCoord { row: 2, col: 2 }, "=B3*2".to_string()),
                ],
            )),
            &mut wb,
        )
        .unwrap();
    history
        .execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 2, col: 2 },
                Some("SalesTbl".to_string()),
                true,
                None,
            )),
            &mut wb,
        )
        .unwrap();

    // Auto-expand table on row immediately below via set_cells_bulk
    let count = wb
        .set_cells_bulk(
            "Sheet1",
            &[(3, 0, "Eraser".to_string()), (3, 1, "7".to_string())],
        )
        .unwrap();
    assert_eq!(count, 2);

    let tbl = wb
        .sheet("Sheet1")
        .unwrap()
        .tables()
        .iter()
        .find(|t| t.name == "SalesTbl")
        .expect("SalesTbl exists");
    assert_eq!(
        tbl.range,
        (CellCoord { row: 0, col: 0 }, CellCoord { row: 3, col: 2 })
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 2).unwrap(),
        CellValue::Number(14.0)
    );

    // Enable totals row and update totals cell via set_cells_bulk -> column metadata syncs
    let mut upd = UpdateTableCommand::new("Sheet1", "SalesTbl");
    upd.show_totals = Some(true);
    history.execute(Box::new(upd), &mut wb).unwrap();
    wb.set_cells_bulk(
        "Sheet1",
        &[(4, 1, "=SUBTOTAL(109,SalesTbl[Qty])".to_string())],
    )
    .unwrap();
    wb.recalculate();

    let tbl_after = wb
        .sheet("Sheet1")
        .unwrap()
        .tables()
        .iter()
        .find(|t| t.name == "SalesTbl")
        .expect("SalesTbl exists");
    assert_eq!(
        tbl_after.columns[1].totals_calculation,
        TotalsCalculation::Sum
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(22.0)
    );
}
