use hms_excel_core::format::{format_cell_value, format_text_function_value};
use hms_excel_core::formula::functions::is_builtin_function;
use hms_excel_core::grid::{CellValue, ExcelError, Workbook};
use serde::Deserialize;

#[derive(Deserialize)]
struct FunctionCatalog {
    function_count: usize,
    functions: Vec<FunctionSpec>,
}

#[derive(Deserialize)]
struct FunctionSpec {
    name: String,
    category: String,
}

fn eval_cell(wb: &mut Workbook, sheet: &str, row: u32, col: u16, formula: &str) -> CellValue {
    wb.set_cell_input(sheet, row, col, formula).unwrap();
    wb.recalculate();
    wb.get_cell_value(sheet, row, col).unwrap()
}

fn assert_approx(actual: &CellValue, expected: f64, tol: f64, label: &str) {
    match actual {
        CellValue::Number(v) => {
            assert!(
                (*v - expected).abs() <= tol,
                "{label}: expected {expected} +/- {tol}, got {v}"
            );
        }
        other => panic!("{label}: expected Number({expected}), got {other:?}"),
    }
}

#[test]
fn test_all_456_catalog_functions_registered_and_never_name_error() {
    let raw = include_str!("../../data/excel_spec/worksheet_functions.json");
    let catalog: FunctionCatalog =
        serde_json::from_str(raw).expect("valid worksheet_functions.json");
    assert_eq!(catalog.function_count, 456);
    assert_eq!(catalog.functions.len(), 456);

    let mut missing_builtin = Vec::new();
    let mut name_errors = Vec::new();

    let mut wb = Workbook::new();
    for spec in &catalog.functions {
        let upper = spec.name.to_ascii_uppercase();
        if !is_builtin_function(&upper) {
            missing_builtin.push(format!("{} ({})", spec.name, spec.category));
            continue;
        }
        let formula = format!("={upper}()");
        wb.set_cell_input("Sheet1", 0, 0, &formula).unwrap();
        wb.recalculate();
        let val = wb.get_cell_value("Sheet1", 0, 0).unwrap();
        if matches!(val, CellValue::Error(ExcelError::Name)) {
            name_errors.push(format!("{} ({})", spec.name, spec.category));
        }
    }

    assert!(
        missing_builtin.is_empty(),
        "Missing {} from is_builtin_function: {:?}",
        missing_builtin.len(),
        &missing_builtin[..missing_builtin.len().min(20)]
    );
    assert!(
        name_errors.is_empty(),
        "Functions returned #NAME?: {:?}",
        &name_errors[..name_errors.len().min(20)]
    );
}

#[test]
fn test_database_date_info_web_sanity() {
    let mut wb = Workbook::new();
    // Table A1:C5: Name | Dept | Sales
    let headers = [("Name", "Dept", "Sales")];
    let rows = [
        ("Alice", "Eng", "100"),
        ("Bob", "Sales", "200"),
        ("Carol", "Eng", "300"),
        ("Dave", "Sales", "400"),
    ];
    wb.set_cell_input("Sheet1", 0, 0, headers[0].0).unwrap();
    wb.set_cell_input("Sheet1", 0, 1, headers[0].1).unwrap();
    wb.set_cell_input("Sheet1", 0, 2, headers[0].2).unwrap();
    for (idx, (n, d, s)) in rows.iter().enumerate() {
        let r = (idx + 1) as u32;
        wb.set_cell_input("Sheet1", r, 0, n).unwrap();
        wb.set_cell_input("Sheet1", r, 1, d).unwrap();
        wb.set_cell_input("Sheet1", r, 2, s).unwrap();
    }
    // Criteria E1:F2: Dept=Eng, Sales>150
    wb.set_cell_input("Sheet1", 0, 4, "Dept").unwrap();
    wb.set_cell_input("Sheet1", 1, 4, "Eng").unwrap();
    wb.set_cell_input("Sheet1", 0, 5, "Sales").unwrap();
    wb.set_cell_input("Sheet1", 1, 5, ">150").unwrap();

    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 6, 0, "=DSUM(A1:C5,\"Sales\",E1:F2)"),
        300.0,
        1e-9,
        "DSUM",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 6, 1, "=DAVERAGE(A1:C5,3,E1:E2)"),
        200.0,
        1e-9,
        "DAVERAGE",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 6, 2, "=DCOUNT(A1:C5,\"Sales\",E1:E2)"),
        2.0,
        1e-9,
        "DCOUNT",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 3, "=DGET(A1:C5,\"Name\",E1:F2)"),
        CellValue::Text("Carol".into())
    );

    // Date & Time
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            7,
            0,
            "=DAYS(DATE(2025,3,1),DATE(2025,1,1))",
        ),
        59.0,
        1e-9,
        "DAYS",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            7,
            1,
            "=DAYS360(DATE(2025,1,31),DATE(2025,3,31),FALSE)",
        ),
        60.0,
        1e-9,
        "DAYS360",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 7, 2, "=ISOWEEKNUM(DATE(2025,1,1))"),
        1.0,
        1e-9,
        "ISOWEEKNUM",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            7,
            3,
            "=NETWORKDAYS(DATE(2025,1,6),DATE(2025,1,10))",
        ),
        5.0,
        1e-9,
        "NETWORKDAYS",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            7,
            4,
            "=YEARFRAC(DATE(2025,1,1),DATE(2025,7,1),1)",
        ),
        181.0 / 365.0,
        1e-9,
        "YEARFRAC",
    );

    // Information (row 6 col 0 = A7 has the DSUM formula)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 0, "=ISFORMULA(A7)"),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 1, "=ISFORMULA(A1)"),
        CellValue::Bool(false)
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 8, 2, "=ERROR.TYPE(#DIV/0!)"),
        2.0,
        1e-9,
        "ERROR.TYPE",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 3, "=ISERR(#N/A)"),
        CellValue::Bool(false)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 4, "=ISERR(#DIV/0!)"),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=ISTHAIDIGIT(\"๑๒๓\")"),
        CellValue::Bool(true)
    );

    // Web
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 0, "=ENCODEURL(\"a b&c\")"),
        CellValue::Text("a%20b%26c".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            9,
            1,
            "=FILTERXML(\"<r><x id='1'>ok</x></r>\",\"//x[@id='1']\")"
        ),
        CellValue::Text("ok".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            9,
            2,
            "=WEBSERVICE(\"https://example.com\")"
        ),
        CellValue::Error(ExcelError::Value)
    );
}

#[test]
fn test_math_stats_fin_eng_sanity() {
    let mut wb = Workbook::new();

    // Math & Trig
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 0, "=COMBIN(10,3)"),
        120.0,
        1e-9,
        "COMBIN",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 1, "=GCD(24,36,60)"),
        12.0,
        1e-9,
        "GCD",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 2, "=LCM(4,6,15)"),
        60.0,
        1e-9,
        "LCM",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 3, "=ROMAN(1994)"),
        CellValue::Text("MCMXCIV".into())
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 4, "=ARABIC(\"MCMXCIV\")"),
        1994.0,
        1e-9,
        "ARABIC",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 5, "=BASE(255,16,4)"),
        CellValue::Text("00FF".into())
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 6, "=DECIMAL(\"FF\",16)"),
        255.0,
        1e-9,
        "DECIMAL",
    );

    // SUBTOTAL hidden row exclusion + nested skip
    wb.set_cell_input("Sheet1", 10, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "20").unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 13, 0, "=SUBTOTAL(9,A11:A13)")
        .unwrap();
    wb.set_row_hidden("Sheet1", 11, true).unwrap();
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 14, 0, "=SUBTOTAL(9,A11:A14)"),
        60.0,
        1e-9,
        "SUBTOTAL 9",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 14, 1, "=SUBTOTAL(109,A11:A14)"),
        40.0,
        1e-9,
        "SUBTOTAL 109",
    );

    // Matrix MMULT / MINVERSE / MDETERM
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 0, "=MDETERM({1,2;3,4})"),
        -2.0,
        1e-9,
        "MDETERM",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            1,
            "=INDEX(MMULT({1,2;3,4},{5,6;7,8}),2,2)",
        ),
        50.0,
        1e-9,
        "MMULT",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 2, "=INDEX(MINVERSE({4,7;2,6}),1,1)"),
        0.6,
        1e-9,
        "MINVERSE",
    );

    // Statistical
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 0, "=NORM.S.DIST(0,TRUE)"),
        0.5,
        1e-7,
        "NORM.S.DIST",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 1, "=NORM.S.INV(0.975)"),
        1.9599639845,
        1e-6,
        "NORM.S.INV",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 2, "=T.DIST.2T(2.22813885,10)"),
        0.05,
        1e-5,
        "T.DIST.2T",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 3, "=CHISQ.INV.RT(0.05,5)"),
        11.07049769,
        1e-5,
        "CHISQ.INV.RT",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 4, "=F.INV.RT(0.05,3,10)"),
        3.7082648,
        1e-5,
        "F.INV.RT",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 5, "=GAMMA.DIST(2,3,2,TRUE)"),
        0.080301397,
        1e-6,
        "GAMMA.DIST",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 6, "=BETA.DIST(0.4,2,5,TRUE)"),
        0.76672,
        1e-6,
        "BETA.DIST",
    );

    // Financial
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 3, 0, "=PMT(0.06/12,360,200000)"),
        -1199.10105,
        1e-4,
        "PMT",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 3, 1, "=IRR({-1000,300,420,680})"),
        0.1634056,
        1e-5,
        "IRR",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 3, 2, "=NPV(0.1,300,400,500)"),
        978.96318557,
        1e-6,
        "NPV",
    );

    // Engineering
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 4, 0, "=CONVERT(1,\"mi\",\"km\")"),
        1.609344,
        1e-6,
        "CONVERT",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 4, 1, "=BESSELJ(1.9,2)"),
        0.3299257,
        1e-5,
        "BESSELJ",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 2, "=IMSUM(\"3+4i\",\"1-2i\")"),
        CellValue::Text("4+2i".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 3, "=DEC2HEX(-1,4)"),
        CellValue::Text("FFFFFFFFFF".into())
    );
}

#[test]
fn test_extended_parity_edge_cases() {
    let mut wb = Workbook::new();

    // CELL / INFO / TYPE / N / NA / RTD / STOCKHISTORY / FIELDVALUE
    wb.set_cell_input("Sheet1", 0, 0, "42").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "hello").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, "=CELL(\"address\",A1)"),
        CellValue::Text("$A$1".into())
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 3, "=CELL(\"row\",A1)"),
        1.0,
        1e-9,
        "CELL row",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 4, "=INFO(\"system\")"),
        CellValue::Text("pcdos".into())
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 5, "=TYPE({1,2})"),
        64.0,
        1e-9,
        "TYPE array",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 6, "=N(TRUE)"),
        1.0,
        1e-9,
        "N(TRUE)",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 7, "=NA()"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 8, "=RTD(\"a\",\"b\",\"c\")"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 9, "=STOCKHISTORY(\"MSFT\",TODAY())"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 10, "=FIELDVALUE(\"a\",\"b\")"),
        CellValue::Error(ExcelError::Value)
    );

    // 1904 epoch date parity
    let mut wb1904 = Workbook::new();
    wb1904.set_date_1904(true);
    assert_approx(
        &eval_cell(&mut wb1904, "Sheet1", 0, 0, "=DATE(1904,1,1)"),
        0.0,
        1e-9,
        "1904 epoch",
    );
    assert_approx(
        &eval_cell(
            &mut wb1904,
            "Sheet1",
            0,
            1,
            "=YEARFRAC(DATE(2024,1,1),DATE(2025,1,1),1)",
        ),
        1.0,
        1e-9,
        "1904 YEARFRAC",
    );
    assert_approx(
        &eval_cell(&mut wb1904, "Sheet1", 0, 2, "=ISOWEEKNUM(DATE(2025,1,1))"),
        1.0,
        1e-9,
        "1904 ISOWEEKNUM",
    );

    // AGGREGATE ignoring hidden rows & errors (option 3) + MUNIT + FREQUENCY + MODE.MULT + ETS
    wb.set_cell_input("Sheet1", 20, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 21, 0, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 22, 0, "30").unwrap();
    wb.set_row_hidden("Sheet1", 21, true).unwrap();
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 23, 0, "=AGGREGATE(9,3,A21:A23)"),
        40.0,
        1e-9,
        "AGGREGATE(9,3)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 23, 1, "=INDEX(MUNIT(3),2,2)"),
        1.0,
        1e-9,
        "MUNIT",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            23,
            2,
            "=INDEX(FREQUENCY({1,5,5,9,12},{4,8}),2,1)",
        ),
        2.0,
        1e-9,
        "FREQUENCY",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            23,
            3,
            "=INDEX(MODE.MULT({1,2,2,3,3,4}),2,1)",
        ),
        3.0,
        1e-9,
        "MODE.MULT",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            23,
            4,
            "=FORECAST.ETS(6,{10,12,14,16,18},{1,2,3,4,5},0)",
        ),
        20.0,
        0.25,
        "FORECAST.ETS",
    );

    // Regression / Tests / Financial / Bitwise / Bessel / Complex / SI-Binary CONVERT
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            24,
            0,
            "=INDEX(LINEST({3,5,7},{1,2,3},TRUE,TRUE),1,1)",
        ),
        2.0,
        1e-9,
        "LINEST slope",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 1, "=T.TEST({1,2,3,4},{2,4,5,8},2,1)"),
        0.0373860735,
        1e-6,
        "T.TEST",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 2, "=VDB(2400,300,10,0,1)"),
        480.0,
        1e-6,
        "VDB",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            24,
            3,
            "=COUPNUM(DATE(2025,1,15),DATE(2027,1,15),2,0)",
        ),
        4.0,
        1e-9,
        "COUPNUM",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 4, "=BITAND(13,11)"),
        9.0,
        1e-9,
        "BITAND",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 5, "=ERF(0,1)"),
        0.84270079,
        1e-6,
        "ERF",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 6, "=BESSELK(1.5,2)"),
        0.58365596,
        1e-5,
        "BESSELK",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 24, 7, "=CONVERT(2,\"kibyte\",\"bit\")"),
        16384.0,
        1e-9,
        "CONVERT kibyte->bit",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            24,
            8,
            "=YIELD(DATE(2025,2,15),DATE(2030,11,15),0.0575,96.5,100,2,0)",
        ),
        0.06486535,
        1e-6,
        "YIELD",
    );
    wb.set_cell_input("Sheet1", 25, 0, "=SEQUENCE(2,2,1,1)")
        .unwrap();
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 25, 2, "=SUM(A26#)"),
        10.0,
        1e-9,
        "ANCHORARRAY spill operator #",
    );
}

#[test]
fn test_fix_round1_parity_overflow_and_accuracy_regressions() {
    let mut wb = Workbook::new();

    // Critical #1: extreme FORECAST.ETS timelines & horizons return #NUM! instead of panicking/wrapping
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            0,
            "=FORECAST.ETS(10,{1,2,3},{0,1,1E20})"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            1,
            "=FORECAST.ETS(1E20,{10,12,14},{1,2,3})"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            2,
            "=FORECAST.ETS.CONFINT(1E20,{10,12,14},{1,2,3})"
        ),
        CellValue::Error(ExcelError::Num)
    );

    // Critical #2: WORKDAY i64::MIN / extreme day offsets return #NUM! cleanly
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            3,
            "=WORKDAY(100,-9223372036854775808)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            4,
            "=WORKDAY.INTL(100,9223372036854775000,1)"
        ),
        CellValue::Error(ExcelError::Num)
    );

    // Critical #3: large statistical & financial / Bessel args finish quickly without overflow/hang
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            0,
            "=BINOM.DIST(5000000,10000000,0.5,TRUE)",
        ),
        0.5001261566,
        1e-6,
        "BINOM large",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 1, "=BINOM.INV(100000,0.4,0.75)"),
        40104.0,
        1.0,
        "BINOM.INV large",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            2,
            "=NEGBINOM.DIST(500,1000,0.65,TRUE)",
        ),
        0.09202166835,
        1e-6,
        "NEGBINOM large",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            3,
            "=HYPGEOM.DIST(5000,10000,10000,20000,TRUE)",
        ),
        0.5056416843,
        1e-6,
        "HYPGEOM large",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            4,
            "=CUMIPMT(0.001,1000000,1000,1,500000,0)",
        ),
        -500000.0,
        1e-3,
        "CUMIPMT large",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 5, "=CUMPRINC(0.01,12,1000,2,8,1)"),
        -568.77851345,
        1e-6,
        "CUMPRINC ptype1",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            6,
            "=DB(100000,1000,1000000,500000,12)",
        ),
        0.0,
        1e-9,
        "DB large",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            7,
            "=VDB(100000,1000,1000000,100000,500000,2,FALSE)",
        ),
        45085.1516,
        1e-2,
        "VDB large",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 8, "=BESSELJ(1.5,100000)"),
        0.0,
        1e-12,
        "BESSELJ large n",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 9, "=BESSELJ(1.5,1000000000)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 10, "=BESSELY(1.5,200)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 11, "=BESSELK(1.5,200)"),
        CellValue::Error(ExcelError::Num)
    );

    // Critical #4: CONVERT SI prefixes on volume/area base units (only m2->^2, m3->^3, never ml^3)
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 0, "=CONVERT(1000,\"ml\",\"l\")"),
        1.0,
        1e-9,
        "CONVERT ml->l",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 1, "=CONVERT(1,\"kl\",\"l\")"),
        1000.0,
        1e-9,
        "CONVERT kl->l",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 2, "=CONVERT(1,\"cm2\",\"m2\")"),
        1e-4,
        1e-9,
        "CONVERT cm2->m2",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 3, "=CONVERT(1,\"har\",\"m2\")"),
        10000.0,
        1e-9,
        "CONVERT har->m2",
    );

    // Important #5-#10: finite overflow guards, MINVERSE scaling, EFFECT, ACCRINT, *IFS errors, TAN(PI()/2)
    // Note: Excel 16 literal scanner (0x005bef8f) rejects |dec_exp| >= 309 (e.g. 1E308); use 9E307 / 10^308.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, "=STDEV.S({9E307,-9E307})"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=CEILING(1.5*10^308,10^308)"),
        CellValue::Error(ExcelError::Num)
    );
    // Live Excel 16 requires references for SUBTOTAL (`{9E307,9E307}` -> `#VALUE!`);
    // verify both non-ref rejection AND cell-ref overflow `#NUM!`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, "=SUBTOTAL(9,{9E307,9E307})"),
        CellValue::Error(ExcelError::Value)
    );
    let _ = wb.set_cell_input("Sheet1", 0, 25, "9E307");
    let _ = wb.set_cell_input("Sheet1", 1, 25, "9E307");
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, "=SUBTOTAL(9,Z1:Z2)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            3,
            3,
            "=INDEX(MINVERSE({1E-14,0;0,1E-14}),1,1)",
        ),
        1e14,
        1.0,
        "MINVERSE 1e-14",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 3, 4, "=EFFECT(0.05,4294967296)"),
        0.05127129688978593,
        1e-12,
        "EFFECT huge n",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            3,
            5,
            "=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,10,1),0.06,1000,2,1,TRUE)",
        ),
        45.248618784530386,
        1e-9,
        "ACCRINT TRUE",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            3,
            6,
            "=ACCRINT(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,10,1),0.06,1000,2,1,FALSE)",
        ),
        45.248618784530386,
        1e-9,
        "ACCRINT FALSE",
    );

    wb.set_cell_input("Sheet1", 10, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "=NA()").unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "a").unwrap();
    wb.set_cell_input("Sheet1", 11, 1, "a").unwrap();
    wb.set_cell_input("Sheet1", 12, 1, "b").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            7,
            "=AVERAGEIFS(A11:A13,B11:B13,\"a\")"
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 8, "=MAXIFS(A11:A13,B11:B13,\"a\")"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 9, "=TAN(PI()/2)>1E15"),
        CellValue::Bool(true)
    );

    // Minor #11: COMPLEX, LINEST exact F=#NUM!, FILTERXML mixed/per-parent, 1904 YEARFRAC, AMORDEGRC, DDB, ROMAN, ARABIC, BIN2DEC(Bool)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 0, "=COMPLEX(1E-14,2)"),
        CellValue::Text("0.00000000000001+2i".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            1,
            "=INDEX(LINEST({3,5,7},{1,2,3},TRUE,TRUE),4,1)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            "=FILTERXML(\"<a>hi<b>1</b>there</a>\",\"/a\")"
        ),
        CellValue::Text("hithere".into())
    );
    assert_eq!(eval_cell(&mut wb, "Sheet1", 4, 3, "=INDEX(FILTERXML(\"<r><g><x>a</x><x>b</x></g><g><x>c</x><x>d</x></g></r>\",\"//x[1]\"),2,1)"), CellValue::Text("c".into()));
    assert_eq!(eval_cell(&mut wb, "Sheet1", 4, 4, "=INDEX(FILTERXML(\"<r><g><x>a</x><x>b</x></g><g><x>c</x><x>d</x></g></r>\",\"//x[last()]\"),2,1)"), CellValue::Text("d".into()));
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            5,
            "=AMORDEGRC(2400,DATE(2025,8,19),DATE(2025,12,31),300,1,0.5,1)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            4,
            6,
            "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,5,0.15,1)",
        ),
        158.0,
        1e-9,
        "AMORDEGRC switch",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 4, 7, "=DDB(2400,300,10,0.5,2)"),
        480.0,
        1e-9,
        "DDB 0.5",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 4, 8, "=DDB(2400,300,10,2.5,2)"),
        343.46004134396776,
        1e-9,
        "DDB 2.5",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 9, "=ROMAN(95,1)"),
        CellValue::Text("VC".into())
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 4, 10, "=ARABIC(\"IIV\")"),
        3.0,
        1e-9,
        "ARABIC IIV",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 11, "=BIN2DEC(TRUE)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 12, "=DEC2BIN(TRUE)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 13, "=BIN2DEC(\"TRUE\")"),
        CellValue::Error(ExcelError::Num)
    );

    let mut wb1904 = Workbook::new();
    wb1904.set_date_1904(true);
    assert_approx(
        &eval_cell(
            &mut wb1904,
            "Sheet1",
            0,
            0,
            "=YEARFRAC(DATE(2024,2,29),DATE(2025,2,28),1)",
        ),
        1.0,
        1e-9,
        "1904 leap-to-nonleap YEARFRAC",
    );
}

#[test]
fn test_final_review_stats_precision_large_df_and_bounds() {
    let mut wb = Workbook::new();

    // CHISQ & GAMMA near mean/tails at large a/df (no 1000-iter cutoff, no ln_gamma cancellation)
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 0, "=CHISQ.DIST(500000,1000000,TRUE)"),
        0.0,
        1e-100,
        "CHISQ.DIST(500000, 1e6, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 1, "=CHISQ.DIST(1000000,1000000,TRUE)"),
        0.5001880631966055,
        1e-12,
        "CHISQ.DIST(1e6, 1e6, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 2, "=CHISQ.DIST.RT(1000000,1000000)"),
        0.49981193680339453,
        1e-12,
        "CHISQ.DIST.RT(1e6, 1e6)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 3, "=CHISQ.INV(0.5,1000000)"),
        999999.3333334123,
        1e-5,
        "CHISQ.INV(0.5, 1e6)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 4, "=GAMMA.DIST(500000,500000,1,TRUE)"),
        0.5001880631966055,
        1e-12,
        "GAMMA.DIST(5e5, 5e5, 1, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 5, "=GAMMA.DIST(499000,500000,1,TRUE)"),
        0.0785802919871449,
        1e-12,
        "GAMMA.DIST(499e3, 5e5, 1, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 6, "=GAMMA.DIST(501000,500000,1,TRUE)"),
        0.9212813386138704,
        1e-12,
        "GAMMA.DIST(501e3, 5e5, 1, TRUE)",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            0,
            7,
            "=GAMMA.DIST(500000,500000,1,FALSE)",
        ),
        0.0005641894895161668,
        1e-12,
        "GAMMA.DIST(5e5, 5e5, 1, FALSE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 8, "=GAMMA.INV(1-1e-12,10,2)"),
        100.55982261205966,
        1e-6,
        "GAMMA.INV(1-1e-12, 10, 2)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 9, "=GAMMA.INV(0.5,500000,1)"),
        499999.66666670615,
        1e-5,
        "GAMMA.INV(0.5, 5e5, 1)",
    );

    // Student-t large df parity + Excel df<=1e10 CDF/INV domain bounds + unbounded PDF
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 0, "=T.DIST(1.5,1e10,TRUE)"),
        0.933192798715357,
        1e-12,
        "T.DIST(1.5, 1e10, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 1, "=T.DIST(1.5,1e15,FALSE)"),
        0.12951759566589172,
        1e-12,
        "T.DIST(1.5, 1e15, FALSE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 2, "=T.DIST.2T(1.96,1e10)"),
        0.04999579032416975,
        1e-12,
        "T.DIST.2T(1.96, 1e10)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 3, "=T.DIST.2T(20,1e5)"),
        8.223493910654574e-89,
        1e-99,
        "T.DIST.2T(20, 1e5)",
    );
    // Exact live EXCEL.EXE 16.0.20326.20318 COM oracle parity (`Excel_TInv_Leaf` 0x0145d56c):
    // sqrt((1/z - 1) * df) at df=1e10 yields 1.9599644086169044 (0x3fff5c03a3c5565d).
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 4, "=T.INV.2T(0.05,1e10)"),
        1.9599644086169044,
        1e-15,
        "T.INV.2T(0.05, 1e10) Excel 16 exact",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            11,
            "=T.DIST.2T(T.INV.2T(0.05,1e10),1e10)",
        ),
        0.04999995045734791,
        1e-15,
        "T.INV.2T roundtrip Excel 16 exact",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 5, "=CONFIDENCE.T(0.05,1,1e10+1)"),
        1.9599644085189063e-05,
        1e-19,
        "CONFIDENCE.T(0.05, 1, 1e10+1) Excel 16 exact",
    );
    for (col, formula) in [
        (6, "=T.DIST(1.5,1e15,TRUE)"),
        (7, "=T.DIST.2T(1.96,1e20)"),
        (8, "=T.INV.2T(0.05,1e20)"),
        (9, "=T.DIST(1.5,10^308,TRUE)"),
        (10, "=CONFIDENCE.T(0.05,1,1e15)"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, col, formula),
            CellValue::Error(ExcelError::Num),
            "expected #NUM! for {formula}"
        );
    }

    // F-distribution large df parity, BGRAT/BASYM, and df<=1e10 domain bounds
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 0, "=F.DIST(1.0,1e10,1e10,TRUE)"),
        0.5,
        1e-12,
        "F.DIST(1, 1e10, 1e10, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 1, "=F.DIST(1.0001,1e10,1e10,TRUE)"),
        0.999999712976539,
        1e-10,
        "F.DIST(1.0001, 1e10, 1e10, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 2, "=F.DIST(1.5,1e10,5,TRUE)"),
        0.6487423586760848,
        1e-12,
        "F.DIST(1.5, 1e10, 5, TRUE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 3, "=F.DIST.RT(1.5,5,1e10)"),
        0.18602983371126475,
        1e-12,
        "F.DIST.RT(1.5, 5, 1e10)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 4, "=F.DIST(1.0,1e10,1e10,FALSE)"),
        19947.11401957298,
        1e-7,
        "F.DIST(1, 1e10, 1e10, FALSE)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 5, "=F.INV(0.999999,1e10,5)"),
        387.7123051069228,
        1e-6,
        "F.INV(0.999999, 1e10, 5)",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 6, "=F.INV(0.95,1e10,1e10)"),
        1.000032897613655,
        1e-9,
        "F.INV(0.95, 1e10, 1e10)",
    );
    for (col, formula) in [
        (7, "=F.DIST.RT(2.0,1e15,1e15)"),
        (8, "=F.INV(0.999999,1e12,5)"),
        (9, "=F.INV(0.5,1e12,1e12)"),
        (10, "=F.DIST(2.0,1e10+1,1e10,FALSE)"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, col, formula),
            CellValue::Error(ExcelError::Num),
            "expected #NUM! for {formula}"
        );
    }
}

#[test]
fn pass41_remediation_parity() {
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Alpha 41").unwrap();
    wb.add_sheet_direct("Beta41").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "20").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "30").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "abc").unwrap();

    // P41-T05: Hyphenated/slashed `D-Mon, YYYY` date strings vs no-space comma rejection.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r#"=VALUE("17-May, 2031")"#),
        CellValue::Number(47985.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, r#"=DATEVALUE("17/May, 2031")"#),
        CellValue::Number(47985.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 2, r#"=VALUE("17/May-2031")"#),
        CellValue::Number(47985.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 3, r#"=VALUE("17-May,2031")"#),
        CellValue::Error(ExcelError::Value)
    );

    // P41-T06: `PHONETIC` union / `RefArray` (`#N/A` + lifted `TYPE=64`) vs cross-sheet/array `#VALUE!`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 0, "=PHONETIC((A1,B2))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 1, r#"=PHONETIC(INDIRECT({"A1"}))"#),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            2,
            r#"=TYPE(PHONETIC(INDIRECT({"A1"})))"#
        ),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 3, "=PHONETIC(CHOOSE({1},A1,A2))"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 4, "=PHONETIC((A1,Beta41!A1))"),
        CellValue::Error(ExcelError::Value)
    );

    // P41-T07: `ROW`/`COLUMN` over lifted `EvalValue::Array` (`CHOOSE`/`IF`/`INDEX`) -> `TYPE=64`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 0, "=TYPE(ROW(CHOOSE({1},A2,A3)))"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 1, "=TYPE(COLUMN(CHOOSE({1},A2,B3)))"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 2, "=TYPE(ROW(IF({TRUE},A2,A3)))"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 3, "=TYPE(ROW(INDEX(A2:A4,{2})))"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 4, "=ROW(A2)"),
        CellValue::Number(2.0)
    );

    // P41-T08 + P42-T09 + P45-T09: Cross-sheet `CELL("address", ...)` quotes `[BookName]SheetName!`
    // only when book or sheet requires Excel identifier quoting (`FQuoteSheetBookName` `0x007f93d2`).
    // Unsaved default title on `vi-VN` Office 16 is `"Sổ làm việc1"` (containing spaces -> quoted),
    // while explicit bare unsaved `"Book1"` leaves `CELL("filename") == ""` and omits quotes on `Beta41`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 0, r#"=CELL("address",Beta41!B2)"#),
        CellValue::Text("'[S\u{00f4}\u{0309} la\u{0300}m vi\u{00ea}\u{0323}c1]Beta41'!$B$2".into())
    );
    wb.set_source_path(Some("Book1".to_string()));
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 2, r#"=CELL("filename",A1)"#),
        CellValue::Text(String::new())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 0, r#"=CELL("address",Beta41!B2)"#),
        CellValue::Text("[Book1]Beta41!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 1, r#"=CELL("address",'Alpha 41'!C3)"#),
        CellValue::Text("'[Book1]Alpha 41'!$C$3".into())
    );
    wb.set_source_path(None);

    // P41-T09: Live cell `General` display renders `"-0"` on negative subnormals, while `TEXT()` keeps `"0"`.
    let neg_sub = -0.5_f64.powf(1038.75);
    wb.set_cell_input("Sheet1", 9, 0, "=0-POWER(0.5,1038.75)")
        .unwrap();
    wb.set_cell_input("Sheet1", 9, 1, r#"=TEXT(A10,"General")"#)
        .unwrap();
    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 9, 0).unwrap(), "-0");
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 1).unwrap(),
        CellValue::Text("0".into())
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(neg_sub), "General", 0, false)
            .unwrap()
            .text,
        "-0"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(neg_sub), "0;General", 0, false)
            .unwrap()
            .text,
        "0"
    );
    assert_eq!(
        format_text_function_value(&CellValue::Number(neg_sub), "General", false)
            .unwrap()
            .text,
        "0"
    );
}

#[test]
fn pass42_remediation_parity() {
    let mut wb = Workbook::new();
    wb.set_source_path(Some(r"C:\tmp\p42book.xlsx".to_string()));
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.add_sheet_direct("O'Connor 42").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "42").unwrap(); // A2
    wb.set_cell_input("Sheet1", 2, 0, "84").unwrap(); // A3
    wb.set_cell_input("Sheet1", 10, 0, "=1/0").unwrap(); // A11 (#DIV/0!)
    wb.set_cell_input("Sheet1", 16, 0, "=NA()").unwrap(); // A17 (#N/A)
    wb.set_cell_input("Sheet1", 2, 3, "birch").unwrap(); // D3
    wb.set_cell_input("Sheet1", 3, 3, "pine").unwrap(); // D4
    wb.set_cell_input("Sheet1", 1, 15, "Key").unwrap(); // P2
    wb.set_cell_input("Sheet1", 1, 16, "Val").unwrap(); // Q2
    wb.set_cell_input("Sheet1", 2, 15, "a").unwrap(); // P3
    wb.set_cell_input("Sheet1", 2, 16, "10").unwrap(); // Q3

    // P42-T01: `SUBSTITUTE` overlapping `instance_num` scan.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            0,
            r#"=SUBSTITUTE("aaaa","aa","X",2)"#
        ),
        CellValue::Text("aXa".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            1,
            r#"=SUBSTITUTE("aaaa","aa","X",3)"#
        ),
        CellValue::Text("aaX".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            2,
            r#"=SUBSTITUTE("ababa","aba","X",2)"#
        ),
        CellValue::Text("abX".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 3, r#"=SUBSTITUTE("aaaa","aa","X")"#),
        CellValue::Text("XX".into())
    );

    // P42-T02: `BINOM.INV` / `CRITBINOM` exact tie boundaries.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 0, "=BINOM.INV(1,0.5,0.5)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 1, "=BINOM.INV(2,0.5,0.25)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 2, "=BINOM.INV(4,0.5,0.3125)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            21,
            3,
            "=BINOM.INV(1024,0.5,BINOM.DIST(512,1024,0.5,TRUE))"
        ),
        CellValue::Number(512.0)
    );

    // P42-T07: `DATEVALUE` / `VALUE` / `NUMBERVALUE` mixed delimiters, 1-digit years, outer spaces.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 0, r#"=DATEVALUE("19-Aug, 5")"#),
        CellValue::Number(38583.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 1, r#"=DATEVALUE("19-Aug 2033")"#),
        CellValue::Number(48810.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 2, r#"=DATEVALUE("19/Aug 2033")"#),
        CellValue::Number(48810.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 3, r#"=DATEVALUE("19 Aug-2033")"#),
        CellValue::Number(48810.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 4, r#"=DATEVALUE("19 Aug/2033")"#),
        CellValue::Number(48810.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 5, r#"=DATEVALUE(" 18-Jul, 2033 ")"#),
        CellValue::Number(48778.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 6, r#"=DATEVALUE("19 Aug 5")"#),
        CellValue::Number(38583.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 7, r#"=NUMBERVALUE("19-Aug, 2033")"#),
        CellValue::Number(48810.0)
    );

    // P42-T08: 1x1 `EvalValue::Array` lifting & error propagation on strict-Ref functions & `DSUM`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 0, "=PHONETIC(CHOOSE({1},A11,D3))"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            1,
            "=TYPE(PHONETIC(CHOOSE({1},D3,D4)))"
        ),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 2, "=TYPE(AREAS(CHOOSE({1},A2,A3)))"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 3, "=ISFORMULA(CHOOSE({1},A11,A17))"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            4,
            "=FORMULATEXT(CHOOSE({1},A11,A17))"
        ),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            5,
            r#"=CELL("address",CHOOSE({1},A11,A2))"#
        ),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 6, "=COUNTBLANK(CHOOSE({1},A11,A2))"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            7,
            r#"=TYPE(DSUM(P2:Q3,"Val",{"Val"}))"#
        ),
        CellValue::Number(64.0)
    );

    // P42-T09: Saved-WB `CELL("address", ...)` conditional quoting & self-ref DAG exclusion.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, r#"=CELL("address",A1)"#),
        CellValue::Text("$A$1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 24, 0, r#"=CELL("address",Sheet2!B3)"#),
        CellValue::Text("[p42book.xlsx]Sheet2!$B$3".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            1,
            r#"=CELL("address",'O''Connor 42'!C4)"#
        ),
        CellValue::Text("'[p42book.xlsx]O''Connor 42'!$C$4".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            2,
            r#"=CELL("address",(Sheet2!B3,Sheet2!D5))"#
        ),
        CellValue::Text("[p42book.xlsx]Sheet2!$B$3,$D$5".into())
    );

    // P42-T10: `TBILLYIELD` overflow-to-zero (`ovf0`).
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            25,
            0,
            "=TBILLYIELD(DATE(2031,4,1),DATE(2031,10,1),1E-306)"
        ),
        CellValue::Number(0.0)
    );

    // P42-T11: `ASC` & `DBCS` non-DBCS identity pass-through.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            26,
            0,
            r#"=ASC("ＡＢＣ１２３　アイウガギグ")"#
        ),
        CellValue::Text("ＡＢＣ１２３　アイウガギグ".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 1, r#"=DBCS("ABC123 ｱｲｳｶﾞｷﾞｸﾞ")"#),
        CellValue::Text("ABC123 ｱｲｳｶﾞｷﾞｸﾞ".into())
    );
}

#[test]
fn pass43_remediation_parity() {
    let mut wb = Workbook::new();
    wb.set_source_path(Some(r"C:\tmp\p43book.xlsx".to_string()));
    for sh in ["XFD1", "R1C1", "TRUE", "FALSE", "1lead"] {
        wb.add_sheet_direct(sh).unwrap();
    }

    // P43-T01: `SUBSTITUTE` arg 4 rejects booleans.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            0,
            r#"=SUBSTITUTE("ababa","aba","X",TRUE)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    wb.set_cell_input("Sheet1", 0, 1, "TRUE").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            2,
            r#"=SUBSTITUTE("ababa","aba","X",B1)"#
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P43-T06 & P43-T07: `DATEVALUE` ASCII-space-only & 2-part `Mon-N` + `WEEKNUM(0, ...)`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 0, r#"=DATEVALUE("Jan-99")"#),
        CellValue::Number(36161.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 1, r#"=DATEVALUE("Jan-00")"#),
        CellValue::Number(36526.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 2, r#"=DATEVALUE("Apr-31")"#),
        CellValue::Number(11414.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            3,
            r#"=DATEVALUE("19"&CHAR(9)&"Jul 2031")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 4, "=WEEKNUM(0,1)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 5, "=WEEKNUM(0,17)"),
        CellValue::Number(0.0)
    );

    // P43-T08: `D*` strict single-area `>= 2`-row Ref validator.
    wb.set_cell_input("Sheet1", 3, 0, "Amt").unwrap();
    wb.set_cell_input("Sheet1", 4, 0, "100").unwrap();
    wb.set_cell_input("Sheet1", 3, 2, "Amt").unwrap();
    wb.set_cell_input("Sheet1", 4, 2, ">10").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            4,
            r#"=DSUM(Sheet1:XFD1!A4:A5,"Amt",C4:C5)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 5, r#"=DSUM(A4,"Amt",C4:C5)"#),
        CellValue::Error(ExcelError::Value)
    );

    // P43-T09..T11: `CELL` quoting (`flags=0`), no-trim, `1x2` width spill, format/color, self-ref.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r#"=CELL("address",'XFD1'!B2)"#),
        CellValue::Text("[p43book.xlsx]XFD1!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, r#"=CELL("address",'R1C1'!B2)"#),
        CellValue::Text("[p43book.xlsx]R1C1!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 2, r#"=CELL("address",'TRUE'!B2)"#),
        CellValue::Text("[p43book.xlsx]TRUE!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 3, r#"=CELL("address",'1lead'!B2)"#),
        CellValue::Text("'[p43book.xlsx]1lead'!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 4, r#"=CELL(" ADDRESS ",A1)"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 5, r#"=INFO(" release ")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 0, r#"=CELL("contents",A7)"#),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 1, r#"=CELL("type",B7)"#),
        CellValue::Text("v".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 2, r#"=CELL("add"&"ress",C7:C8)"#),
        CellValue::Text("$C$7".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 0, r#"=CELL("width",E1)"#),
        CellValue::Number(8.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 1).unwrap(),
        CellValue::Bool(true)
    );

    // P43-T14 & P43-T15: `[$-409]General` / `[Red]General` negative subnormal display & `JIS` `#NAME?`.
    let neg_sub = -0.5_f64.powf(1043.125);
    assert_eq!(
        format_cell_value(&CellValue::Number(neg_sub), "General", 0, false)
            .unwrap()
            .text,
        "-0"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(neg_sub), "[$-409]General", 0, false)
            .unwrap()
            .text,
        "0"
    );
    assert_eq!(
        format_cell_value(&CellValue::Number(neg_sub), "[Red]General", 0, false)
            .unwrap()
            .text,
        "0"
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 1, r#"=JIS("Hello 43")"#),
        CellValue::Error(ExcelError::Name)
    );
}

#[test]
fn pass44_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.set_source_path(Some(r"C:\tmp\p44_simple_book.xlsx".to_string()));
    wb.add_sheet_direct("😀Tab").unwrap();
    wb.add_sheet_direct("Tab😀").unwrap();

    // P44-T01 & P44-T02: Discrete < 2147483647.0 pre-truncation cap & HYPGEOM.DIST exact 0-ULP bits
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, "=BINOM.DIST(0,2147483647,0,FALSE)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            1,
            "=BINOM.DIST.RANGE(2147483647,0,0,0)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            2,
            "=HYPGEOM.DIST(0,1,1,2147483647,FALSE)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    match eval_cell(&mut wb, "Sheet1", 0, 3, "=HYPGEOM.DIST(0,6,0,17,FALSE)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x3fef_ffff_ffff_ffff),
        other => panic!("unexpected HYPGEOM.DIST PMF: {other:?}"),
    }
    match eval_cell(&mut wb, "Sheet1", 0, 4, "=HYPGEOM.DIST(0,6,0,17,TRUE)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x3fef_ffff_ffff_ffff),
        other => panic!("unexpected HYPGEOM.DIST CDF: {other:?}"),
    }

    // P44-T03: FVSCHEDULE ignores [alu + 8] at loop exit (overflow -> 0.0)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 0, "=FVSCHEDULE(1E200,{1E100,1E100})"),
        CellValue::Number(0.0)
    );

    // P44-T04 & P44-T05: DPRODUCT / DAVERAGE subnormal flush & D* field/criteria[0] error handling
    wb.set_cell_input("Sheet1", 10, 0, "Grp").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "Val").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "sp").unwrap();
    wb.set_cell_input("Sheet1", 11, 1, "=POWER(0.5,550)")
        .unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "sp").unwrap();
    wb.set_cell_input("Sheet1", 12, 1, "=POWER(0.5,500)")
        .unwrap();
    wb.set_cell_input("Sheet1", 13, 0, "sa").unwrap();
    wb.set_cell_input("Sheet1", 13, 1, "=POWER(0.5,1022)")
        .unwrap();
    wb.set_cell_input("Sheet1", 14, 0, "sa").unwrap();
    wb.set_cell_input("Sheet1", 14, 1, "0").unwrap();
    wb.set_cell_input("Sheet1", 15, 0, "s1").unwrap();
    wb.set_cell_input("Sheet1", 15, 1, "=POWER(0.5,1044.25)")
        .unwrap();

    wb.set_cell_input("Sheet1", 10, 3, "Grp").unwrap();
    wb.set_cell_input("Sheet1", 11, 3, "sp").unwrap();
    wb.set_cell_input("Sheet1", 10, 4, "Grp").unwrap();
    wb.set_cell_input("Sheet1", 11, 4, "sa").unwrap();
    wb.set_cell_input("Sheet1", 10, 5, "Grp").unwrap();
    wb.set_cell_input("Sheet1", 11, 5, "s1").unwrap();
    wb.set_cell_input("Sheet1", 10, 6, "=1/0").unwrap(); // Error header cell G11!
    wb.set_cell_input("Sheet1", 11, 6, "x").unwrap(); // Non-empty criteria G12 -> NeverMatch -> 0
    wb.set_cell_input("Sheet1", 10, 7, "=NA()").unwrap(); // Error header cell H11!
                                                          // H12 left blank -> empty criteria row matches all 5 records!

    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            0,
            r#"=DPRODUCT(A11:B16,"Val",D11:D12)"#
        ),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            1,
            r#"=DAVERAGE(A11:B16,"Val",E11:E12)"#
        ),
        CellValue::Number(0.0)
    );
    match eval_cell(
        &mut wb,
        "Sheet1",
        2,
        2,
        r#"=DPRODUCT(A11:B16,"Val",F11:F12)"#,
    ) {
        CellValue::Number(v) => assert!(v > 0.0 && v < f64::MIN_POSITIVE),
        other => panic!("expected preserved single subnormal in DPRODUCT: {other:?}"),
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 3, "=DSUM(A11:B16,G11,D11:D12)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 4, "=DCOUNT(A11:B16,H11,D11:D12)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 5, r#"=DSUM(A11:B16,"Val",G11:G12)"#),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 6, r#"=DCOUNT(A11:B16,"Val",H11:H12)"#),
        CellValue::Number(5.0)
    );

    // P44-T06: CELL("format") & CELL("color")
    let fmt_cases = [
        ("0.000E+00", "S3", 0.0),
        ("[Red]0.00;0.00", "F2-", 1.0),
        ("0.00;[Red]-0.00", "F2-", 1.0),
        ("[Color 3]0.00;[Color 5]-0.00", "F2-", 1.0),
        ("[<0][Red]-0.00;0.00", "F2-", 1.0),
        ("[<-5][Red]-0.00;0.00", "F2-", 1.0),
        ("[Red]0.00", "F2", 0.0),
        ("$#,##0.00;[Red]($#,##0.00)", "C2-", 1.0),
        ("[Red]($#,##0.00)", "C2()", 0.0),
        ("[Red]($#,##0.00);($#,##0.00)", "C2-()", 1.0),
        ("[Red]0.00E+00", "S2", 0.0),
        ("0.00;0.00;[Red]0.00", "F2", 0.0),
        ("[>0][Red]0.00;0.00", "F2-", 1.0),
        ("[Red]yyyy-mm-dd", "G", 0.0),
        ("[Red]General", "G", 0.0),
    ];
    for (idx, (nf, exp_fmt, exp_col)) in fmt_cases.iter().enumerate() {
        let r = 20 + idx as u32;
        wb.set_cell_input("Sheet1", r, 0, "15.5").unwrap();
        let coord = CellCoord::new(r, 0).unwrap();
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"{nf}"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                r,
                1,
                &format!(r#"=CELL("format",A{})"#, r + 1)
            ),
            CellValue::Text((*exp_fmt).into()),
            "format mismatch for {nf}"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                r,
                2,
                &format!(r#"=CELL("color",A{})"#, r + 1)
            ),
            CellValue::Number(*exp_col),
            "color mismatch for {nf}"
        );
    }

    // P44-T07: CELL("address") & ADDRESS() unquoted surrogate-pair sheet names (`0x00b582b4`)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, r#"=CELL("address",'😀Tab'!B2)"#),
        CellValue::Text("[p44_simple_book.xlsx]😀Tab!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, r#"=CELL("address",'Tab😀'!B2)"#),
        CellValue::Text("[p44_simple_book.xlsx]Tab😀!$B$2".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, r#"=ADDRESS(2,2,1,TRUE,"😀Tab")"#),
        CellValue::Text("😀Tab!$B$2".into())
    );

    // P44-T08 & P44-T09: INFO("osversion") & INFO("recalc")
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 0, r#"=INFO("osversion")"#),
        CellValue::Text("Windows (32-bit) NT 10.00".into())
    );
    wb.set_calc_mode(hms_excel_core::grid::CalcMode::Manual);
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 1, r#"=INFO("recalc")"#),
        CellValue::Text("Thu\u{0309} c\u{00f4}ng".into())
    );
    wb.set_calc_mode(hms_excel_core::grid::CalcMode::Auto);
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 2, r#"=INFO("recalc")"#),
        CellValue::Text("T\u{01b0}\u{0323} \u{0111}\u{00f4}\u{0323}ng".into())
    );
}

#[test]
fn pass45_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::formula::parser::parse_formula;
    use hms_excel_core::grid::{CellCoord, StylePatch};

    // P45-T12: Case-insensitive duplicate `LET(...)` parameter rejection per scope (`0x00ea06e0`).
    assert!(parse_formula("=LET(x, 45, y, x+15, x, y*2, x+y)").is_err());
    assert!(parse_formula("=LET(alpha, 1, ALPHA, 2, alpha)").is_err());
    assert!(parse_formula("=LET(x, 1, y, LET(x, 2, x+10), x+y)").is_ok());

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("１Tab45").unwrap();
    wb.add_sheet_direct("Tab＄45").unwrap();
    wb.add_sheet_direct("Tab\u{0301}").unwrap();
    wb.add_sheet_direct("Vi\u{00ea}\u{0323}t45").unwrap();
    wb.add_sheet_direct("Tab\u{20ab}45").unwrap();
    wb.add_sheet_direct("\u{20000}ExtB").unwrap();

    // P45-T09 & P45-T10: Unsaved default workbook title (`Sổ làm việc1`) + `INFO("directory")` trailing `\`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, r#"=CELL("address",'𠀀ExtB'!A1)"#),
        CellValue::Text(
            "'[S\u{00f4}\u{0309} la\u{0300}m vi\u{00ea}\u{0323}c1]\u{20000}ExtB'!$A$1".into()
        )
    );
    wb.set_source_path(Some(
        "S\u{00f4}\u{0309} la\u{0300}m vi\u{00ea}\u{0323}c1".to_string(),
    ));
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, r#"=CELL("filename",A1)"#),
        CellValue::Text(String::new())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, r#"=RIGHT(INFO("directory"),1)"#),
        CellValue::Text("\\".into())
    );

    // P45-T08: Saved-workbook `CELL("address", ...)` BMP identifier table (`ADDRESS_BMP_REJ_START`/`MID`).
    wb.set_source_path(Some(r"C:\tmp\p45_plain_book.xlsx".to_string()));
    for (col, sh) in [
        "１Tab45",
        "Tab＄45",
        "Tab\u{0301}",
        "Vi\u{00ea}\u{0323}t45",
        "Tab\u{20ab}45",
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                1,
                col as u16,
                &format!(r#"=CELL("address",'{sh}'!B2)"#)
            ),
            CellValue::Text(format!("[p45_plain_book.xlsx]{sh}!$B$2"))
        );
    }

    // P45-T01: `POISSON.DIST(0, mean < 0, cumulative)` evaluates `exp(-mean)` before `mean < 0 -> #NUM!`.
    match eval_cell(&mut wb, "Sheet1", 2, 0, "=POISSON.DIST(0,-1,TRUE)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x4005_bf0a_8b14_5769),
        other => panic!("unexpected POISSON.DIST(0,-1,TRUE): {other:?}"),
    }
    match eval_cell(&mut wb, "Sheet1", 2, 1, "=POISSON.DIST(0,-0.999999,FALSE)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x4005_bf09_1e3c_ef8b),
        other => panic!("unexpected POISSON.DIST(0,-0.999999,FALSE): {other:?}"),
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 2, "=POISSON.DIST(1,-1,FALSE)"),
        CellValue::Error(ExcelError::Num)
    );

    // P45-T02 & P45-T03: `HYPGEOM.DIST` `n == pop` / `m == pop` exact 0-ULP `1.0` & out-of-support `0.0`/`1.0`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, "=HYPGEOM.DIST(9,23,9,23,FALSE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=HYPGEOM.DIST(11,29,11,29,FALSE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, "=HYPGEOM.DIST(0,10,15,20,FALSE)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 3, "=HYPGEOM.DIST(8,5,6,20,FALSE)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 4, "=HYPGEOM.DIST(8,5,6,20,TRUE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 5, "=HYPGEOM.DIST(0,25,15,20,FALSE)"),
        CellValue::Error(ExcelError::Num)
    );

    // P45-T04: `FVSCHEDULE` 1x1 blank cell flushes subnormal via `*(0+1)` vs 2x1 blank range skips `Empty`.
    wb.set_cell_input("Sheet1", 4, 0, "=POWER(0.5,1045.25)")
        .unwrap(); // A5 subnormal < 2^-1026
                   // B5 & B6 left blank!
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 2, "=FVSCHEDULE(A5,B5)"),
        CellValue::Number(0.0)
    );
    match eval_cell(&mut wb, "Sheet1", 4, 3, "=FVSCHEDULE(A5,B5:B6)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x0000_0000_1ae8_9f99),
        other => panic!("unexpected FVSCHEDULE(A5,B5:B6): {other:?}"),
    }

    // P45-T05, P45-T06, P45-T07: `CELL("format")` & `CELL("parentheses")`
    let cell_fmt_cases = [
        ("dddd, mmmm dd, yyyy", "D2", 0.0),
        ("dddd, mmmm yyyy", "D1", 0.0),
        ("dddd, dd mmmm yyyy", "G", 0.0),
        ("mm/dd/yyyy", "D4", 0.0),
        ("mm/dd", "D5", 0.0),
        ("mmm-yy", "D3", 0.0),
        ("[$$-409]#,##0.00;([$$-409]#,##0.00)", ",2", 0.0),
        (r##""$"#,##0.00"##, "C2", 0.0),
        (r#"\$#,##0.00"#, ",2", 0.0),
        ("(0.00", "F2()", 1.0),
        (r#"\(0.00"#, "F2()", 1.0),
        ("0.00)", "F2", 0.0),
        (r#""("0.00"#, "F2", 0.0),
    ];
    for (idx, (nf, exp_fmt, exp_par)) in cell_fmt_cases.iter().enumerate() {
        let r = 20 + idx as u32;
        wb.set_cell_input("Sheet1", r, 0, "12.5").unwrap();
        let coord = CellCoord::new(r, 0).unwrap();
        let json = serde_json::json!({ "num_format": nf }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                r,
                1,
                &format!(r#"=CELL("format",A{})"#, r + 1)
            ),
            CellValue::Text((*exp_fmt).into()),
            "CELL(format) mismatch for {nf}"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                r,
                2,
                &format!(r#"=CELL("parentheses",A{})"#, r + 1)
            ),
            CellValue::Number(*exp_par),
            "CELL(parentheses) mismatch for {nf}"
        );
    }

    // P45-T11: `TEXT()` localized `vi-VN` UTF-16 color table vs English `[Red]` rejection.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 0, r#"=TEXT(12.5,"[Đen]0.00")"#),
        CellValue::Text("12.50".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 1, "=TEXT(12.5,\"[Đo\u{0309}]0.00\")"),
        CellValue::Text("12.50".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            2,
            "=TEXT(-12.5,\"[L\u{1ee5}c]0.00;[Va\u{0300}ng](0.00)\")"
        ),
        CellValue::Text("(12.50)".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            3,
            "=TEXT(12.5,\"[Ma\u{0300}u3]0.00\")"
        ),
        CellValue::Text("12.50".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            4,
            "=TEXT(12.5,\"[Lu\u{0323}c lam]0.00\")"
        ),
        CellValue::Text("12.50".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            5,
            "=TEXT(12.5,\"[Tr\u{0103}\u{0301}ng]0.00\")"
        ),
        CellValue::Text("12.50".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 6, r#"=TEXT(12.5,"[Red]0.00")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 7, "=TEXT(12.5,\"[M\u{00e0}u3]0.00\")"),
        CellValue::Error(ExcelError::Value)
    );
}

#[test]
fn pass46_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::formula::{parse_formula, parse_ooxml_formula};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    // P46-T02 + P47-T02/T03: Two-pass A1 -> R1C1 fallback `LET`/`LAMBDA` parameter lexing & duplicate rejection.
    for bad in [
        "=LET(p46,10,q46,20,P46,30,p46+q46)",
        "=LET(_xlpm.v46,5,V46,6,v46)",
        "=LET(_xlpm.v_46,5,V_46,6,v_46)",
        "=_xlfn.LET(_xlpm.v46,5,_xlpm.v46+6)",
        "=LET(u46,1,U46,2,u46)",
        "=LET(TRUE,1,2)",
        "=LET(x.y,1,2)",
        "=LET(?xy,1,2)",
        "=LET(a1,1,r1c1,2,a1)",
        "=LET(a1,1,c16384,2,a1)",
        "=LET(a1,1,$B$2)",
        "=LAMBDA(a,A,a+A)(1,2)",
        "=LAMBDA(x46,y46,X46,x46+y46)(1,2,3)",
    ] {
        assert!(
            parse_formula(bad).is_err(),
            "expected syntax reject for {bad}"
        );
    }
    assert!(parse_ooxml_formula("=_xlfn.LET(_xlpm.v46,5,_xlpm.v46+6)").is_ok());

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.add_sheet_direct("46Tab").unwrap();

    // Valid A1-colliding `LET`/`LAMBDA` via R1C1 fallback + `\` and continuation `?` identifiers
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, "=LET(p46,10,q46,20,p46+q46)"),
        CellValue::Number(30.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, r#"=LET(a\b,46,a\b+4)"#),
        CellValue::Number(50.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, "=LET(x?y,5,x?y+6)"),
        CellValue::Number(11.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 3, "=LET(a1,10,c16385,20,a1+c16385)"),
        CellValue::Number(30.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            4,
            "=LAMBDA(a,LAMBDA(a,a+10)(a*2))(46)"
        ),
        CellValue::Number(102.0)
    );

    // P46-T01: `HYPGEOM.DIST` / `HYPGEOMDIST` `number_pop == 0` when `n == 0 && m == 0`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 0, "=HYPGEOM.DIST(0,0,0,0,FALSE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 1, "=HYPGEOM.DIST(0,0,0,0,TRUE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 2, "=HYPGEOM.DIST(1,0,0,0,FALSE)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 3, "=HYPGEOM.DIST(1,0,0,0,TRUE)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 4, "=HYPGEOMDIST(0,0,0,0)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 5, "=HYPGEOMDIST(1,0,0,0)"),
        CellValue::Number(0.0)
    );

    // P46-T03: `ATP_ArgCoerce` omitted-comma `#N/A` vs built-in `num_req` `0.0`.
    for (col, f) in [
        "=MROUND(,5)",
        "=QUOTIENT(,3)",
        "=EDATE(,1)",
        "=EOMONTH(45000,)",
        "=NETWORKDAYS(,45010)",
        "=WORKDAY(45000,)",
        "=YEARFRAC(,45010)",
        "=WEEKNUM(,2)",
        "=DEC2HEX(,4)",
        "=COMPLEX(,2)",
        "=IMSUB(,\"1+i\")",
        "=IMDIV(\"1+i\",)",
        "=IMPOWER(,2)",
        "=RANDBETWEEN(,10)",
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, col as u16, f),
            CellValue::Error(ExcelError::Na),
            "expected #N/A for {f}"
        );
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, "=PV(,5,-100)"),
        CellValue::Number(500.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=DEC2HEX(12,)"),
        CellValue::Text("C".into())
    );

    // P46-T04 & P46-T05: `CELL("format")` era tokens (`e`/`g`) & Lotus numeric precedence (`$ > E > / > % > , > F`).
    let fmt_cases = [
        ("dd/mm/e", "D2"),
        ("mm/dd/e", "D5"),
        ("e-mm-dd", "G"),
        ("ggge-mm-dd", "G"),
        ("mm/e", "G"),
        ("$0.00%", "C2"),
        ("0.00E+00%", "S2"),
        ("$0.00E+00", "C2"),
        ("$# ?/?", "C1"),
        ("$# ??/?", "C2"),
        ("# ?/?%", "G"),
    ];
    for (idx, (nf, exp_fmt)) in fmt_cases.iter().enumerate() {
        let r = 10 + idx as u32;
        wb.set_cell_input("Sheet1", r, 0, "12.5").unwrap();
        let coord = CellCoord::new(r, 0).unwrap();
        let json = serde_json::json!({ "num_format": nf }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                r,
                1,
                &format!(r#"=CELL("format",A{})"#, r + 1)
            ),
            CellValue::Text((*exp_fmt).into()),
            "CELL(format) mismatch for {nf}"
        );
    }

    // P46-T06 & P46-T07: `ADDRESS` `\` unquoted identifier & `CELL("address")` leading-digit `[book]`.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 0, r#"=ADDRESS(1,1,1,TRUE,"A\B")"#),
        CellValue::Text(r"A\B!$A$1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 1, r#"=ADDRESS(1,1,1,TRUE,"\Lead")"#),
        CellValue::Text(r"\Lead!$A$1".into())
    );
    wb.set_source_path(Some(r"C:\tmp\46plain_book.xlsx".to_string()));
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r#"=CELL("address",Sheet2!A1)"#),
        CellValue::Text("[46plain_book.xlsx]Sheet2!$A$1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, r#"=CELL("address",'46Tab'!A1)"#),
        CellValue::Text("'[46plain_book.xlsx]46Tab'!$A$1".into())
    );
}

#[test]
fn pass47_remediation_parity() {
    use hms_excel_core::formula::{
        normalize_ooxml_xlpm_formula, parse_formula, parse_ooxml_formula,
    };

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "47.25").unwrap(); // A1
    wb.set_cell_input("Sheet1", 1_048_575, 0, "99.5").unwrap(); // A1048576

    // P47-T01: Complete R1C1 grammar + bitwise modulo wrap + non-zero-origin full-axis `#SPILL!`
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=LET(a1, 10, R[-1]C[-8] + a1)"),
        CellValue::Number(57.25)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=LET(a1, 10, R[-2]C[-8] + a1)"),
        CellValue::Number(109.5)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            8,
            "=LET(a1, 10, ROW(RC) * 100 + COLUMN(RC))"
        ),
        CellValue::Number(209.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=LET(u0, 1, ROWS(C2))"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=LET(u1, 1, ROWS(C2))"),
        CellValue::Number(1_048_576.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=LET(u1, 1, COLUMNS(R2))"),
        CellValue::Number(16_384.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 16, 3, "=LET(u1,B2,v1,C2,u1*2+v1+47)"),
        CellValue::Error(ExcelError::Spill)
    );
    assert!(parse_formula("=LET(a1, 10, R[1048576]C1)").is_err());
    assert!(parse_formula("=LET(a1, 10, R1C[16384])").is_err());
    assert!(parse_formula("=LET(a1, 10, R[ 1]C1)").is_err());
    assert!(parse_formula("=LET(a1, 10, R[]C1)").is_ok());

    // P47-T02 & P47-T03: `_xlpm.` OOXML-only stripping + `?` continuation in LET/LAMBDA params
    assert!(parse_formula("=LET(_xlpm.x, 10, _xlpm.x + 1)").is_err());
    assert!(parse_formula("=_xlfn.LET(_xlpm.x, 10, _xlpm.x + 1)").is_err());
    assert!(parse_ooxml_formula("=_xlfn.LET(_xlpm.x, 10, _xlpm.x + 1)").is_ok());
    assert_eq!(
        normalize_ooxml_xlpm_formula("=_xlfn.LET(_xlpm.x, \"_xlpm.keep\", _xlpm.x)"),
        "=_xlfn.LET(x, \"_xlpm.keep\", x)"
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 0, "=LET(x, 10, _xlpm.x + 1)"),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            1,
            "=LET(f, LAMBDA(x, x*2), _xlpm.f(5))"
        ),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 2, "=LET(val?, 10, val? + 1)"),
        CellValue::Number(11.0)
    );

    // P47-T04: GCD / LCM / MULTINOMIAL blank 1x1 vs multi-cell coercion
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, "=GCD(Z10)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=LCM(Z10)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, "=MULTINOMIAL(Z10)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 3, "=LCM(Z10:AA11, 12)"),
        CellValue::Number(0.0)
    );

    // P47-T05: WORKDAY.INTL / NETWORKDAYS.INTL 1x1 blank weekend cell -> `#NUM!`, omitted -> Sat/Sun
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            0,
            "=WORKDAY.INTL(DATE(2026,1,5), 5, Z10)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            1,
            "=NETWORKDAYS.INTL(DATE(2026,1,5), DATE(2026,1,12), Z10)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            "=WORKDAY.INTL(DATE(2026,1,5), 5, )"
        ),
        CellValue::Number(46034.0)
    );

    // P47-T06: CONVERT rejects Bool unit arguments with `#VALUE!` before `#N/A` unit lookup
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            0,
            r#"=CONVERT(47, "bad_unit", FALSE)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, r#"=CONVERT(47, TRUE, 1/0)"#),
        CellValue::Error(ExcelError::Value)
    );

    // P47-T07: Parse-time `rgfn` built-in arity validation
    assert!(parse_formula("=BIN2DEC(,)").is_err());
    assert!(parse_formula("=PI(1)").is_err());
    assert!(parse_formula("=IF(TRUE)").is_err());
    assert!(parse_formula("=IFS(TRUE, 1, FALSE)").is_err());
    assert!(parse_formula("=SWITCH(2, 1, 10, 99)").is_ok());

    // P47-T08 & P47-T09: 0-ULP x87_pc64 bd0 & ACOTH series
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            0,
            "=HYPGEOM.DIST(8, 16, 22, 49, FALSE)"
        ),
        CellValue::Number(f64::from_bits(0x3fcb_23ef_3660_7e63))
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 1, "=ACOTH(4.7)"),
        CellValue::Number(f64::from_bits(0x3fcb_a812_a903_67a4))
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 8, "=ROW(I8)"),
        CellValue::Number(8.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 8, "=COLUMN(I9)"),
        CellValue::Number(9.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 8, "=ROWS(I10:I14)"),
        CellValue::Number(5.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 8, "=COLUMNS(I11:L11)"),
        CellValue::Number(4.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 8, "=AREAS((I12,A1))"),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 8, "=ISREF(I13)"),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 8, "=SHEET(I14)"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 14, 8, "=FORMULATEXT(I15)"),
        CellValue::Text("=FORMULATEXT(I15)".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 8, "=ISFORMULA(I16)"),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 8, "=OFFSET(I2,-1,-8)"),
        CellValue::Number(47.25)
    );
}

#[test]
fn pass48_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::formula::{
        decompile_r1c1_fallback_to_a1, normalize_ooxml_xlpm_formula, parse_formula,
        parse_ooxml_formula,
    };
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sigma_48").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "10").unwrap(); // A1 = 10
    wb.set_cell_input("Sheet1", 1, 0, "48").unwrap(); // A2 = 48
    wb.set_cell_input("Sheet1", 2, 0, "96").unwrap(); // A3 = 96
    wb.set_cell_input("Sheet1", 5, 0, "-5").unwrap(); // A6 = -5
    wb.set_cell_input("Sheet1", 10, 0, "=1/0").unwrap(); // A11 = #DIV/0!
    wb.set_cell_input("Sigma_48", 1, 0, "48").unwrap(); // Sigma_48!A2 = 48
    wb.set_cell_input("Sheet1", 0, 4, "=SEQUENCE(2,2,1,1)")
        .unwrap(); // E1 = 1..4 (sum 10)
    for (i, v) in [101.0, 100.0, 102.0, 101.0, 101.0].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", 1 + i as u32, 1, &v.to_string())
            .unwrap(); // B2:B6 (sum = 505)
    }
    for (i, v) in [3.0, 3.25, 3.0, 3.5, 3.0].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", 1 + i as u32, 2, &v.to_string())
            .unwrap(); // C2:C6 (sum = 15.75)
    }

    // P48-T01: Unbound R1C1-exclusive tokens trigger R1C1 fallback even when LET params don't collide with A1
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 0, "=LET(u0,10,R2C1+u0)"),
        CellValue::Number(58.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 1, "=LET(p48?,10,R2C1+p48?)"),
        CellValue::Number(58.0)
    );
    // Bound R2C1/RC/r47c0 stays resolved as LET parameter (never rejected as R1C1 OOB ref);
    // RC1 stays in A1 mode (Col RC, Row 1)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 2, "=LET(R2C1,10,R2C1+1)"),
        CellValue::Number(11.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 3, "=LET(u0,10,RC1+u0)"),
        CellValue::Number(10.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 4, "=LET(p47,1,r47c0,2,p47+r47c0)"),
        CellValue::Number(3.0)
    );

    // P48-T02: Empty / sign-only relative brackets R[]C1, R1C[], R[+]C1, R[-]C1
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 6, "=LET(p48,1,R1C[]+48)"),
        CellValue::Number(48.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 6, "=LET(p48,1,R[]C1)"),
        CellValue::Number(48.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 7, "=LET(p48,1,R[+]C1+R[-]C1)"),
        CellValue::Number(96.0)
    );

    // P48-T03: R1C0, R1C1[1], C1[1] hard syntax reject; R0C1 & RC0 remain #NAME?
    assert!(parse_formula("=LET(p48,1,R1C0)").is_err());
    assert!(parse_formula("=LET(p48,1,R1C1[1])").is_err());
    assert!(parse_formula("=LET(p48,1,C1[1])").is_err());
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 0, "=LET(p48,1,R0C1)"),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 1, "=LET(p48,1,RC0)"),
        CellValue::Error(ExcelError::Name)
    );

    // P48-T04: FORMULATEXT decompiles R1C1-fallback formulas to A1 at target cell
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1460, 32, "=LET(p48,1,FORMULATEXT(RC))"),
        CellValue::Text("=LET(p48,1,FORMULATEXT(AG1461))".into())
    );
    assert_eq!(
        decompile_r1c1_fallback_to_a1("=A2+R2C1", 0, 0),
        "='A2'+$A$2"
    );

    // P48-T05: INDEX(R1C1:RC, 2, 1) does not trigger false static self-cycle; runtime self-deref yields 0.0
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1680,
            32,
            "=LET(p48,1,INDEX(R1C1:RC,2,1)+p48)"
        ),
        CellValue::Number(49.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 1, "=INDEX(A1:B23,23,2)+5"),
        CellValue::Number(0.0)
    );

    // P48-T06: ANCHORARRAY / _xlfn.ANCHORARRAY rejected in user formulas, accepted in OOXML
    assert!(parse_formula("=SUM(ANCHORARRAY(E1))").is_err());
    assert!(parse_formula("=SUM(_xlfn.ANCHORARRAY(E1))").is_err());
    assert!(parse_ooxml_formula("=SUM(_xlfn.ANCHORARRAY(E1))").is_ok());
    assert_eq!(
        normalize_ooxml_xlpm_formula("=SUM(_xlfn.ANCHORARRAY(E1))"),
        "=SUM(E1#)"
    );

    // P48-T07 & P48-T08: ATP multi-area / 3D `#VALUE!` & LET omitted local `#N/A`
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 0, "=GCD((A2,A3))"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 1, "=LCM((A2,A3))"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 2, "=MULTINOMIAL((A2,A3))"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 3, "=GCD(Sheet1:Sigma_48!A2)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 4, "=LET(v_48,,GCD(v_48,18))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            5,
            "=LET(v_48,,WORKDAY.INTL(45000,5,v_48))"
        ),
        CellValue::Number(45007.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 6, "=LET(v_48,,MROUND(v_48,5))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            7,
            r#"=LET(v_48,,SUBSTITUTE("ababa","a","x",v_48))"#
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P48-T09: WORKDAY.INTL evaluates holidays error over invalid weekend error
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            0,
            "=WORKDAY.INTL(DATE(2052,2,26),5,A6,A11)"
        ),
        CellValue::Error(ExcelError::Div0)
    );

    // P48-T10: Reference-form 2-arg INDEX on 2D area returns #REF!, array-form slices row
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 24, 1, "=INDEX(B2:C5,2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            2,
            "=SUM(INDEX({10,12;20,22;30,32},2))"
        ),
        CellValue::Number(42.0)
    );

    // P48-T11: AGGREGATE 1..13 multi-range arguments
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 24, 3, "=AGGREGATE(9,4,B2:B6,C2:C6)"),
        CellValue::Number(520.75)
    );

    // P48-T12: GETPIVOTDATA 3-arg non-pivot cell returns #REF!, error in field propagates
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            4,
            r#"=GETPIVOTDATA("Qty",F2,"Code")"#
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 24, 5, r#"=GETPIVOTDATA("Qty",F2,1/0)"#),
        CellValue::Error(ExcelError::Div0)
    );

    // P48-T13: CELL("format") calendar prefix slots B1 vs B2 vs [$-...]B1/B2
    let mut hist = CommandHistory::new();
    for (col, nf) in [
        (0_u16, "B1dd/mm/yyyy"),
        (1_u16, "B2dd/mm/yyyy"),
        (2_u16, "B1mmm-yy"),
        (3_u16, "[$-409]B2mmm-yy"),
        (4_u16, "[$-409]B1mmm-yy"),
    ] {
        wb.set_cell_input("Sheet1", 25, col, "45000").unwrap();
        let coord = CellCoord::new(25, col).unwrap();
        let json = serde_json::json!({ "num_format": nf }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 0, r#"=CELL("format",A26)&"_48""#),
        CellValue::Text("G_48".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 1, r#"=CELL("format",B26)"#),
        CellValue::Text("D1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 2, r#"=CELL("format",C26)"#),
        CellValue::Text("D1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 3, r#"=CELL("format",D26)"#),
        CellValue::Text("D1".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 4, r#"=CELL("format",E26)"#),
        CellValue::Text("G".into())
    );

    // P48-T05 follow-up: mutual ref-shape / formula-metadata formulas in the same column
    // (e.g. `COLUMNS(Sheet1!B:Sheet1!C)` + `COLUMNS('Sigma_48'!B:Sheet1!C)`, mutual `ROWS`,
    // mutual `FORMULATEXT`) must NOT form false circular cycles.
    wb.set_cell_input("Sheet1", 30, 8, "=COLUMNS(Sheet1!B:Sheet1!C)")
        .unwrap();
    wb.set_cell_input("Sheet1", 31, 8, "=COLUMNS('Sigma_48'!B:Sheet1!C)")
        .unwrap();
    wb.set_cell_input("Sheet1", 32, 8, "=ROWS(I33:I34)")
        .unwrap();
    wb.set_cell_input("Sheet1", 33, 8, "=ROWS(I33:I34)")
        .unwrap();
    wb.set_cell_input("Sheet1", 34, 8, "=FORMULATEXT(I36)")
        .unwrap();
    wb.set_cell_input("Sheet1", 35, 8, "=FORMULATEXT(I35)")
        .unwrap();
    wb.set_cell_input("Sheet1", 36, 8, "=ROWS(E1#)").unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 30, 8).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 31, 8).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 32, 8).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 33, 8).unwrap(),
        CellValue::Number(2.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 34, 8).unwrap(),
        CellValue::Text("=FORMULATEXT(I35)".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 35, 8).unwrap(),
        CellValue::Text("=FORMULATEXT(I36)".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 36, 8).unwrap(),
        CellValue::Number(2.0)
    );
}

#[test]
fn pass49_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sigma_49").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "quasar49").unwrap(); // A1
    wb.set_cell_input("Sheet1", 1, 0, "49").unwrap(); // A2
    wb.set_cell_input("Sheet1", 1, 1, "47").unwrap(); // B2
    wb.set_cell_input("Sheet1", 2, 1, "78").unwrap(); // B3
    wb.set_cell_input("Sheet1", 3, 1, "109").unwrap(); // B4
    wb.set_cell_input("Sheet1", 4, 1, "140").unwrap(); // B5
    wb.set_cell_input("Sheet1", 5, 1, "171").unwrap(); // B6
    wb.set_cell_input("Sheet1", 1, 2, "1").unwrap(); // C2
    wb.set_cell_input("Sheet1", 1, 5, "Code").unwrap(); // F2
    wb.set_cell_input("Sheet1", 5, 9, "=DATE(2056,3,6)")
        .unwrap(); // J6
    wb.set_cell_input("Sheet1", 7, 9, "not_a_date49").unwrap(); // J8
    wb.set_cell_input("Sheet1", 8, 9, "=1/0").unwrap(); // J9
    wb.set_cell_input("Sigma_49", 1, 0, "100").unwrap();

    // P49-T01 & P49-T02: dynamic non-iterative circular semantics, dead IF(FALSE,C,...),
    // P49-T01 & P49-T02: In `CalcMode::Manual`, single-cell entry evaluates against current cached
    // values (with newly entered cell initialized to `0.0`), and subsequent `recalculate()` preserves
    // cached values on runtime circular refs while updating dead-branch / non-cyclic formulas.
    wb.set_calc_mode(hms_excel_core::grid::CalcMode::Manual);
    wb.set_cell_input("Sheet1", 0, 32, "=R2C1").unwrap(); // AG1 = 49
    wb.set_cell_input("Sheet1", 1, 32, "=R2C1+49").unwrap(); // AG2 = 98
    wb.set_cell_input("Sheet1", 2, 32, "=COUNT(C)+49").unwrap(); // AG3 = 2 + 1 + 49 = 52
    wb.set_cell_input("Sheet1", 3, 32, "=COUNT(R)+49").unwrap(); // AG4 = 1 (B4=109) + 1 (self) + 49 = 51
    wb.set_cell_input("Sheet1", 4, 32, "=LET(p49,1,IF(FALSE,C,FORMULATEXT(RC)))")
        .unwrap();
    wb.set_cell_input("Sheet1", 5, 32, "=INDEX(A1:AG6,2,1)+49")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 32, "=INDEX(A1:AG7,7,33)+5")
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 32, "=SUM(INDEX(AF8:AG8,1,0))+7")
        .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 32).unwrap(),
        CellValue::Number(52.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 3, 32).unwrap(),
        CellValue::Number(51.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 4, 32).unwrap(),
        CellValue::Text("=LET(p49,1,IF(FALSE,AG:AG,FORMULATEXT(AG5)))".into())
    );
    assert!(!wb.has_circular_ref("Sheet1", 4, 32).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 32).unwrap(),
        CellValue::Number(98.0)
    );
    assert!(!wb.has_circular_ref("Sheet1", 5, 32).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 32).unwrap(),
        CellValue::Number(5.0)
    );
    assert!(wb.has_circular_ref("Sheet1", 6, 32).unwrap());
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 32).unwrap(),
        CellValue::Number(7.0)
    );
    assert!(wb.has_circular_ref("Sheet1", 7, 32).unwrap());
    // In `CalcMode::Auto`, entering a brand-new self-circular cell immediately aborts to `0.0`.
    wb.set_calc_mode(hms_excel_core::grid::CalcMode::Auto);
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 32, "=INDEX(A1:AG9,9,33)+5"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 32, "=COUNT(C)+49"),
        CellValue::Number(0.0)
    );

    // P49-T03: OOB trailing-bracket R1C1 & unknown StructuredRef table compile-time rejection
    for bad in [
        "=LET(p49,1,R0C1[1])",
        "=LET(p49,1,R0[1])",
        "=LET(p49,1,C0[1])",
        "=LET(p49,1,C16385[1])",
        "=LET(p49,1,R1048577[1])",
        "=R0C1[1]",
        "=LET(p49,1,Table49[Col1])",
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 10, 10, bad),
            CellValue::Error(ExcelError::Value),
            "expected syntax reject #VALUE! for {bad}"
        );
        let steps = wb.evaluate_formula_steps("Sheet1", 10, 10).unwrap();
        assert_eq!(
            steps,
            vec![(bad.to_string(), 0, 0, "#VALUE!".to_string())],
            "expected compile-time syntax reject steps for {bad}"
        );
    }

    // P49-T04: FORMULATEXT R1C1->A1 reversed & mixed range canonicalization
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            10,
            "=LET(p49,1,IF(FALSE,R5C2:R1C1,FORMULATEXT(RC)))"
        ),
        CellValue::Text("=LET(p49,1,IF(FALSE,$A$1:$B$5,FORMULATEXT(K12)))".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            10,
            "=LET(p49,1,IF(FALSE,C3:C1,FORMULATEXT(RC)))"
        ),
        CellValue::Text("=LET(p49,1,IF(FALSE,$A:$C,FORMULATEXT(K12)))".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            10,
            "=LET(p49,1,IF(FALSE,R3:R1,FORMULATEXT(RC)))"
        ),
        CellValue::Text("=LET(p49,1,IF(FALSE,$1:$3,FORMULATEXT(K12)))".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            10,
            "=LET(p49,1,IF(FALSE,R1C1:C2,FORMULATEXT(RC)))"
        ),
        CellValue::Text("=LET(p49,1,IF(FALSE,$A$1:$B$1,FORMULATEXT(K12)))".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            10,
            "=LET(p49,1,IF(FALSE,R3:R1C1,FORMULATEXT(RC)))"
        ),
        CellValue::Text("=LET(p49,1,IF(FALSE,$A$1:$A$3,FORMULATEXT(K12)))".into())
    );

    // P49-T05: XNPV/XIRR 3D ref -> #VALUE!
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            10,
            "=XNPV(0.1,Sheet1:Sigma_49!A2,J6:J6)"
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 10, "=XIRR(Sheet1:Sigma_49!A2,J6:J6)"),
        CellValue::Error(ExcelError::Value)
    );

    // P49-T06: First-class xltypeMissing preserved through (...) and IF(...)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 10, "=LET(v49,,GCD((v49),18))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            13,
            10,
            "=LET(a49,,LET(b49,IF(TRUE,a49,1),GCD(b49,18)))"
        ),
        CellValue::Error(ExcelError::Na)
    );

    // P49-T07: Strict left-to-right ATP omission check
    for f in [
        "=MROUND(1/0,)",
        "=QUOTIENT(1/0,)",
        "=EDATE(1/0,)",
        "=WORKDAY(1/0,)",
        "=NETWORKDAYS(1/0,)",
        "=YEARFRAC(1/0,)",
        "=SERIESSUM(1/0,1,1,)",
        "=ERF(1/0,)",
        "=LET(v49,,MROUND(1/0,v49))",
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 14, 10, f),
            CellValue::Error(ExcelError::Div0),
            "expected #DIV/0! for {f}"
        );
    }

    // P49-T08: WORKDAY.INTL & NETWORKDAYS.INTL exact precedence & days==0 early return
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            10,
            "=WORKDAY.INTL(DATE(2056,2,26),5,A6,J6:J8)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            10,
            "=WORKDAY.INTL(DATE(2056,2,26),5,A6,J6:J9)"
        ),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            10,
            "=WORKDAY.INTL(DATE(2056,2,26),0,\"1111111\",1/0)"
        ),
        CellValue::Number(57036.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            10,
            "=NETWORKDAYS.INTL(DATE(2056,2,20),DATE(2056,3,10),1/0,J9)"
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P49-T09: AGGREGATE strict Ref args[4..] + single-cell Ref args[3] + Array args[3] spill
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 16, 10, "=AGGREGATE(14,4,B2:B6,1,2)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.evaluate_formula_steps("Sheet1", 16, 10).unwrap(),
        vec![(
            "=AGGREGATE(14,4,B2:B6,1,2)".to_string(),
            0,
            0,
            "#VALUE!".to_string()
        )]
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 17, 10, "=AGGREGATE({9,14},4,B2:B6,C2)"),
        CellValue::Number(546.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 18, 10, "=AGGREGATE(9,4,{1,2,3},{4,5})"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 18, 11).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    // P49-T10: GETPIVOTDATA omitted args -> #REF! & array lifting
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 19, 10, "=GETPIVOTDATA(,F2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 19, 10, "=GETPIVOTDATA(\"Qty\",)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            19,
            10,
            "=GETPIVOTDATA(\"Qty\",F2,,\"q\")"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            10,
            "=GETPIVOTDATA({\"Qty\",\"Flag\"},F2)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 20, 11).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // P49-T11: CELL("format") positional [$-XXXX] LocaleSlot D-slot parity
    let mut hist = CommandHistory::new();
    for (col, fmt, expected) in [
        (0u16, "[$-409]dd/mm/yyyy", "G"),
        (1u16, "[$-409]mmm-yy", "D1"),
        (2u16, "[$-409]mm/dd/yyyy", "D2"),
        (3u16, "mmm-[$-409]yy", "D4"),
        (4u16, "[$-0804]dd/mm/yyyy", "G"),
        (5u16, "[$-0804]mmm-yy", "D1"),
    ] {
        wb.set_cell_input("Sheet1", 25, col, "49123").unwrap();
        let coord = CellCoord::new(25, col).unwrap();
        let json = serde_json::json!({ "num_format": fmt }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        let col_letter = (b'A' + col as u8) as char;
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                26,
                col,
                &format!(r#"=CELL("format",{col_letter}26)"#)
            ),
            CellValue::Text(expected.into()),
            "CELL(\"format\") mismatch for {fmt}"
        );
    }
}

#[test]
fn pass50_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, CreateTableCommand, SetStyleCommand};
    use hms_excel_core::grid::{CalcMode, CellCoord, StylePatch};

    // P50-T01: SUBTOTAL/AGGREGATE/COUNTIF self-cycle detection, dynamic conditional SCC (S6),
    // and downstream-of-active-circular-cycle abort (S4) in Auto vs Manual modes.
    for mode in [CalcMode::Auto, CalcMode::Manual] {
        let mut wb = Workbook::new();
        wb.set_calc_mode(mode);
        wb.set_cell_input("Sheet1", 0, 8, "10").unwrap(); // I1
        wb.set_cell_input("Sheet1", 9, 8, "=SUBTOTAL(9,I:I)+50")
            .unwrap(); // I10
        wb.set_cell_input("Sheet1", 10, 9, "=AGGREGATE(9,4,J:J)+50")
            .unwrap(); // J11
        wb.set_cell_input("Sheet1", 29, 0, "10").unwrap(); // A30
        wb.set_cell_input("Sheet1", 29, 1, "=C30+A30").unwrap(); // B30
        wb.set_cell_input("Sheet1", 29, 2, "=B30+5").unwrap(); // C30
        wb.set_cell_input("Sheet1", 29, 3, "=B30+C30+100").unwrap(); // D30
        wb.set_cell_input("Sheet1", 49, 0, "TRUE").unwrap(); // A50
        wb.set_cell_input("Sheet1", 49, 1, "=IF(A50,50,C50+1)")
            .unwrap(); // B50
        wb.set_cell_input("Sheet1", 49, 2, "=B50+10").unwrap(); // C50
        if mode == CalcMode::Manual {
            wb.recalculate();
        }
        if mode == CalcMode::Auto {
            assert_eq!(
                wb.get_cell_value("Sheet1", 9, 8).unwrap(),
                CellValue::Number(0.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 10, 9).unwrap(),
                CellValue::Number(0.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 1).unwrap(),
                CellValue::Number(10.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 2).unwrap(),
                CellValue::Number(0.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 3).unwrap(),
                CellValue::Number(0.0)
            );
        } else {
            assert_eq!(
                wb.get_cell_value("Sheet1", 9, 8).unwrap(),
                CellValue::Number(60.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 10, 9).unwrap(),
                CellValue::Number(50.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 1).unwrap(),
                CellValue::Number(10.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 2).unwrap(),
                CellValue::Number(15.0)
            );
            assert_eq!(
                wb.get_cell_value("Sheet1", 29, 3).unwrap(),
                CellValue::Number(125.0)
            );
        }
        assert_eq!(
            wb.get_cell_value("Sheet1", 49, 1).unwrap(),
            CellValue::Number(50.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 49, 2).unwrap(),
            CellValue::Number(60.0)
        );
        wb.set_cell_input("Sheet1", 49, 0, "FALSE").unwrap();
        if mode == CalcMode::Manual {
            wb.recalculate();
        }
        assert_eq!(
            wb.get_cell_value("Sheet1", 49, 1).unwrap(),
            CellValue::Number(50.0)
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 49, 2).unwrap(),
            CellValue::Number(60.0)
        );
    }

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.add_sheet_direct("Sigma_50").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Amount").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "120").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "B").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "380").unwrap();
    wb.set_cell_input("Sheet1", 1, 2, "1").unwrap(); // C2
    wb.set_cell_input("Sheet1", 2, 2, "2").unwrap(); // C3
    wb.set_cell_input("Sheet1", 10, 9, "1").unwrap(); // J11
    wb.set_cell_input("Sheet1", 11, 9, "7").unwrap(); // J12

    // P50-T02: Cross-sheet qualified StructuredRef resolves globally on valid sheet
    let mut hist = CommandHistory::new();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 1).unwrap(),
            Some("Sales50".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 5, "=SUM(Sheet2!Sales50[Amount])"),
        CellValue::Number(500.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 5, "=SUM(NoSuchSheet!Sales50[Amount])"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            5,
            "=SUM(Sheet1:Sheet2!Sales50[Amount])"
        ),
        CellValue::Error(ExcelError::Name)
    );

    // P50-T03: A1 reversed range & standalone R5C2:R1 + R1C1 mixed-axis folding guard
    wb.set_cell_input("Sheet1", 7, 20, "=COLUMNS(C5:C1)")
        .unwrap(); // U8
    wb.set_cell_input("Sheet1", 9, 20, "=ROWS(R5:R1)").unwrap(); // U10
    wb.set_cell_input("Sheet1", 14, 20, "=SUM(R5C2:R1)")
        .unwrap(); // U15
    wb.set_cell_input("Sheet1", 16, 20, "=COLUMNS(Sigma_50!C3:C1)")
        .unwrap(); // U17
    wb.recalculate();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 5, "=FORMULATEXT(U8)"),
        CellValue::Text("=COLUMNS(C1:C5)".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 5, "=FORMULATEXT(U10)"),
        CellValue::Text("=ROWS(R1:R5)".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 5, "=FORMULATEXT(U15)"),
        CellValue::Text("=SUM('R5C2':R1)".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 5, "=FORMULATEXT(U17)"),
        CellValue::Text("=COLUMNS(Sigma_50!C1:C3)".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 5, "=SUM(R5C2:R2)+50"),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3700,
            32,
            "=IF(TRUE,FORMULATEXT(RC),SUM(R[1]C[1]:C[-1]))"
        ),
        CellValue::Text("=IF(TRUE,FORMULATEXT(AG3701),SUM(AH3702:AF:AF))".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3860,
            32,
            "=IF(TRUE,FORMULATEXT(RC),SUM(R[2]:R[-1]C2))"
        ),
        CellValue::Text("=IF(TRUE,FORMULATEXT(AG3861),SUM(3863:3863:$B3860))".into())
    );

    // P50-T04: XNPV arg-eval before rate<=0 & XIRR 1-element #N/A
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 5, "=XNPV(-0.1,1/0,{45000,45365})"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 5, "=XNPV(-0.1,,{45000,45365})"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 5, "=XIRR({-1000},{45000})"),
        CellValue::Error(ExcelError::Na)
    );

    // P50-T05: Missing propagation across IFS/SWITCH/LET/IF/optional args & RANDBETWEEN order
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=LET(m,,EDATE(IFS(TRUE,m),1))"),
        CellValue::Number(31.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,EDATE(SWITCH(1,1,m,45000),1))"
        ),
        CellValue::Number(31.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=EDATE(LET(z,50,),1)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=EDATE(IF(TRUE,),1)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,WEEKNUM(45000,IF(TRUE,m,2)))"
        ),
        CellValue::Number(11.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,FVSCHEDULE(100,IF(TRUE,m,{0.1})))"
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            r#"=LET(m,,IMPRODUCT("2+i",IF(TRUE,m,"1+i")))"#
        ),
        CellValue::Text("2+i".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,DEC2HEX(255,IF(TRUE,m,4)))"
        ),
        CellValue::Text("FF".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,FIXED(1234.567,IF(TRUE,m,0)))"
        ),
        CellValue::Text("1,234.57".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            5,
            "=LET(m,,CEILING.MATH(5.5,IF(TRUE,m,2)))"
        ),
        CellValue::Number(6.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=RANDBETWEEN(1/0,)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, "=RANDBETWEEN(,1/0)"),
        CellValue::Error(ExcelError::Div0)
    );

    // P50-T06: WORKDAY.INTL negative floor & weekend multi-cell ref lift & 1904 double-shift cap
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 5, "=WORKDAY.INTL(45000,-0.9,1/0)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 5, "=WORKDAY.INTL(45000,5,J11:J12)"),
        CellValue::Number(45007.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            9,
            5,
            "=NETWORKDAYS.INTL(45000,45020,J11:J12)"
        ),
        CellValue::Number(15.0)
    );
    let mut wb04 = Workbook::new();
    wb04.set_date_1904(true);
    assert_eq!(
        eval_cell(&mut wb04, "Sheet1", 0, 0, "=WORKDAY.INTL(2957003,0,1)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb04, "Sheet1", 0, 0, "=WORKDAY.INTL(2955541,0,1)"),
        CellValue::Number(2955541.0)
    );

    // P50-T07: SUBTOTAL strict-Ref compile validation & AGGREGATE first_fnum-driven args[3]
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 5, "=AGGREGATE({14,9},4,B2:B3,C2)"),
        CellValue::Number(380.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 6).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 5, "=AGGREGATE({9,14},4,B2:B3,C2:C3)"),
        CellValue::Number(503.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 13, 6).unwrap(),
        CellValue::Number(380.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            14,
            5,
            "=AGGREGATE(9,4,B2:B3,{1,2},C2:C3)"
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 6).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.evaluate_formula_steps("Sheet1", 15, 5),
        Ok(vec![]) // unseeded cell
    );
    wb.set_cell_input("Sheet1", 15, 5, "=SUBTOTAL(9,1)")
        .unwrap();
    assert_eq!(
        wb.evaluate_formula_steps("Sheet1", 15, 5).unwrap(),
        vec![("=SUBTOTAL(9,1)".to_string(), 0, 0, "#VALUE!".to_string())]
    );

    // P50-T08: GETPIVOTDATA 3D #VALUE! & odd item_i array lifting
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            16,
            5,
            r#"=GETPIVOTDATA("Sales50",Sheet1:Sigma_50!A2)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            17,
            5,
            r#"=GETPIVOTDATA("Sales50",A2,"Region",{"North",#DIV/0!})"#
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 17, 6).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // P50-T09: CELL("format") trailing [$-409] on time & CELL("contents", blank)
    for (col, fmt, expected) in [
        (0u16, "h:mm:ss[$-409]", "D8"),
        (1u16, "h:mm[$-409]", "D9"),
        (2u16, "[$-409]h:mm:ss", "G"),
    ] {
        wb.set_cell_input("Sheet1", 25, col, "0.625").unwrap();
        let coord = CellCoord::new(25, col).unwrap();
        let json = serde_json::json!({ "num_format": fmt }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        let col_letter = (b'A' + col as u8) as char;
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                26,
                col,
                &format!(r#"=CELL("format",{col_letter}26)"#)
            ),
            CellValue::Text(expected.into()),
            "CELL(\"format\") time mismatch for {fmt}"
        );
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 27, 5, r#"=CELL("contents",A20)&"|p50""#),
        CellValue::Text("|p50".into())
    );
}

#[test]
fn pass51_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, CreateTableCommand, SetStyleCommand};
    use hms_excel_core::format::format_cell_display_value;
    use hms_excel_core::grid::{CalcMode, CellCoord, StylePatch};

    // P51-T01: Dynamic 2-cell circular cycles via INDIRECT & OFFSET across Manual and Auto modes
    for mode in [CalcMode::Manual, CalcMode::Auto] {
        let mut wb = Workbook::new();
        wb.set_calc_mode(mode);
        wb.set_cell_input("Sheet1", 24, 0, r#"=INDIRECT("B25")+11"#)
            .unwrap();
        wb.set_cell_input("Sheet1", 24, 1, r#"=INDIRECT("A25")+22"#)
            .unwrap();
        wb.set_cell_input("Sheet1", 25, 0, "=OFFSET(A26,0,1)+13")
            .unwrap();
        wb.set_cell_input("Sheet1", 25, 1, "=OFFSET(B26,0,-1)+24")
            .unwrap();
        if mode == CalcMode::Manual {
            wb.recalculate();
        }
        assert_eq!(
            wb.get_cell_value("Sheet1", 24, 0).unwrap(),
            CellValue::Number(11.0),
            "mode={mode:?} A25"
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 25, 0).unwrap(),
            CellValue::Number(13.0),
            "mode={mode:?} A26"
        );
        let (exp_b25, exp_b26) = if mode == CalcMode::Manual {
            (33.0, 37.0)
        } else {
            (0.0, 0.0)
        };
        assert_eq!(
            wb.get_cell_value("Sheet1", 24, 1).unwrap(),
            CellValue::Number(exp_b25),
            "mode={mode:?} B25"
        );
        assert_eq!(
            wb.get_cell_value("Sheet1", 25, 1).unwrap(),
            CellValue::Number(exp_b26),
            "mode={mode:?} B26"
        );
    }

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 0, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Price").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "50").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "B").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "80").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "C").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "60").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(3, 1).unwrap(),
            Some("Ledger51".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet2", 0, 0, "Code").unwrap();
    wb.set_cell_input("Sheet2", 0, 1, "Rate").unwrap();
    wb.set_cell_input("Sheet2", 1, 0, "X").unwrap();
    wb.set_cell_input("Sheet2", 1, 1, "0.05").unwrap();
    wb.set_cell_input("Sheet2", 2, 0, "Y").unwrap();
    wb.set_cell_input("Sheet2", 2, 1, "0.08").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 1).unwrap(),
            Some("Rates51".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();

    // P51-T02: INDIRECT resolves Excel Table StructuredRefs in both A1 & R1C1 modes
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            0,
            r#"=SUM(INDIRECT("Ledger51[Price]"))"#
        ),
        CellValue::Number(190.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            1,
            r#"=SUM(INDIRECT("Ledger51[Price]",FALSE))"#
        ),
        CellValue::Number(190.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            2,
            r#"=SUM(INDIRECT("Rates51[Rate]"))"#
        ),
        CellValue::Number(0.13)
    );

    // P51-T03: INDIRECT(..., FALSE) absolute Row:Cell / Cell:Col folding & relative modulo wraparound
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            0,
            r#"=SUM(INDIRECT("R2:R4C2",FALSE))"#
        ),
        CellValue::Number(190.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            1,
            r#"=SUM(INDIRECT("R4C2:C1",FALSE))"#
        ),
        CellValue::Number(60.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            2,
            r#"=INDIRECT("R[-999999]C1",FALSE)"#
        ),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 3, r#"=INDIRECT("R1C[-500]",FALSE)"#),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            4,
            r#"=INDIRECT("R[-1048576]C1",FALSE)"#
        ),
        CellValue::Error(ExcelError::Ref)
    );

    // P51-T04: XNPV Stage-1 scalar Text/Bool -> #VALUE! vs range/array -> #NUM!, XIRR guess precedence
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 0, r#"=XNPV(0,"bad51",{45000})"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 1, "=XNPV(0,TRUE,{45000})"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 2, r#"=XNPV(0,{"bad51"},{45000})"#),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 3, "=XIRR({-510},{45051},-2.51)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 4, "=XIRR({-510},{45051},51/0)"),
        CellValue::Error(ExcelError::Div0)
    );

    // P51-T05: RANDBETWEEN fractional brackets with no integer inside
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 0, "=RANDBETWEEN(51.1,51.9)"),
        CellValue::Number(52.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 1, "=RANDBETWEEN(-51.9,-51.1)"),
        CellValue::Number(-51.0)
    );

    // P51-T06: Missing propagation through CHOOSE/IFERROR/IFNA, IM*, PERCENTRANK*, PROB, FILTER
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            0,
            "=FVSCHEDULE(151,CHOOSE(1,,{0.1}))"
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 1, "=FVSCHEDULE(151,IFERROR(51/0,))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 2, r#"=IMSUB("3+4i",IF(TRUE,,))"#),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 3, "=IMABS(IF(TRUE,,))"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            4,
            "=PROB({1,2,3},{0.2,0.5,0.3},1,IF(TRUE,,))"
        ),
        CellValue::Number(0.2)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            5,
            "=FILTER({10;20},{FALSE;FALSE},IF(TRUE,,))"
        ),
        CellValue::Error(ExcelError::Calc)
    );

    // P51-T07: WORKDAY/WORKDAY.INTL 1904 start+days <= 2955541 check & final output up to 2957003
    let mut wb4 = Workbook::new();
    wb4.set_date_1904(true);
    assert_eq!(
        eval_cell(&mut wb4, "Sheet1", 0, 0, "=WORKDAY(2955540,1)"),
        CellValue::Number(2_955_543.0)
    );
    assert_eq!(
        eval_cell(&mut wb4, "Sheet1", 0, 1, "=WORKDAY(2955542,-1)"),
        CellValue::Number(2_955_540.0)
    );
    assert_eq!(
        eval_cell(&mut wb4, "Sheet1", 0, 2, "=WORKDAY(2955542,0)"),
        CellValue::Error(ExcelError::Num)
    );

    // P51-T08 & P51-T09: AGGREGATE arg1-lifted k & 3D k -> #VALUE!, GETPIVOTDATA non-spill Ref arg0
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 0, "=AGGREGATE(14,{4,5},B2:B4,B2:B3)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            0,
            "=AGGREGATE(14,4,B2:B4,Sheet1:Sheet2!B2)"
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 0, "=GETPIVOTDATA(A2:A3,A1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 0).unwrap(),
        CellValue::Empty
    );

    // P51-T10: CELL("format") lone h -> "G", [$-409] before AM/PM -> D9/D8
    for (col, fmt, expected) in [
        (0u16, "h", "G"),
        (1u16, "h AM/PM", "G"),
        (2u16, "h:mm[$-409] AM/PM", "D9"),
        (3u16, "h:mm:ss[$-409] AM/PM", "D8"),
        (4u16, "h:mm AM/PM[$-409]", "D7"),
    ] {
        wb.set_cell_input("Sheet1", 20, col, "0.5").unwrap();
        let coord = CellCoord::new(20, col).unwrap();
        let json = serde_json::json!({ "num_format": fmt }).to_string();
        let patch = StylePatch::from_json(&json).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        let col_letter = (b'A' + col as u8) as char;
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                21,
                col,
                &format!(r#"=CELL("format",{col_letter}21)"#)
            ),
            CellValue::Text(expected.into()),
            "CELL(\"format\") mismatch for {fmt}"
        );
    }

    // P51-T11: Bare [$-F800]/[$-F400], currency prefix [$$-F800], sec0 inheritance, neg-date ###
    assert!(matches!(
        eval_cell(&mut wb, "Sheet1", 22, 0, r#"=TEXT(51234,"[$-F800]")"#),
        CellValue::Text(s) if !s.is_empty()
    ));
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            1,
            r#"=TEXT(51234,"[$$-F800]yyyy-mm-dd")"#
        ),
        eval_cell(&mut wb, "Sheet1", 22, 0, r#"=TEXT(51234,"[$-F800]")"#)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            2,
            r#"=TEXT(0.5,"[>100][$-F800]dddd, mmmm dd, yyyy;[$-F400]h:mm:ss AM/PM")"#
        ),
        eval_cell(&mut wb, "Sheet1", 22, 3, r#"=TEXT(0.5,"[$-F800]")"#)
    );
    let neg_disp =
        format_cell_display_value(&CellValue::Number(-1.0), "[$-F800]yyyy-mm-dd", 40, false)
            .unwrap()
            .text;
    assert_eq!(neg_disp, "#".repeat(40));
}

#[test]
fn pass52_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, CreateTableCommand, SetStyleCommand};
    use hms_excel_core::format::format_cell_display_value;
    use hms_excel_core::grid::{CalcMode, CellCoord, StylePatch};

    // P52-T01: Iterative volatile INDIRECT/OFFSET self & 2-node circular convergence + Iterate=False freeze
    let mut wb_iter = Workbook::new();
    wb_iter.set_calc_mode(CalcMode::Manual);
    wb_iter.set_iterate(true);
    wb_iter.set_iterate_count(5).unwrap();
    wb_iter.set_iterate_delta(1e-9).unwrap();
    wb_iter
        .set_cell_input("Sheet1", 26, 0, r#"=1+0.5*INDIRECT("A27")"#)
        .unwrap();
    wb_iter
        .set_cell_input("Sheet1", 27, 0, "=1+0.5*OFFSET(A28,0,0)")
        .unwrap();
    wb_iter
        .set_cell_input("Sheet1", 28, 0, r#"=1+0.25*INDIRECT("B29")"#)
        .unwrap();
    wb_iter
        .set_cell_input("Sheet1", 28, 1, r#"=2+0.5*INDIRECT("A29")"#)
        .unwrap();
    wb_iter.recalculate();
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 26, 0).unwrap(),
        CellValue::Number(1.96875)
    );
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 27, 0).unwrap(),
        CellValue::Number(1.96875)
    );
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 28, 0).unwrap(),
        CellValue::Number(1.714263916015625)
    );
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 28, 1).unwrap(),
        CellValue::Number(2.8571319580078125)
    );
    wb_iter.set_iterate(false);
    wb_iter.recalculate();
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 26, 0).unwrap(),
        CellValue::Number(1.96875)
    );
    assert_eq!(
        wb_iter.get_cell_value("Sheet1", 28, 1).unwrap(),
        CellValue::Number(2.8571319580078125)
    );

    // P52-T02: Bare table name in Expr::Name (`=SUM(Ledger52)`) + DAG reactivity
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "Qty").unwrap();
    wb.set_cell_input("Sheet1", 0, 1, "Price").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "2").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "52").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "3").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "80").unwrap();
    let tbl_tl = CellCoord::new(0, 0).unwrap();
    let tbl_br = CellCoord::new(2, 1).unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            tbl_tl,
            tbl_br,
            Some("Ledger52".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, "=SUM(Ledger52)"),
        CellValue::Number(137.0)
    );
    wb.set_cell_input("Sheet1", 1, 1, "62").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 5, 0).unwrap(),
        CellValue::Number(147.0)
    );

    // P52-T03: R1C1 empty/sign-only brackets & whitespace around `:` in mixed Row:Cell / Cell:Col
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 3, r#"=INDIRECT("R[]C1",FALSE)"#),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 4, r#"=INDIRECT("R[+]C1",FALSE)"#),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 5, r#"=INDIRECT("R[-]C1",FALSE)"#),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            0,
            r#"=SUM(INDIRECT("R2 :R3C2",FALSE))"#
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            1,
            r#"=SUM(INDIRECT("R3C2 :C1",FALSE))"#
        ),
        CellValue::Error(ExcelError::Ref)
    );

    // P52-T04: XNPV/XIRR Stage-1 scalar date text & 1x1 Ref coercion
    wb.set_cell_input("Sheet1", 7, 0, "TRUE").unwrap(); // A8 = TRUE
    wb.set_cell_input("Sheet1", 7, 1, "=1/0").unwrap(); // B8 = #DIV/0!
    wb.set_cell_input("Sheet1", 7, 2, "45000").unwrap(); // C8 = 45000
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            0,
            r#"=XNPV(0.1052,"-520","2052-01-01")"#
        ),
        CellValue::Number(-520.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 1, "=XNPV(-0.52,B8,C8)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 2, "=XIRR(A8,C8,0.1)"),
        CellValue::Error(ExcelError::Value)
    );

    // P52-T05 & P52-T06: RANDBETWEEN array lifting & Missing preserved across array lifting
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            9,
            0,
            "=RANDBETWEEN({7.2,-7.8},{7.8,-7.2})"
        ),
        CellValue::Number(8.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 9, 1).unwrap(),
        CellValue::Number(-7.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            0,
            r#"=IMSUB({"5+12i","8-15i"},IF(TRUE,,))"#
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 10, 1).unwrap(),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 0, "=DEC2HEX({52,53},IFERROR(1/0,))"),
        CellValue::Text("34".into())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 11, 1).unwrap(),
        CellValue::Text("35".into())
    );

    // P52-T07: GETPIVOTDATA defers arg0 Ref dereference until pivot_table resolves to PivotTable
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 0, "=GETPIVOTDATA(B8,A2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 1, "=GETPIVOTDATA((A2,B2),A2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 2, "=GETPIVOTDATA(1/0,A2)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            3,
            "=GETPIVOTDATA(Sheet1:Sheet2!A2,A2)"
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P52-T08, P52-T09, P52-T10: quoted "$ " -> ",2-", [$-409] A/P -> "PM", Hijri B2 serial 60 -> ###
    wb.set_cell_input("Sheet1", 13, 0, "52345.5").unwrap();
    let c14 = CellCoord::new(13, 0).unwrap();
    let patch = StylePatch::from_json(
        &serde_json::json!({ "num_format": "\"$ \"#,##0.00;[Red]\"$ \"(#,##0.00)" }).to_string(),
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", c14, c14, patch)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 1, r#"=CELL("format",A14)"#),
        CellValue::Text(",2-".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            14,
            0,
            r#"=TEXT(0.71875,"h:mm:ss[$-409] A/P")"#
        ),
        CellValue::Text("5:15:00 PM".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            14,
            1,
            r#"=TEXT(0.71875,"[$-409]h:mm:ss a/p")"#
        ),
        CellValue::Text("5:15:00 PM".into())
    );
    let b2_60 = format_cell_display_value(&CellValue::Number(60.0), "B2yyyy-mm-dd", 20, false)
        .unwrap()
        .text;
    assert_eq!(b2_60, "#".repeat(20));

    // P52-T11: 1904 WORKDAY.INTL lifted holidays in-place xltypeStr -> xltypeNum mutation
    let mut wb4 = Workbook::new();
    wb4.set_date_1904(true);
    wb4.set_cell_input("Sheet1", 1, 9, "=DATE(2068,2,28)")
        .unwrap();
    wb4.set_cell_input("Sheet1", 2, 9, "=DATE(2068,3,1)")
        .unwrap();
    wb4.set_cell_input("Sheet1", 3, 9, "2068-03-05").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb4,
            "Sheet1",
            0,
            0,
            "=WORKDAY.INTL(DATE(2068,2,27),{4;4;4},1,J2:J4)"
        ),
        CellValue::Number(59966.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(59967.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(59967.0)
    );

    // P52-T12: Exact EXCEL.EXE 0x01430ff5 IMCOS / 0x014329bb IMSIN (exp(im) ± 1/exp(im))*0.5
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 0, r#"=IMCOS("1.52-0.52i")"#),
        CellValue::Text("0.0577952810815578+0.543052187070965i".into())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 1, r#"=IMCOS("1.52+0.52i")"#),
        CellValue::Text("0.0577952810815578-0.543052187070966i".into())
    );
}

#[test]
fn pass53_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, CreateTableCommand};
    use hms_excel_core::grid::{CalcMode, CellCoord, Workbook};

    // P53-T01: Workbook-wide outer iteration loop (coupled volatile/static SCCs + global MaxChange + multi-sheet order)
    let mut wbi = Workbook::new();
    wbi.set_calc_mode(CalcMode::Manual);
    wbi.set_iterate(true);
    wbi.set_iterate_count(3).unwrap();
    wbi.set_iterate_delta(1e-12).unwrap();
    wbi.set_cell_input("Sheet1", 12, 0, r#"=1+0.5*INDIRECT("A13")"#)
        .unwrap();
    wbi.set_cell_input("Sheet1", 12, 1, r#"=INDIRECT("A13")+0.5*INDIRECT("B13")"#)
        .unwrap();
    wbi.recalculate();
    assert_eq!(
        wbi.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Number(1.875)
    );
    assert_eq!(
        wbi.get_cell_value("Sheet1", 12, 1).unwrap(),
        CellValue::Number(3.25)
    );

    let mut wbi2 = Workbook::new();
    wbi2.set_calc_mode(CalcMode::Manual);
    wbi2.set_iterate(true);
    wbi2.set_iterate_count(5).unwrap();
    wbi2.set_iterate_delta(0.05).unwrap();
    wbi2.set_cell_input("Sheet1", 15, 0, r#"=INDIRECT("A16")+1"#)
        .unwrap();
    wbi2.set_cell_input("Sheet1", 15, 1, r#"=1+0.25*INDIRECT("B16")"#)
        .unwrap();
    wbi2.recalculate();
    assert_eq!(
        wbi2.get_cell_value("Sheet1", 15, 0).unwrap(),
        CellValue::Number(6.0)
    );
    assert_eq!(
        wbi2.get_cell_value("Sheet1", 15, 1).unwrap(),
        CellValue::Number(1.3330078125)
    );

    // Static coupled SCCs & downstream MaxChange must also obey workbook-wide outer loop
    let mut wbi3 = Workbook::new();
    wbi3.set_calc_mode(CalcMode::Manual);
    wbi3.set_iterate(true);
    wbi3.set_iterate_count(3).unwrap();
    wbi3.set_iterate_delta(1e-12).unwrap();
    wbi3.set_cell_input("Sheet1", 0, 0, "=1+0.5*A1").unwrap();
    wbi3.set_cell_input("Sheet1", 0, 1, "=A1+0.5*B1").unwrap();
    wbi3.recalculate();
    assert_eq!(
        wbi3.get_cell_value("Sheet1", 0, 0).unwrap(),
        CellValue::Number(1.875)
    );
    assert_eq!(
        wbi3.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Number(3.25)
    );
    // Cross-sheet iterative order follows case-insensitive Word-Sort sheet name ("Alpha53" < "Sheet1")
    // regardless of tab order (tab 0 = Sheet1, tab 1 = Alpha53).
    let mut wb_xs = Workbook::new();
    wb_xs.set_calc_mode(CalcMode::Manual);
    wb_xs.set_iterate(true);
    wb_xs.set_iterate_count(4).unwrap();
    wb_xs.set_iterate_delta(1e-9).unwrap();
    wb_xs.add_sheet_direct("Alpha53").unwrap();
    wb_xs
        .set_cell_input("Sheet1", 9, 0, r#"=1+0.25*INDIRECT("Alpha53!A1")"#)
        .unwrap();
    wb_xs
        .set_cell_input("Alpha53", 0, 0, r#"=2+0.5*INDIRECT("Sheet1!A10")"#)
        .unwrap();
    wb_xs.recalculate();
    assert_eq!(
        wb_xs.get_cell_value("Sheet1", 9, 0).unwrap(),
        CellValue::Number(1.714111328125)
    );
    assert_eq!(
        wb_xs.get_cell_value("Alpha53", 0, 0).unwrap(),
        CellValue::Number(2.8564453125)
    );

    // P53-T02: 1904 WORKDAY / WORKDAY.INTL days==0 early exit does NOT mutate shared holidays buffer
    let mut wb4 = Workbook::new();
    wb4.set_date_1904(true);
    wb4.set_cell_input("Sheet1", 1, 9, "=DATE(2068,2,28)")
        .unwrap();
    wb4.set_cell_input("Sheet1", 2, 9, "=DATE(2068,3,1)")
        .unwrap();
    wb4.set_cell_input("Sheet1", 3, 9, "2068-03-05").unwrap();
    wb4.set_cell_input("Sheet1", 4, 9, "2068-03-06").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb4,
            "Sheet1",
            0,
            0,
            "=WORKDAY(DATE(2068,2,27),{0;4;4},J2:J5)"
        ),
        CellValue::Number(59958.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Number(59966.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Number(59968.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb4,
            "Sheet1",
            0,
            1,
            "=WORKDAY.INTL(DATE(2068,2,27),{0.9;4;4},1,J2:J5)"
        ),
        CellValue::Number(59958.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 1, 1).unwrap(),
        CellValue::Number(59966.0)
    );
    assert_eq!(
        wb4.get_cell_value("Sheet1", 2, 1).unwrap(),
        CellValue::Number(59968.0)
    );

    // P53-T03..T08 on 1900 WB
    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 0, "=1/0").unwrap(); // A1 = #DIV/0!
    wb.set_cell_input("Sheet1", 1, 0, "=NA()").unwrap(); // A2 = #N/A
    wb.set_cell_input("Sheet1", 2, 0, "TRUE").unwrap(); // A3 = TRUE
    wb.set_cell_input("Sheet1", 3, 0, "bad53").unwrap(); // A4 = "bad53"
    wb.set_cell_input("Sheet1", 4, 0, "106").unwrap(); // A5 = 106 (numeric)
    wb.set_cell_input("Sheet1", 5, 0, r#"="106""#).unwrap(); // A6 = "106" (text value)
                                                             // A7 = BLANK

    // P53-T03: IRR guess validation before flows.len() < 2 & Ref/Array errors -> #VALUE!
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, "=IRR(A1,0.1)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 2, "=IRR(A2,0.1)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 2, "=IRR(A3,-1.53)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, "=IRR(A4,-1.53)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 2, "=IRR(A1,-1.53)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 2, "=IRR(A1,A2)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 2, "=IRR(1/0,A2)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 7, 2, "=IRR(A3,0.1)"),
        CellValue::Error(ExcelError::Num)
    );

    // P53-T04 & P53-T05: FVSCHEDULE & SERIESSUM Stage-1 CoerceMulti on 1x1 Ref & scalars
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 0, 3, "=FVSCHEDULE(153,A6)"),
        16371.0,
        1e-12,
        "FVSCHEDULE 1x1 numeric text",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 1, 3, r#"=FVSCHEDULE(153,"0.05")"#),
        160.65,
        1e-12,
        "FVSCHEDULE scalar numeric text",
    );
    assert_approx(
        &eval_cell(&mut wb, "Sheet1", 2, 3, "=SERIESSUM(2,1,1,A6)"),
        212.0,
        1e-12,
        "SERIESSUM 1x1 numeric text",
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 3, "=SERIESSUM(0,-1,1,A7)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 3, "=SERIESSUM(0,-1,1,A7:A8)"),
        CellValue::Number(0.0)
    );

    // P53-T06: BETA.DIST / BETA.INV / BINOM.DIST.RANGE dynamic Missing (IF(TRUE,,), IFERROR(1/0,))
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            0,
            4,
            "=BETA.DIST({0.25,0.53},2,3,TRUE,IF(TRUE,,),IFERROR(1/0,))",
        ),
        0.26171875,
        1e-12,
        "BETA.DIST lifted missing A/B slot 0",
    );
    assert_approx(
        &wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        0.73109843,
        1e-8,
        "BETA.DIST lifted missing A/B slot 1",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            1,
            4,
            "=BETA.DIST(0.25,2,3,TRUE,IF(TRUE,,),IFERROR(1/0,))",
        ),
        0.26171875,
        1e-12,
        "BETA.DIST direct missing A/B",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            2,
            4,
            "=BETA.INV(0.26171875,2,3,IF(TRUE,,),IFERROR(1/0,))",
        ),
        0.25,
        1e-12,
        "BETA.INV direct missing A/B",
    );
    assert_approx(
        &eval_cell(
            &mut wb,
            "Sheet1",
            3,
            4,
            "=BINOM.DIST.RANGE(10,0.5,3,IF(TRUE,,))",
        ),
        0.1171875,
        1e-12,
        "BINOM.DIST.RANGE direct missing k2",
    );

    // P53-T07: Hijri B2[$-LCID] locale-specific month & weekday names
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(45053,"B2[$-409]dd mmmm yyyy")&"|53""#
        ),
        CellValue::Text("17 Shawwal 1444|53".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            4,
            r#"=TEXT(45053,"B2[$-409]dddd dd mmmm yyyy")"#
        ),
        CellValue::Text("AlAhad 17 Shawwal 1444".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            4,
            r#"=TEXT(45053,"B2[$-40C]dddd dd mmmm yyyy")"#
        ),
        CellValue::Text("dimanche 17 Chaoual 1444".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            4,
            r#"=TEXT(45053,"B2[$-409]dd mmmmm yyyy")"#
        ),
        CellValue::Text("17 S 1444".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            4,
            r#"=TEXT(45053,"B2[$-409]dd mmm yyyy")"#
        ),
        CellValue::Text("17 \u{0634}\u{0648}\u{0627}\u{0644} 1444".into())
    );

    // P53-T08: Direct missing-sheet bare table ref returns #NAME? while structured ref / INDIRECT keep #REF!
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 10, 6, "Price").unwrap();
    wb.set_cell_input("Sheet1", 11, 6, "10").unwrap();
    wb.set_cell_input("Sheet1", 12, 6, "20").unwrap();
    let t_tl = CellCoord::new(10, 6).unwrap();
    let t_br = CellCoord::new(12, 6).unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            t_tl,
            t_br,
            Some("Ledger53".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 0, "=SUM(NoSheet53!Ledger53)"),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 0, "=SUM(NoSheet53!Ledger53[Price])"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            0,
            r#"=SUM(INDIRECT("NoSheet53!Ledger53"))"#
        ),
        CellValue::Error(ExcelError::Ref)
    );
}

#[test]
fn pass54_remediation_parity() {
    use hms_excel_core::grid::{CalcMode, CellCoord, DefinedName, Workbook};
    // P54-T01: Unified workbook-wide iterative loop across coupled static & volatile cycles
    let mut wb_it = Workbook::new();
    wb_it.set_calc_mode(CalcMode::Manual);
    wb_it.set_iterate(true);
    wb_it.set_iterate_count(3).unwrap();
    wb_it.set_iterate_delta(1e-12).unwrap();
    wb_it
        .set_cell_input("Sheet1", 4, 0, "=1+0.5*Sheet1!A5")
        .unwrap();
    wb_it
        .set_cell_input("Sheet1", 4, 1, r#"=Sheet1!A5+0.5*INDIRECT("Sheet1!B5")"#)
        .unwrap();
    wb_it
        .set_cell_input("Sheet1", 4, 2, "=Sheet1!B5+0.25*Sheet1!C5")
        .unwrap();
    wb_it.recalculate();
    assert_eq!(
        wb_it.get_cell_value("Sheet1", 4, 0).unwrap(),
        CellValue::Number(1.875)
    );
    assert_eq!(
        wb_it.get_cell_value("Sheet1", 4, 1).unwrap(),
        CellValue::Number(3.25)
    );
    assert_eq!(
        wb_it.get_cell_value("Sheet1", 4, 2).unwrap(),
        CellValue::Number(4.078125)
    );
    wb_it.set_iterate_count(10).unwrap();
    wb_it.set_iterate_delta(0.05).unwrap();
    wb_it
        .set_cell_input("Sheet1", 7, 0, r#"=1+0.1*INDIRECT("A8")"#)
        .unwrap();
    wb_it.set_cell_input("Sheet1", 7, 1, "=A8*1000").unwrap();
    wb_it.recalculate();
    assert_eq!(
        wb_it.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(1.111111)
    );
    assert_eq!(
        wb_it.get_cell_value("Sheet1", 7, 1).unwrap(),
        CellValue::Number(1111.1109999999999)
    );

    // P54-T02..T10 on 1900 WB
    let mut wb = Workbook::new();
    wb.add_sheet_direct("Zeta54").unwrap();
    wb.set_cell_input("Sheet1", 0, 0, "-100").unwrap();
    wb.set_cell_input("Zeta54", 0, 0, "50").unwrap();
    wb.set_cell_input("Sheet1", 17, 4, "-100").unwrap();
    wb.set_cell_input("Sheet1", 18, 4, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 19, 4, "60").unwrap();
    wb.set_cell_input("Sheet1", 20, 4, "70").unwrap();
    for i in 1..=12u32 {
        wb.set_cell_input("Sheet1", i, 13, &format!("{i}")).unwrap();
        wb.set_cell_input("Sheet1", i, 15, &format!("{}", i * 8 + (i % 3)))
            .unwrap();
        wb.set_cell_input("Sheet1", i, 17, &format!("{}", 45000 + i * 30))
            .unwrap();
        wb.set_cell_input("Sheet1", i, 18, &format!("{}", 100 + i * 5 + (i % 2) * 10))
            .unwrap();
    }
    // P54-T02: IRR rejects 3D refs with #VALUE! before guess
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, "=IRR(Sheet1:Zeta54!A1,0.1)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 1, "=IRR(Sheet1:Zeta54!A1,NA())"),
        CellValue::Error(ExcelError::Value)
    );

    // P54-T03: MIRR evaluates fin_rate & reinv_rate before scanning values Ref/Array
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 1, "=MIRR(E18:E21,NA(),0.12)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=MIRR(E18:E21,0.08,NA())"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 1, "=MIRR(1/0,NA(),0.12)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, "=MIRR(IF(TRUE,,),NA(),0.12)"),
        CellValue::Error(ExcelError::Value)
    );

    // P54-T04 & P54-T05: FORECAST.ETS* and LINEST/LOGEST/TREND/GROWTH treat Missing as omitted
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            1,
            "=FORECAST.ETS.SEASONALITY(S2:S13,R2:R13,IF(TRUE,,),IF(TRUE,,))"
        ),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            7,
            1,
            "=FORECAST.ETS(45500,S2:S13,R2:R13,IF(TRUE,,),IF(TRUE,,),IF(TRUE,,))"
        ),
        CellValue::Number(190.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            1,
            "=INDEX(LINEST(P2:P13,IF(TRUE,,),IF(TRUE,,),IF(TRUE,,)),1,1)"
        ),
        CellValue::Number(7.972027972027972)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            9,
            1,
            "=INDEX(TREND(P2:P13,N2:N13,IF(TRUE,,),IF(TRUE,,)),1,1)"
        ),
        CellValue::Number(9.153846153846159)
    );

    // P54-T06 & P54-T07: Hijri ar-EG (0x0C01) ASCII space vs ar-SA (0x0401) NBSP & Gregorian [$-LCID]
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            1,
            r#"=TEXT(45200,"B2[$-C01]dddd mmmm mmmmm")"#
        ),
        CellValue::Text("\u{0627}\u{0644}\u{0623}\u{062d}\u{062f} \u{0631}\u{0628}\u{064a}\u{0639} \u{0627}\u{0644}\u{0623}\u{0648}\u{0644} \u{0631}".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            1,
            r#"=TEXT(45414,"[$-40C]B2dddd dd mmmm yyyy")"#
        ),
        CellValue::Text("jeudi 02 mai 2024".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            1,
            r#"=TEXT(45414,"[$-407]dddd, mmmm dd, yyyy")"#
        ),
        CellValue::Text("Donnerstag, Mai 02, 2024".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            13,
            1,
            r#"=TEXT(45414,"[$-411]dddd, mmmm dd, yyyy")"#
        ),
        CellValue::Text("\u{6728}\u{66dc}\u{65e5}, 5\u{6708} 02, 2024".into())
    );

    // P54-T08 & P54-T09: Existing-sheet qualified lookup fallback, missing-sheet range spill & ISREF
    let mk_dn = |n: &str, f: &str| DefinedName {
        name: n.to_string(),
        scope: None,
        formula_or_ref: f.to_string(),
        comment: String::new(),
        hidden: false,
    };
    wb.set_defined_name_direct(mk_dn("WbName54", "=162"))
        .unwrap();
    wb.set_defined_name_direct(mk_dn("WbBadSheet54", "=NoSheet54!$A$2"))
        .unwrap();
    wb.set_defined_name_direct(mk_dn("WbBadRange54", "=NoSheet54!$A$2:$B$3"))
        .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 14, 1, "=Sheet1!WbName54"),
        CellValue::Number(162.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 1, "=Zeta54!WbName54"),
        CellValue::Number(162.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 16, 1, "=Sheet1!WbBadSheet54"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 17, 1, "=ISREF(WbBadSheet54)"),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 18, 1, "=ROWS(WbBadRange54)"),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 0, "=NoSheet54!A1:B2"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(22, 0).unwrap()),
        Some((22, 0, 23, 1))
    );

    // P54-T10: Database D* direct scalar error propagation & EvalValue::Missing on DCOUNT/DCOUNTA
    wb.set_cell_input("Sheet1", 1, 5, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 1, 6, "Val").unwrap();
    wb.set_cell_input("Sheet1", 2, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 2, 6, "10").unwrap();
    wb.set_cell_input("Sheet1", 3, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 3, 6, "20").unwrap();
    wb.set_cell_input("Sheet1", 5, 5, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 6, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 7, 5, "=1/0").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 25, 0, "=DSUM(F2:G4,1/0,F6:F7)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 0, "=DSUM(F2:G4,F8,F6:F7)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 27, 0, "=DCOUNT(F2:G4,IF(TRUE,,),F6:F7)"),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 28, 0, "=DCOUNTA(F2:G4,IF(TRUE,,),F6:F7)"),
        CellValue::Number(2.0)
    );
}

#[test]
fn pass55_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, DefinedName, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2_55").unwrap();

    // Seed sample ranges
    for (r, v) in [(0, "-100"), (1, "60"), (2, "60"), (3, "10"), (4, "20")] {
        wb.set_cell_input("Sheet1", r, 0, v).unwrap();
    }
    wb.set_cell_input("Sheet1", 0, 1, "1").unwrap();
    wb.set_cell_input("Sheet1", 1, 1, "2").unwrap();
    wb.set_cell_input("Sheet1", 2, 1, "4").unwrap();
    wb.set_cell_input("Sheet1", 3, 1, "8").unwrap();
    // C1 blank, C2="bad"
    wb.set_cell_input("Sheet1", 1, 2, "bad").unwrap();

    // P55-T01: IRR / MIRR deferred missing-sheet Ref check & MIRR non-numeric scalar skip
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 0, "=IRR(NoSuch55!A1:A3,NA())"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 1, "=IRR(NoSuch55!A1:A3,0.1)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 2, "=MIRR(NoSuch55!A1:A3,NA(),0.13)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 3, "=MIRR(NoSuch55!A1:A3,0.11,0.13)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 4, r#"=MIRR("abc55",0.11,0.13)"#),
        CellValue::Error(ExcelError::Div0)
    );

    // P55-T02: LINEST/LOGEST/TREND/GROWTH dim mismatch #REF! before cells, 3D #VALUE!, union #REF!
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 0, "=LINEST(B1:B4,C1,TRUE,FALSE)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 1, "=LINEST(Sheet1:Sheet2_55!B1:B4)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 2, "=LINEST((B1:B2,B3:B4))"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 11, 3, "=TREND(B1:B4,C1)"),
        CellValue::Error(ExcelError::Ref)
    );

    // P55-T03: Database D* direct scalar error precedence before 1-row db/crit #VALUE!
    wb.set_cell_input("Sheet1", 0, 5, "Item").unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "Qty").unwrap();
    wb.set_cell_input("Sheet1", 1, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 1, 6, "10").unwrap();
    wb.set_cell_input("Sheet1", 5, 5, "Item").unwrap();
    wb.set_cell_input("Sheet1", 6, 5, "A").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 0, "=DSUM(F1:G2,1/0,NA())"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 1, "=DSUM(F1:G2,1/0,F6:F6)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 2, "=DSUM(F1:G1,1/0,F6:F7)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 3, "=DCOUNT(F1:G1,,NA())"),
        CellValue::Error(ExcelError::Na)
    );

    // P55-T04: First-class missing single-sheet Ref preservation & spill
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 14, 0, "=CHOOSE(1,NoSuch55!A1:B2,A1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(14, 0).unwrap()),
        Some((14, 0, 15, 1))
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 17, 0, "=IFERROR(NoSuch55!A1:B2,99)"),
        CellValue::Number(99.0)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(17, 0).unwrap()),
        Some((17, 0, 18, 1))
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 0, "=@NoSuch55!A1:B2"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            1,
            "=ISREF(CHOOSE(1,NoSuch55!A1:C2,A1))"
        ),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            2,
            "=ROWS(CHOOSE(1,NoSuch55!A1:C2,A1))"
        ),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            20,
            3,
            "=AREAS((NoSuch55!A1,NoSuch55!B2))"
        ),
        CellValue::Number(2.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 4, "=TYPE(NoSuch55!A1:C2)"),
        CellValue::Number(64.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 5, "=COUNTA(NoSuch55!A1:B2)"),
        CellValue::Number(4.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 6, "=COUNT(NoSuch55!A1:B2)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 7, "=ISFORMULA(NoSuch55!A1:B2)"),
        CellValue::Error(ExcelError::Na)
    );

    // P55-T05: Bit-exact WEIBULL.DIST(105, 20, 100, FALSE) (`0x3fa238b41e2c8fb0`, 0 ULP)
    let wb_pdf = eval_cell(&mut wb, "Sheet1", 21, 0, "=WEIBULL.DIST(105,20,100,FALSE)");
    match wb_pdf {
        CellValue::Number(v) => assert_eq!(
            v.to_bits(),
            0x3fa2_38b4_1e2c_8fb0_u64,
            "WEIBULL.DIST(105,20,100,FALSE) got 0x{:016x}",
            v.to_bits()
        ),
        other => panic!("expected Number, got {other:?}"),
    }

    // P55-T06: SUMPRODUCT 31+ arguments up to 255
    let sp31 = format!("=SUMPRODUCT({})", vec!["1"; 31].join(","));
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 1, &sp31),
        CellValue::Number(1.0)
    );

    // P55-T07 / P55-T08 / P55-T09 / P55-T10: Calendar, LCID & native digit parity
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            0,
            r#"=TEXT(45455,"B2[$-0001]dddd, dd mmmm yyyy")"#
        ),
        CellValue::Text("الأربعاء, 06 الأربعاء 1445".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            1,
            r#"=TEXT(45455,"[$-0001]dddd, dd mmmm yyyy")"#
        ),
        CellValue::Text("Wednesday, 12 June 2024".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            2,
            r#"=TEXT(45455,"[$-1401]dd mmmm yyyy")"#
        ),
        CellValue::Text("12 يونيو 2024".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            3,
            r#"=TEXT(45455,"[$-170C01]dd mmmm yyyy")"#
        ),
        CellValue::Text("06 ذو\u{00a0}الحجة 1445".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            4,
            r#"=TEXT(45362,"[$-170401]dd mmmm yyyy")"#
        ),
        CellValue::Text("01 رمضان 1445".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            22,
            5,
            r#"=TEXT(45455,"[$-60C01]mmm dd yyyy")"#
        ),
        CellValue::Text("ذو الحجة 06 1445".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            0,
            r#"=TEXT(45455,"[$-D07041E]dddd, dd mmmm yyyy")"#
        ),
        CellValue::Text("พุธ, ๑๒ มิถุนายน ๒๕๖๗".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            1,
            r#"=TEXT(45455,"[$-41E]bbbb-mm-dd")"#
        ),
        CellValue::Text("2024-06-12".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            2,
            r#"=TEXT(45455,"[$-30411]ggge/mm/dd")"#
        ),
        CellValue::Text("令和6/06/12".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            3,
            r#"=TEXT(45455,"[$-30411]yyyy/mm/dd")"#
        ),
        CellValue::Text("06/06/12".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            4,
            r#"=TEXT(45455,"[$-8040D]dd mmmm yyyy")"#
        ),
        CellValue::Text("06 סיון 5784".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            5,
            r#"=TEXT(45455,"[$-160429]dd mmmm yyyy")"#
        ),
        CellValue::Text("23 خرداد 1403".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            6,
            r#"=TEXT(45455,"[$-50412]yyyy-mm-dd")"#
        ),
        CellValue::Text("4357-06-12".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            0,
            r#"=TEXT(45455,"[$-0405]ddd, mmm, mmmmm")"#
        ),
        CellValue::Text("st, VI, č".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            1,
            r#"=TEXT(45455,"[$-0414]ddd, mmm, mmmmm")"#
        ),
        CellValue::Text("ons, jun, j".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            2,
            r#"=TEXT(45455,"[$-041B]ddd, mmm, mmmmm")"#
        ),
        CellValue::Text("st, 6, j".into())
    );

    // P55-T11: CELL("width") Calibri 11pt GDI measurement on Arabic B2[$-C01] & Thai [$-7041E]
    wb.set_cell_input("Sheet1", 3, 4, "987654321098.55")
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 4, "45455").unwrap();
    wb.set_cell_input("Sheet1", 5, 4, "45455").unwrap();
    for (r, nf) in [
        (3u32, "$#,##0.00"),
        (4u32, "B2[$-C01]dddd, dd mmmm yyyy"),
        (5u32, "[$-7041E]dd mmmm yyyy"),
    ] {
        let c = CellCoord::new(r, 4).unwrap();
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"{nf}"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", c, c, patch)),
            &mut wb,
        )
        .unwrap();
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 25, 0, r#"=INDEX(CELL("width",E4),1,1)"#),
        CellValue::Number(20.0)
    );

    // P55-T12: Compile-time workbook-scoped binding for `Sheet2_55!DynShadow55`
    wb.set_defined_name_direct(DefinedName {
        name: "DynShadow55".to_string(),
        scope: None,
        formula_or_ref: "=260".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 26, 0, "=Sheet2_55!DynShadow55")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 26, 0).unwrap(),
        CellValue::Number(260.0)
    );
    wb.set_defined_name_direct(DefinedName {
        name: "DynShadow55".to_string(),
        scope: Some("Sheet2_55".to_string()),
        formula_or_ref: "=9955".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 26, 0).unwrap(),
        CellValue::Number(260.0)
    );
    wb.set_cell_input("Sheet1", 26, 1, "=Sheet2_55!DynShadow55")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 26, 1).unwrap(),
        CellValue::Number(9955.0)
    );
}

#[test]
fn pass56_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::format::format_cell_display_value;
    use hms_excel_core::formula::parse_formula;
    use hms_excel_core::grid::{CellCoord, DefinedName, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2_56").unwrap();

    // Seed numeric & error ranges
    wb.set_cell_input("Sheet1", 0, 0, "=1/0").unwrap(); // A1 = #DIV/0!
    wb.set_cell_input("Sheet1", 1, 0, "bad").unwrap(); // A2 = "bad"
    wb.set_cell_input("Sheet1", 2, 0, "").unwrap(); // A3 = blank
    for (r, (y, x1, x2)) in [
        (1u32, ("2", "1", "10")),
        (2, ("4", "2", "11")),
        (3, ("8", "3", "13")),
        (4, ("16", "4", "17")),
    ] {
        wb.set_cell_input("Sheet1", r, 10, y).unwrap(); // K2:K5
        wb.set_cell_input("Sheet1", r, 11, x1).unwrap(); // L2:L5
        wb.set_cell_input("Sheet1", r, 12, x2).unwrap(); // M2:M5
    }
    wb.set_cell_input("Sheet1", 9, 10, "=1/0").unwrap(); // K10 = #DIV/0!
    wb.set_cell_input("Sheet1", 10, 10, "2").unwrap();
    wb.set_cell_input("Sheet1", 11, 10, "3").unwrap();
    wb.set_cell_input("Sheet1", 12, 10, "4").unwrap();
    for (r, d) in [(1u32, "45000"), (2, "45030"), (3, "45060"), (4, "45090")] {
        wb.set_cell_input("Sheet1", r, 9, d).unwrap(); // J2:J5
    }

    // P56-T01: NPV direct scalar arg precedence before missing-sheet Ref & XNPV rate<=0 #NUM!
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 0, "=NPV(0.113,NoSuch56!B16:B19,1/0)"),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 1, "=NPV(0.113,NoSuch56!B16:B19,A1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 2, "=XNPV(-1,NoSuch56!B16:B19,J2:J5)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 3, "=XNPV(-1,NoSuch56!B16:B19,NA())"),
        CellValue::Error(ExcelError::Na)
    );

    // P56-T02: LINEST/LOGEST/TREND/GROWTH 4-step pre-eval -> shape -> cells pipeline
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 0, "=LINEST(NoSuch56!K2:K5,NA())"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            21,
            1,
            "=LINEST(K2:K5,NoSuch56!L2:L5,NA())"
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 2, "=LINEST(K10:K13,A2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 3, "=TREND(K2:K5,L2:M5,A1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 4, "=GROWTH(K2:K5,L2:M5,A2)"),
        CellValue::Error(ExcelError::Ref)
    );

    // P56-T03: All 12 D* compile-time strict Ref on arg0 & no multi-cell Ref lift on arg1
    assert!(parse_formula("=DSUM(1/0,NA(),SQRT(-56))").is_err());
    assert!(parse_formula("=DCOUNT(1+1,3,F11:G12)").is_err());
    assert!(parse_formula("=DGET(NA(),3,F11:G12)").is_err());
    wb.set_cell_input("Sheet1", 1, 5, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 1, 6, "Val").unwrap();
    wb.set_cell_input("Sheet1", 2, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 2, 6, "100").unwrap();
    wb.set_cell_input("Sheet1", 3, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 3, 6, "300").unwrap();
    wb.set_cell_input("Sheet1", 10, 5, "Cat").unwrap();
    wb.set_cell_input("Sheet1", 11, 5, "A").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 0, "=DSUM(F2:G4,F2:G2,F11:F12)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 22, 1, "=DSUM(F2:G4,{1,2},F11:F12)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 22, 2).unwrap(),
        CellValue::Number(400.0)
    );

    // P56-T04: Missing single-sheet Ref in CELL (#N/A), SUBTOTAL, AGGREGATE, Union, Intersect
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 0, r#"=CELL("row",NoSuch56!B4)"#),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 1, "=SUBTOTAL(9,NoSuch56!A1:C2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 2, "=SUBTOTAL(3,NoSuch56!A1:C2)"),
        CellValue::Number(6.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 3, "=AGGREGATE(9,6,NoSuch56!A1:C2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 7, "=MEDIAN(NoSuch56!A1:C2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 23, 8, "=AGGREGATE(9,6,NoSuch56!A1:C2)"),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            4,
            "=ISREF((NoSuch56!A1,NoSuch56!B2))"
        ),
        CellValue::Bool(true)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            5,
            "=ISREF((NoSuch56!A1,NoSuchOther56!B2))"
        ),
        CellValue::Bool(false)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            23,
            6,
            "=AREAS((NoSuch56!A1,NoSuchOther56!B2))"
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P56-T05: Native-digit substitution preserves quoted/escaped literals
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            0,
            r#"=TEXT(56789,"[$-2000409]""ID90:"" #,##0")"#
        ),
        CellValue::Text("ID90: ٥٦,٧٨٩".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            1,
            r#"=TEXT(56789,"[$-2000409]0""a1b2""0")"#
        ),
        CellValue::Text("٥٦٧٨a1b2٩".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            24,
            2,
            r#"=TEXT(45512,"[$-2000409]yyyy""-99-""mm""-00-""dd")"#
        ),
        CellValue::Text("٢٠٢٤-99-٠٨-00-٠٨".into())
    );

    // P56-T06: Japanese [$-411] g/e activation & Taiwan [$-40404] 4-digit yy
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            25,
            0,
            r#"=TEXT(45512,"[$-411]g|gg|ggg|e|ee|yy|yyyy")"#
        ),
        CellValue::Text("R|令|令和|6|06|06|06".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            25,
            1,
            r#"=TEXT(45512,"[$-411]e|yy|yyyy")"#
        ),
        CellValue::Text("6|24|2024".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            25,
            2,
            r#"=TEXT(45512,"[$-40404]yy/mm/dd")"#
        ),
        CellValue::Text("2024/08/08".into())
    );

    // P56-T07: Hebrew 0x08 (EN/HE + no mmmmm truncation), Persian 0x16 (EN/FR), Thai 0x07
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            26,
            0,
            r#"=TEXT(45366,"[$-8040D]d/m/yy|mmm|mmmmm|ddd|dddd")"#
        ),
        CellValue::Text("5/7/84|אדר ב|אדר ב|ו|יום\u{00A0}שישי".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            26,
            1,
            r#"=TEXT(45366,"[$-80409]dd mmmm yyyy")"#
        ),
        CellValue::Text("05 AdarII 5784".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            26,
            2,
            r#"=TEXT(45736,"[$-160409]dd mmmm yyyy")"#
        ),
        CellValue::Text("30 Esfand 1403".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            26,
            3,
            r#"=TEXT(45512,"[$-70409]dddd, dd mmmm yyyy")"#
        ),
        CellValue::Text("พฤหัสบดี, 08 สิงหาคม 2567".into())
    );

    // P56-T08: Arabic 17 LCIDs, UmAlQura 64970 cutoff, French 0x17 Title-Case weekdays
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            27,
            0,
            r#"=TEXT(45512,"[$-1801]dddd|ddd|mmmm|mmm|mmmmm")"#
        ),
        CellValue::Text("الخميس|الخميس|أغسطس|أغسطس|أ".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            27,
            1,
            r#"=TEXT(64970,"[$-170401]dd mmmm yyyy")"#
        ),
        CellValue::Text("01 محرم 1501".into())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            27,
            2,
            r#"=TEXT(45512,"[$-17040C]dddd, dd mmmm yyyy")"#
        ),
        CellValue::Text("Jeudi, 04 Safar 1446".into())
    );

    // P56-T09: Narrow-column `#`-fill for explicit widths
    assert_eq!(
        format_cell_display_value(&CellValue::Number(567890123.45), "$#,##0.00", 6, false)
            .unwrap()
            .text,
        "######"
    );
    assert_eq!(
        format_cell_display_value(&CellValue::Number(45512.0), "dddd, mmmm dd, yyyy", 8, false)
            .unwrap()
            .text,
        "########"
    );
    assert_eq!(
        format_cell_display_value(&CellValue::Number(123456.0), "#,##0", 7, false)
            .unwrap()
            .text,
        "123,456"
    );

    // P56-T10: Thai native-digit Uniscribe width & Japanese era width
    wb.set_cell_input("Sheet1", 3, 14, "45512").unwrap(); // O4
    let c_o4 = CellCoord::new(3, 14).unwrap();
    let patch_th =
        StylePatch::from_json(r#"{"num_format":"[$-D07041E]dddd, dd mmmm yyyy"}"#).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", c_o4, c_o4, patch_th)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 28, 0, r#"=INDEX(CELL("width",O4),1,1)"#),
        CellValue::Number(28.0)
    );

    // P56-T11: Compile-time ScopedName binding on BOTH cells & DefinedNames (`Workbook` & `SheetLocal`)
    wb.set_defined_name_direct(DefinedName {
        name: "DynShadow56".to_string(),
        scope: None,
        formula_or_ref: "=266".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "OuterWrap56".to_string(),
        scope: None,
        formula_or_ref: "=Sheet2_56!DynShadow56".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 29, 0, "=OuterWrap56").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 0).unwrap(),
        CellValue::Number(266.0)
    );
    // Add Sheet2_56!DynShadow56 -> OuterWrap56 stays 266; newly entered cell binds SheetLocal (9956)
    wb.set_defined_name_direct(DefinedName {
        name: "DynShadow56".to_string(),
        scope: Some("Sheet2_56".to_string()),
        formula_or_ref: "=9956".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 0).unwrap(),
        CellValue::Number(266.0)
    );
    wb.set_cell_input("Sheet1", 29, 1, "=Sheet2_56!DynShadow56")
        .unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 1).unwrap(),
        CellValue::Number(9956.0)
    );
    // Delete Sheet2_56!DynShadow56 -> OuterWrap56 stays 266; SheetLocal-bound cell yields #NAME?
    wb.remove_defined_name_direct("DynShadow56", Some("Sheet2_56"))
        .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 0).unwrap(),
        CellValue::Number(266.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 1).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    // Re-add Sheet2_56!DynShadow56 = 7756 -> SheetLocal-bound cell recovers to 7756!
    wb.set_defined_name_direct(DefinedName {
        name: "DynShadow56".to_string(),
        scope: Some("Sheet2_56".to_string()),
        formula_or_ref: "=7756".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 0).unwrap(),
        CellValue::Number(266.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 29, 1).unwrap(),
        CellValue::Number(7756.0)
    );
}

#[test]
fn pass57_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, DefinedName, StylePatch};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2_57").unwrap();

    // Seed cashflows, dates, regression, DB criteria
    for (r, v) in [-570.0_f64, 165.0, 205.0, 295.0].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 1, &v.to_string())
            .unwrap();
    }
    for (r, off) in [0.0_f64, 180.0, 365.0, 730.0].into_iter().enumerate() {
        wb.set_cell_input("Sheet1", r as u32, 2, &(45362.0 + off).to_string())
            .unwrap();
    }
    wb.set_cell_input("Sheet1", 0, 0, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "FALSE").unwrap();
    wb.set_cell_input("Sheet1", 2, 0, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 3, 0, "=NA()").unwrap();

    // P57-T01: XIRR deferred missing-sheet Ref precedence
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 0, "=XIRR(NoSuch57!B1:B4,C1:C4,-1.5)"),
        CellValue::Error(ExcelError::Num)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 1, "=XIRR(NoSuch57!B1:B4,NA(),0.1)"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 2, "=XIRR(B1:B4,NoSuch57!C1:C4,-1.5)"),
        CellValue::Error(ExcelError::Num)
    );

    // P57-T04D clean workbook BEFORE any array-coercion function touches NoSuch57Clean
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            3,
            "=AGGREGATE(9,6,NoSuch57Clean!A1:C2)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            4,
            "=AGGREGATE(3,6,NoSuch57Clean!A1:C2)"
        ),
        CellValue::Number(6.0)
    );
    // Once MEDIAN touches NoSuch57Clean, workbook materializes its external-sheet cache block
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 5, "=MEDIAN(NoSuch57Clean!A1:C2)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            6,
            "=AGGREGATE(9,6,NoSuch57Clean!A1:C2)"
        ),
        CellValue::Number(0.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            7,
            "=AGGREGATE(3,6,NoSuch57Clean!A1:C2)"
        ),
        CellValue::Number(0.0)
    );

    // P57-T04A/B/C: SUBTOTAL direct scalar error, AGGREGATE(14) missing-sheet k, INDEX:INDEX
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            0,
            "=SUBTOTAL(9,NoSuch57!A1:C2,IF(TRUE,1/0))"
        ),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            1,
            "=AGGREGATE(14,6,B1:B4,NoSuch57!A1)"
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            2,
            "=ISREF(INDEX(NoSuch57!A1:D4,1,1):INDEX(NoSuch57!A1:D4,3,2))"
        ),
        CellValue::Bool(false)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            3,
            "=ROWS(INDEX(NoSuch57!A1:D4,1,1):INDEX(NoSuch57!A1:D4,3,2))"
        ),
        CellValue::Error(ExcelError::Ref)
    );

    // P57-T02: LINEST/LOGEST/TREND/GROWTH ref-cell error -> #VALUE!, const Ref/Array, multi-area,
    // GROWTH known_y <= 0 before new_x, and exact 0-ULP LINPACK norm downdate on Q3:V3, Q4:V5
    for i in 0..6usize {
        let x1 = (i + 1) as f64;
        let x2 = ((i * 3 + 2) % 7 + 1) as f64;
        let y = 8.0 + 2.5 * x1 + 1.2 * x2;
        wb.set_cell_input("Sheet1", 2, 16 + i as u16, &y.to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", 3, 16 + i as u16, &x1.to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", 4, 16 + i as u16, &x2.to_string())
            .unwrap();
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 0, "=LINEST(Q3:V3,Q4:V5,A3,FALSE)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 12, 1, "=LINEST(Q3:V3,Q4:V5,TRUE,A4)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            2,
            "=LINEST(NoSuch57!Q3:V3,(Q4:S4,T4:V4))"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            3,
            "=INDEX(LINEST(Q3:V3,Q4:V5,TRUE,TRUE),1,1)"
        ),
        CellValue::Number(f64::from_bits(0x3ff3_3333_3333_3335))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            4,
            "=INDEX(LINEST(Q3:V3,Q4:V5,TRUE,TRUE),5,2)"
        ),
        CellValue::Number(f64::from_bits(0x39d4_0000_0000_0000))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            5,
            "=INDEX(LINEST(Q3:V3,Q4:V5,A1:A2,FALSE),1,1)"
        ),
        CellValue::Number(f64::from_bits(0x3ff3_3333_3333_3335))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            6,
            "=INDEX(LINEST(Q3:V3,Q4:V4,{TRUE,FALSE},FALSE),1,1)"
        ),
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            7,
            "=INDEX(LINEST(Q3:V3,Q4:V4,TRUE,FALSE),1,1)"
        )
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            8,
            "=INDEX(LINEST(Q3:V3,Q4:V4,{TRUE,FALSE},FALSE),1,2)"
        ),
        eval_cell(
            &mut wb,
            "Sheet1",
            12,
            9,
            "=INDEX(LINEST(Q3:V3,Q4:V4,FALSE,FALSE),1,1)"
        )
    );

    // P57-T03: Error cell in D* criteria header is Computed
    wb.set_cell_input("Sheet1", 15, 5, "Dept57").unwrap();
    wb.set_cell_input("Sheet1", 15, 6, "Amt57").unwrap();
    wb.set_cell_input("Sheet1", 16, 5, "birch57").unwrap();
    wb.set_cell_input("Sheet1", 16, 6, "470").unwrap();
    wb.set_cell_input("Sheet1", 15, 8, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 16, 8, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 15, 9, "Dept57").unwrap();
    wb.set_cell_input("Sheet1", 16, 9, r#"="=birch57""#)
        .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 17, 5, "=DSUM(F16:G17,2,I16:J17)"),
        CellValue::Number(470.0)
    );

    // P57-T05 & P57-T06: Multi-section native digits + Persian non-FA/EN/FR fallback
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            0,
            r#"=TEXT(-5789,"[$-2000409]""P1:""0;""N2:""0;""Z0""")"#
        ),
        CellValue::Text("N2:٥٧٨٩".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            1,
            r#"=TEXT(45917,"[$-160407]dd mmmm yyyy|ddd|dddd")"#
        ),
        CellValue::Text("26 شهریور 1404|چهارشنبه|چهارشنبه".to_string())
    );

    // P57-T07: ScopedName compiled before target exists binds Workbook
    wb.set_defined_name_direct(DefinedName {
        name: "MissingAtCreate57".to_string(),
        scope: None,
        formula_or_ref: "=Sheet2_57!LaterName57".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LaterName57".to_string(),
        scope: None,
        formula_or_ref: "=3357".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LaterName57".to_string(),
        scope: Some("Sheet2_57".to_string()),
        formula_or_ref: "=6657".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 19, 0, "=MissingAtCreate57"),
        CellValue::Number(3357.0)
    );

    // P57-T08: Narrow General, Bool/Error formatting & #-fill, * repeat-char pixel fill
    assert_eq!(
        hms_excel_core::format::format_general_cell_number_for_width(578901234.0, 5, true),
        "6E+08"
    );
    assert_eq!(
        hms_excel_core::format::format_general_cell_number_for_width(-578901234.0, 5, true),
        "#####"
    );
    assert_eq!(
        hms_excel_core::format::format_general_cell_number_for_width(5789.123456, 5, true),
        "5789"
    );
    assert_eq!(
        hms_excel_core::format::format_general_cell_number_for_width(5.789e-5, 5, true),
        "6E-05"
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(578.9),
            "$* #,##0.00",
            14,
            false
        )
        .unwrap()
        .text,
        "$                 578.90"
    );
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(10, Some((2 * 7 + 5) as f64))
        .unwrap();
    wb.set_cell_input("Sheet1", 20, 10, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 21, 10, "=1/0").unwrap();
    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 20, 10).unwrap(), "##");
    assert_eq!(wb.get_cell_display("Sheet1", 21, 10).unwrap(), "##");

    // P57-T09: International auto-widen CELL("width") for Thai/Korean/Devanagari
    let mut hist = CommandHistory::new();
    for (col, val, fmt, expected_w) in [
        (11u16, "45917", "[$-D07041E]dddd, dd mmmm yyyy", 22.0_f64),
        (12u16, "45917", "[$-50412]dddd, dd mmmm yyyy", 18.0_f64),
        (13u16, "578901234.56", "[$-4000409]#,##0.00", 16.0_f64),
    ] {
        let coord = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, val).unwrap();
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"{fmt}"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        let col_letter = (b'A' + col as u8) as char;
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                25,
                col,
                &format!(r#"=INDEX(CELL("width",{col_letter}4),1,1)"#)
            ),
            CellValue::Number(expected_w)
        );
    }
}

#[test]
fn pass58_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, CreateTableCommand, SetStyleCommand};
    use hms_excel_core::format::format_cell_display_value;
    use hms_excel_core::grid::{
        CellCoord, CellValue, DefinedName, ExcelError, StylePatch, Workbook,
    };

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2").unwrap();

    // P58-T01: XIRR allows non-chronological dates (`d < d0`) and rejects `d < 0`
    let xirr_non_chrono = eval_cell(
        &mut wb,
        "Sheet1",
        0,
        0,
        "=XIRR({-580;175;215;305},{46023;45838;46198;46388},0.058)",
    );
    match xirr_non_chrono {
        CellValue::Number(v) => assert!(
            (v - 0.6448086082935334).abs() < 1e-12,
            "unexpected XIRR(d1<d0) = {v}"
        ),
        other => panic!("expected number, got {other:?}"),
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, "=XIRR({-1000;1200},{100;-1},0.1)"),
        CellValue::Error(ExcelError::Num)
    );
    // XNPV still rejects `d < d0`
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, "=XNPV(0.1,{-1000;1200},{365;180})"),
        CellValue::Error(ExcelError::Num)
    );

    // P58-T02A & P58-T02B: LINEST/LOGEST/TREND multi-area `#REF!` before `const`/`stats` Ref cell
    // error, plus strict `>` Householder rank threshold for all-zero columns
    wb.set_cell_input("Sheet1", 10, 0, "=1/0").unwrap(); // A11 = #DIV/0!
    for r in 2..14 {
        wb.set_cell_input("Sheet1", r, 10, &format!("{}", (r + 1) * 3))
            .unwrap();
        wb.set_cell_input("Sheet1", r, 11, &format!("{}", r + 1))
            .unwrap();
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            0,
            "=LINEST((K3:K6,K7:K14),L3:L14,A11,FALSE)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            1,
            "=LOGEST(NoSuchReg58!K3:K14,(L3:L6,L7:L14),A11,FALSE)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            2,
            "=TREND((K3:K6,K7:K14),L3:L14,,A11)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    // All-zero predictor column with const=FALSE: df=3, ss_res=29
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            3,
            "=INDEX(LINEST({1;2;3;4},{0;0;0;0},FALSE,TRUE),4,2)"
        ),
        CellValue::Number(3.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            4,
            "=INDEX(LINEST({1;2;3;4},{0;0;0;0},FALSE,TRUE),5,2)"
        ),
        CellValue::Number(29.0)
    );
    // Collinear + zero col with const=TRUE: argmax picks collinear first (+1.7e-15 > 0) -> df=3
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            5,
            "=INDEX(LINEST({2;4;6;8;10},{1,0,2;2,0,4;3,0,6;4,0,8;5,0,10},TRUE,TRUE),4,2)"
        ),
        CellValue::Number(3.0)
    );

    // P58-T03: D* unmatched criteria header acts as Computed criteria
    wb.set_cell_input("Sheet1", 2, 5, "Item").unwrap();
    wb.set_cell_input("Sheet1", 2, 6, "Amt").unwrap();
    wb.set_cell_input("Sheet1", 3, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 3, 6, "480").unwrap();
    wb.set_cell_input("Sheet1", 4, 5, "B").unwrap();
    wb.set_cell_input("Sheet1", 4, 6, "200").unwrap();
    wb.set_cell_input("Sheet1", 20, 5, "Item").unwrap();
    wb.set_cell_input("Sheet1", 20, 6, "NoSuchHdr58").unwrap();
    wb.set_cell_input("Sheet1", 21, 5, "A").unwrap();
    wb.set_cell_input("Sheet1", 21, 6, "TRUE").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 0, "=DSUM(F3:G5,2,F21:G22)"),
        CellValue::Number(480.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 1, "=DGET(F3:G5,2,F21:G22)"),
        CellValue::Number(480.0)
    );

    // P58-T04A & P58-T04B: AGGREGATE(14..19) Ref cell error k -> #VALUE!; explicit Sheet!A1:Sheet!C3
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 0, "=AGGREGATE(14,6,G4:G5,A11)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 1, "=AGGREGATE(14,6,G4:G5,NA())"),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            2,
            "=ISREF(NoSuchClean58!A1:NoSuchClean58!C3)"
        ),
        CellValue::Bool(false)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            3,
            "=ROWS(NoSuchClean58!A1:NoSuchClean58!C3)"
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            4,
            "=ERROR.TYPE(NoSuchClean58!A1:NoSuchClean58!C3)"
        ),
        CellValue::Number(4.0)
    );

    // P58-T05 & P58-T06: Multi-section format-wide locale, Persian FA vs 0x0429, neutral 0x0001, Hebrew cutoff
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            0,
            r#"=TEXT(45958,"[>=50000][$-160429]dd mmmm yyyy;dd mmmm yyyy")"#
        ),
        CellValue::Text("06 آبان 1404".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            1,
            r#"=TEXT(45958,"[>=50000][$-7041E]dd mmmm yyyy;dd mmmm yyyy")"#
        ),
        CellValue::Text("28 ตุลาคม 2025".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            r#"=TEXT(45958,"[$-160407]dd mmmm yyyy|ddd|dddd")"#
        ),
        CellValue::Text("06 آبان 1404|سه شنبه|سه شنبه".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            3,
            r#"=TEXT(45958,"[$-160001]dd mmmm yyyy|mmm|mmmmm|ddd|dddd")"#
        ),
        CellValue::Text("06 August 1404|Aug|A|Tue|Tuesday".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(45958,"[$-80001]dd mmmm yyyy|mmm|mmmmm|ddd|dddd")"#
        ),
        CellValue::Text("06 February 5786|Feb|F|Tue|Tuesday".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            5,
            r#"=TEXT(2958465,"[$-8040D]dd mmmm yyyy")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            6,
            r#"=TEXT(950635,"[$-8040D]dd mmmm yyyy")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            7,
            r#"=TEXT(120000,"[$-8040D]dd mmmm yyyy")"#
        ),
        CellValue::Text("15 תמוז 5988".to_string())
    );

    // P58-T07: Fraction leading space suppressed unless numerator has `?`
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r##"=TEXT(0.5,"# #/16")"##),
        CellValue::Text("8/16".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 1, r##"=TEXT(-0.5,"# #/16")"##),
        CellValue::Text("-8/16".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 2, r##"=TEXT(0.5,"# ?/16")"##),
        CellValue::Text(" 8/16".to_string())
    );

    // P58-T08: MATCH(..., -1) linear scan
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            0,
            r#"=MATCH("delta58",{"alpha58";"zeta58";"delta58"},-1)"#
        ),
        CellValue::Error(ExcelError::Na)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            1,
            "=MATCH(30,{50;40;30;30;30;20;10},-1)"
        ),
        CellValue::Number(3.0)
    );

    // P58-T09: ScopedName first-created latch & later Table non-binding
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 7, 0, "=Sheet2!LateLocal58")
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 1, "=SUM(Sheet2!LaterTbl58)")
        .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Error(ExcelError::Name)
    );
    wb.set_defined_name_direct(DefinedName {
        name: "LateLocal58".to_string(),
        scope: Some("Sheet2".to_string()),
        formula_or_ref: "=1158".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(1158.0)
    );
    wb.set_defined_name_direct(DefinedName {
        name: "LateLocal58".to_string(),
        scope: None,
        formula_or_ref: "=9958".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 0).unwrap(),
        CellValue::Number(1158.0)
    );
    wb.set_cell_input("Sheet2", 0, 0, "ColA").unwrap();
    wb.set_cell_input("Sheet2", 1, 0, "58").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(1, 0).unwrap(),
            Some("LaterTbl58".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 7, 1).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    // P58-T10A/10B/10C: Narrow General half-up, col_width=0 display, interleaved `*` fill
    assert_eq!(
        format_cell_display_value(&CellValue::Number(0.999999), "General", 1, false)
            .unwrap()
            .text,
        "1"
    );
    assert_eq!(
        format_cell_display_value(&CellValue::Number(-0.6), "General", 2, false)
            .unwrap()
            .text,
        "-1"
    );
    assert_eq!(
        format_cell_display_value(&CellValue::Number(582.75), "$* 0*.00", 14, false)
            .unwrap()
            .text,
        "$5.................83"
    );
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(14, Some(0.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 8, 14, "58.12345").unwrap();
    wb.set_cell_input("Sheet1", 9, 14, "0.55").unwrap();
    wb.set_cell_input("Sheet1", 10, 14, "0.54").unwrap();
    wb.set_cell_input("Sheet1", 11, 14, "TRUE").unwrap();
    wb.set_cell_input("Sheet1", 12, 14, "=1/0").unwrap();
    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 8, 14).unwrap(), "#");
    assert_eq!(wb.get_cell_display("Sheet1", 9, 14).unwrap(), "1");
    assert_eq!(wb.get_cell_display("Sheet1", 10, 14).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 11, 14).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 12, 14).unwrap(), "");

    // P58-T11: Indic Nirmala UI space & ZWJ/ZWNJ auto-widen CELL("width")
    let coord = CellCoord::new(3, 15).unwrap();
    wb.set_cell_input("Sheet1", 3, 15, "45958").unwrap();
    let patch = StylePatch::from_json(r#"{"num_format":"[$-449]dddd, dd mmmm yyyy"}"#).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 26, 15, r#"=INDEX(CELL("width",P4),1,1)"#),
        CellValue::Number(45.0)
    );
}

#[test]
fn pass59_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, DeleteTableCommand, SetStyleCommand,
    };
    use hms_excel_core::grid::{CellCoord, DefinedName, StylePatch};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("Sheet2_59").unwrap();

    // P59-T01A & P59-T01B: LinestQR best_n2=0.0 / any_col_survived / denom<thresh + shape-before-const/stats #REF!
    for (r, (x, y)) in [(1.0, 10.0), (2.0, 20.0), (3.0, 30.0), (4.0, 40.0)]
        .into_iter()
        .enumerate()
    {
        wb.set_cell_input("Sheet1", r as u32, 0, &x.to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", r as u32, 1, "0").unwrap();
        wb.set_cell_input("Sheet1", r as u32, 2, &y.to_string())
            .unwrap();
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            5,
            "=INDEX(LINEST(C1:C4,A1:B4,TRUE,TRUE),4,2)"
        ),
        CellValue::Number(1.0)
    );
    wb.set_cell_input("Sheet1", 0, 8, "bad").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 6, "=LINEST(C1:C4,A1:A3,I1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 7, "=TREND(C1:C4,A1:A3,A1:A4,I1)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 6, r#"=LINEST(C1:C4,A1:A3,"bad")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            7,
            r#"=TREND(C1:C4,A1:A3,A1:A4,"bad")"#
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P59-T02: D* computed criteria text "TRUE"/"true" matches; "FALSE"/"1"/"0" do not
    wb.set_cell_input("Sheet1", 10, 0, "Item").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "Val").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 11, 1, "40").unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "B").unwrap();
    wb.set_cell_input("Sheet1", 12, 1, "19").unwrap();
    wb.set_cell_input("Sheet1", 10, 3, "CompHdr").unwrap();
    wb.set_cell_input("Sheet1", 11, 3, r#"="true""#).unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 5, "=DSUM(A11:B13,2,D11:D12)"),
        CellValue::Number(59.0)
    );
    wb.set_cell_input("Sheet1", 11, 3, r#"="1""#).unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 6, "=DSUM(A11:B13,2,D11:D12)"),
        CellValue::Number(0.0)
    );

    // P59-T03: INTLDATE.DLL 654-year Hebrew calendar + range 5345..=8262 + Hebrew year%1000==0 E_FAIL
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            5,
            r#"=TEXT(124088,"[$-8040D]dd mm yyyy")"#
        ),
        CellValue::Text("04 01 6000".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            6,
            r#"=TEXT(2958465,"[$-8040D]dd mm yyyy")"#
        ),
        CellValue::Text("22 04 13760".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            7,
            r#"=TEXT(124088,"[$-8040D]dd-mmmm-yyyy")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            8,
            r#"=TEXT(124088,"[$-80409]dd-mmmm-yyyy")"#
        ),
        CellValue::Text("04-Tishrei-6000".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            9,
            r#"=TEXT(2958465,"[$-80001]dd-mmmm-yyyy")"#
        ),
        CellValue::Text("22-April-13760".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            10,
            r#"=TEXT(950634,"[$-80001]dd-mmmm-yyyy")"#
        ),
        CellValue::Text("29--8262".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            11,
            r#"=TEXT(950635,"[$-80409]dd-mmmm-yyyy")"#
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P59-T04: Persian 0x16 0x0029 weekdays, Japanese 0x03 non-JA fallback, UmAlQura 0x17 Persian 0x0429
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 5, r#"=TEXT(45958,"[$-160029]dddd")"#),
        eval_cell(&mut wb, "Sheet1", 3, 6, r#"=TEXT(45958,"[$-160429]dddd")"#)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            7,
            r#"=TEXT(45960,"[$-30409]ggge|dd mmmm yyyy|ddd|dddd")"#
        ),
        CellValue::Text("令和7|30 October 07|Thu|Thursday".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            8,
            r#"=TEXT(45960,"[$-170429]dd mmmm yyyy|ddd|dddd")"#
        ),
        CellValue::Text("08 جمادى\u{a0}الأولى 1447|پنجشنبه|پنجشنبه".to_string())
    );

    // P59-T05: Fraction zero-pad width, interleaved `,` grouping, trailing `,` after literals
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 5, r##"=TEXT(0.375,"? #/16")"##),
        CellValue::Text("  6/16".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 6, r##"=TEXT(0.00019,"? #/16")"##),
        CellValue::Text("0     ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 7, r##"=TEXT(0.375,"# #?/16")"##),
        CellValue::Text("6/16".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 11, r##"=TEXT(0.00019,"# #?/16")"##),
        CellValue::Text("0     ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 12, r##"=TEXT(0.375,"# ?#/16")"##),
        CellValue::Text("  6/16".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 13, r##"=TEXT(0.00019,"# ?#/16")"##),
        CellValue::Text("0      ".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            8,
            r##"=TEXT(5923.75,"#,##""-""0.00")"##
        ),
        CellValue::Text("5,92-3.75".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 9, r##"=TEXT(5923,"#,##0""k"",,,")"##),
        CellValue::Text("5,923k,".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 10, r##"=TEXT(5923,"#,##0,""k"",")"##),
        CellValue::Text("6k,".to_string())
    );

    // P59-T06: MATCH(..., 1) / LOOKUP right-scan, exact_hit_mode, and sparse > 4096 rows
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 5, r#"=MATCH(59,{10,59,"x",59,20},1)"#),
        CellValue::Number(4.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            6,
            r#"=MATCH(59,{10,59,59,"x",59,20},1)"#
        ),
        CellValue::Number(3.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            7,
            r#"=LOOKUP(59,{10,59,"x",59,20},{1,2,3,4,5})"#
        ),
        CellValue::Number(4.0)
    );
    wb.set_cell_input("Sheet2_59", 0, 0, "10").unwrap();
    wb.set_cell_input("Sheet2_59", 5000, 0, "5000").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 8, "=MATCH(5000,Sheet2_59!A1:A5005,1)"),
        CellValue::Number(5001.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 9, r#"=MATCH(50,{10,"x",100},1)"#),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 10, "=MATCH(50,Sheet2_59!A1:A5005,1)"),
        CellValue::Number(1.0)
    );

    // P59-T07: ScopedName delete-revert, unresolved name slot blocking later Table, DeleteTableCommand Unlist A1 rewrite
    let mut hist = CommandHistory::new();
    wb.set_cell_input("Sheet1", 6, 5, "=Sheet2_59!LocDel59")
        .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LocDel59".to_string(),
        scope: Some("Sheet2_59".to_string()),
        formula_or_ref: "=5159".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 5).unwrap(),
        CellValue::Number(5159.0)
    );
    wb.remove_defined_name_direct("LocDel59", Some("Sheet2_59"))
        .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "LocDel59".to_string(),
        scope: None,
        formula_or_ref: "=5259".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 5).unwrap(),
        CellValue::Number(5259.0)
    );

    wb.set_cell_input("Sheet1", 6, 6, "=SUM(BareLater59)")
        .unwrap();
    wb.recalculate();
    wb.set_cell_input("Sheet2_59", 0, 2, "V").unwrap();
    wb.set_cell_input("Sheet2_59", 1, 2, "59").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2_59",
            CellCoord::new(0, 2).unwrap(),
            CellCoord::new(1, 2).unwrap(),
            Some("BareLater59".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 6).unwrap(),
        CellValue::Error(ExcelError::Name)
    );

    wb.set_cell_input("Sheet2_59", 0, 4, "Val").unwrap();
    wb.set_cell_input("Sheet2_59", 1, 4, "30").unwrap();
    wb.set_cell_input("Sheet2_59", 2, 4, "29").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2_59",
            CellCoord::new(0, 4).unwrap(),
            CellCoord::new(2, 4).unwrap(),
            Some("TblUnlist59".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 6, 7, "=SUM(TblUnlist59[Val])")
        .unwrap();
    wb.set_cell_input("Sheet1", 6, 8, "=SUM(Sheet2_59!TblUnlist59)")
        .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 7).unwrap(),
        CellValue::Number(59.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 8).unwrap(),
        CellValue::Number(59.0)
    );
    hist.execute(
        Box::new(DeleteTableCommand::new("Sheet2_59", "TblUnlist59")),
        &mut wb,
    )
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "TblUnlist59".to_string(),
        scope: None,
        formula_or_ref: "=9159".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 7).unwrap(),
        CellValue::Number(59.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 6, 8).unwrap(),
        CellValue::Number(59.0)
    );
    hist.undo(&mut wb).unwrap();
    wb.recalculate();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 6, 9, "=FORMULATEXT(H7)"),
        CellValue::Text("=SUM(TblUnlist59[Val])".to_string())
    );

    // P59-T08: ColumnWidth=0 30-bit RK vs non-RK General & `@` numeric width
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(14, Some(0.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 7, 14, "5368709.12").unwrap();
    wb.set_cell_input("Sheet1", 8, 14, "5368709.11").unwrap();
    wb.set_cell_input("Sheet1", 9, 14, "0.003").unwrap();
    let text_patch = StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap();
    let c_at = CellCoord::new(9, 14).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", c_at, c_at, text_patch)),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 7, 14).unwrap(), "");
    assert_eq!(wb.get_cell_display("Sheet1", 8, 14).unwrap(), "#");
    assert_eq!(wb.get_cell_display("Sheet1", 9, 14).unwrap(), "");

    // P59-T09: Multi-script Office 16 fallback font + `cx/28` AutoFit slack CELL("width")
    for (ci, (nf, exp_w)) in [
        ("[$-44B]dddd, dd mmmm yyyy", 32.0),
        ("[$-437]dddd, dd mmmm yyyy", 31.0),
        ("[$-455]dddd, dd mmmm yyyy", 25.0),
        ("[$-45E]dddd, dd mmmm yyyy", 21.0),
        ("[$-453]dddd, dd mmmm yyyy", 21.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 16 + ci as u16;
        let cc = CellCoord::new(1, col).unwrap();
        wb.set_cell_input("Sheet1", 1, col, "45958").unwrap();
        let p = StylePatch::from_json(&format!(r#"{{"num_format":"{nf}"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                20,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}2),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass60_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, DeleteTableCommand, SetStyleCommand,
    };
    use hms_excel_core::grid::{CellCoord, DefinedName, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P60-T01A & P60-T01B: LINEST/LOGEST/TREND/GROWTH direct scalar text coercion & Array lifting
    // BEFORE `check_known_x_shape` (`#REF!`), while worksheet `Ref` stays deferred after `#REF!`.
    for i in 0..5u32 {
        wb.set_cell_input("Sheet1", i, 0, &format!("{}", (i + 1) * 10))
            .unwrap();
        wb.set_cell_input("Sheet1", i, 1, &format!("{}", i + 1))
            .unwrap();
        wb.set_cell_input("Sheet1", i, 2, &format!("{}", (i + 1) * (i + 1)))
            .unwrap();
    }
    wb.set_cell_input("Sheet1", 0, 4, "bad60").unwrap();
    wb.set_cell_input("Sheet1", 1, 4, "=1/0").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            0,
            r#"=LINEST(A1:A5,B1:C4,"bad60",FALSE)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 1, r#"=LINEST(A1:A5,B1:C4,"",FALSE)"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            2,
            r#"=LINEST(A1:A5,B1:C4,"TRUE",FALSE)"#
        ),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 3, "=LINEST(A1:A5,B1:C4,E1,FALSE)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 10, 4, "=LINEST(A1:A5,B1:C4,E2,FALSE)"),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            5,
            r#"=TREND(A1:A5,B1:C4,B1:C2,"bad60")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            10,
            6,
            r#"=GROWTH(A1:A5,B1:C4,B1:C2,"bad60")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    wb.set_cell_input(
        "Sheet1",
        12,
        0,
        r#"=LINEST(A1:A5,B1:C4,{"bad60",TRUE},FALSE)"#,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 0).unwrap(),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 12, 1).unwrap(),
        CellValue::Error(ExcelError::Ref)
    );

    // P60-T02: Pre-formatted `"@"` Text cells preserve verbatim strings (`"0060"`, `"60"`, `" TRUE "`).
    let at_patch = StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap();
    let r_at = CellCoord::new(14, 0).unwrap();
    let r_at_end = CellCoord::new(14, 3).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", r_at, r_at_end, at_patch)),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 14, 0, "0060").unwrap();
    wb.set_cell_input("Sheet1", 14, 1, "60").unwrap();
    wb.set_cell_input("Sheet1", 14, 2, " TRUE ").unwrap();
    wb.set_cell_input("Sheet1", 14, 3, "#N/A").unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 0).unwrap(),
        CellValue::Text("0060".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 1).unwrap(),
        CellValue::Text("60".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 2).unwrap(),
        CellValue::Text(" TRUE ".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 14, 3).unwrap(),
        CellValue::Text("#N/A".to_string())
    );

    // P60-T03: `CAL_UMALQURA` (`[$-170429]` / `[$-170029]`) Persian built-in 7-weekday table
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 0, r#"=TEXT(46026,"[$-170429]ddd|dddd")"#),
        CellValue::Text("\u{064A}\u{06A9}\u{0634}\u{0646}\u{0628}\u{0647}|\u{064A}\u{06A9}\u{0634}\u{0646}\u{0628}\u{0647}".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 1, r#"=TEXT(46029,"[$-170029]ddd|dddd")"#),
        CellValue::Text("\u{0686}\u{0647}\u{0627}\u{0631} \u{0634}\u{0646}\u{0628}\u{0647}|\u{0686}\u{0647}\u{0627}\u{0631} \u{0634}\u{0646}\u{0628}\u{0647}".to_string())
    );

    // P60-T04: Thai Buddhist `cal_hi == 0x07` + Japanese `0x0011` / Taiwan `0x0404` `g` resets `y`
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            2,
            r#"=TEXT(46026,"[$-70411]ggg|yyyy")"#
        ),
        CellValue::Text("|2026".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 3, r#"=TEXT(46026,"[$-70411]g|yy")"#),
        CellValue::Text("|2026".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            4,
            r#"=TEXT(46026,"[$-70411]ggg|bbbb")"#
        ),
        CellValue::Text("|2569".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 15, 5, r#"=TEXT(46026,"[$-70404]g|yy")"#),
        CellValue::Text("|2026".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            15,
            6,
            r#"=TEXT(46026,"[$-7041E]ggg|yyyy")"#
        ),
        CellValue::Text("|2569".to_string())
    );

    // P60-T05A..E: Fraction whole-0, denominator pad, suppressed literal sep, `?` grouping, int comma
    for (col, formula, expected) in [
        (0u16, r##"=TEXT(0,"# #0/8")"##, "0 0/8"),
        (1, r##"=TEXT(0,"# 0/8")"##, "0/8"),
        (2, r##"=TEXT(0,"? #/##")"##, "0    "),
        (3, r##"=TEXT(0.25,"# ""-"" ?/8")"##, "   2/8"),
        (4, r##"=TEXT(0.25,"? ""-"" #/8")"##, "    2/8"),
        (5, r##"=TEXT(0.25,"# ""-"" #?/8")"##, "2/8"),
        (6, r##"=TEXT(5,"?,??""-""0")"##, "    -5"),
        (7, r##"=TEXT(5,"?,###""-""0")"##, " -5"),
        (8, r##"=TEXT(5,"?,??0")"##, "    5"),
        (9, r##"=TEXT(1234,"0""a"",0")"##, "123a,4"),
        (10, r##"=TEXT(1234,"0,""a""0")"##, "123a4"),
        (11, r##"=TEXT(123456,"#,##0""k"",0")"##, "123,45k,6"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 16, col, formula),
            CellValue::Text(expected.to_string()),
            "P60-T05 mismatch for {formula}"
        );
    }

    // P60-T06A/B/C: Unresolved name slot blocks `Table[Col]`, cross-sheet bare `Sheet3!Tbl` unlist,
    // and `DefinedName` formula rewriting + undo during `DeleteTableCommand`.
    wb.add_sheet_direct("Sheet2").unwrap();
    wb.add_sheet_direct("Sheet3").unwrap();
    wb.set_cell_input("Sheet1", 20, 0, "=SUM(ShadowTbl60)")
        .unwrap();
    wb.recalculate();
    wb.set_cell_input("Sheet2", 0, 0, "Qty").unwrap();
    wb.set_cell_input("Sheet2", 1, 0, "10").unwrap();
    wb.set_cell_input("Sheet2", 2, 0, "20").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 0).unwrap(),
            CellCoord::new(2, 0).unwrap(),
            Some("ShadowTbl60".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 20, 1, "=SUM(ShadowTbl60[Qty])")
        .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 20, 1).unwrap(),
        CellValue::Error(ExcelError::Value)
    );

    wb.set_cell_input("Sheet2", 0, 2, "Val").unwrap();
    wb.set_cell_input("Sheet2", 1, 2, "15").unwrap();
    wb.set_cell_input("Sheet2", 2, 2, "25").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2",
            CellCoord::new(0, 2).unwrap(),
            CellCoord::new(2, 2).unwrap(),
            Some("UnlistTbl60".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_defined_name_direct(DefinedName {
        name: "WrapUnlist60".to_string(),
        scope: None,
        formula_or_ref: "=SUM(UnlistTbl60[Val])".to_string(),
        comment: String::new(),
        hidden: false,
    })
    .unwrap();
    wb.set_cell_input("Sheet1", 21, 0, "=SUM(Sheet3!UnlistTbl60)")
        .unwrap();
    wb.set_cell_input("Sheet1", 21, 1, "=WrapUnlist60").unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 21, 0).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 21, 1).unwrap(),
        CellValue::Number(40.0)
    );
    hist.execute(
        Box::new(DeleteTableCommand::new("Sheet2", "UnlistTbl60")),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 21, 0).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 21, 1).unwrap(),
        CellValue::Number(40.0)
    );
    assert_eq!(
        wb.get_defined_name("WrapUnlist60", None)
            .unwrap()
            .formula_or_ref,
        "=SUM(Sheet2!$C$2:$C$3)"
    );
    hist.undo(&mut wb).unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_defined_name("WrapUnlist60", None)
            .unwrap()
            .formula_or_ref,
        "=SUM(UnlistTbl60[Val])"
    );

    // P60-T07: Narrow width=5 chars (`40.0 px` at MDW=7) `0.0005` under `@` & `General` switches
    // to `"5E-04"`, and negative tiny `@` numbers render `"0"` (not `"-0"`).
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(12, Some(40.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 22, 12, "0.0005").unwrap();
    let c_p60_at = CellCoord::new(22, 12).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_p60_at,
            c_p60_at,
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 23, 12, "-0.0005").unwrap();
    let c_p60_at2 = CellCoord::new(23, 12).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_p60_at2,
            c_p60_at2,
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(wb.get_cell_display("Sheet1", 22, 12).unwrap(), "5E-04");
    assert_eq!(wb.get_cell_display("Sheet1", 23, 12).unwrap(), "0");

    // P60-T08: Uniscribe `ScriptItemize` Lao / Divehi Thaana / Mongolian CELL("width")
    for (ci, (val, nf, exp_w)) in [
        ("46027", "[$-454]dddd, dd mmmm yyyy", 20.0),
        ("46026", "[$-465]dddd, dd mmmm yyyy", 20.0),
        ("6025", r#""ᠮᠣᠨᠭᠣᠯ "0.00"#, 11.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 22 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, val).unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                25,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P60-T08 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass61_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P61-T01: LINEST/LOGEST/TREND/GROWTH lift over const/stats arrays even when a scalar
    // argument errors, preserving strict left-to-right per-cell error precedence.
    for r in 0..5u32 {
        wb.set_cell_input("Sheet1", r, 0, &(r as f64 * 2.0 + 1.0).to_string())
            .unwrap();
        wb.set_cell_input("Sheet1", r, 1, &(r as f64 + 1.0).to_string())
            .unwrap();
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            4,
            "=LINEST(A1:A5,B1:B4,{TRUE,FALSE},1/0)"
        ),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(0, 4).unwrap()),
        Some((0, 4, 0, 5))
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 5).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            4,
            r#"=LINEST(A1:A5,B1:B4,{"bad61",TRUE},1/0)"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 5).unwrap(),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            4,
            r#"=LINEST(A1:A5,B1:B4,{TRUE,FALSE},"bad61")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(2, 4).unwrap()),
        Some((2, 4, 2, 5))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            4,
            "=TREND(A1:A5,B1:B4,1/0,{TRUE,FALSE})"
        ),
        CellValue::Error(ExcelError::Div0)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(3, 4).unwrap()),
        Some((3, 4, 3, 5))
    );

    // P61-T02: DGET ignores matched rows whose target field cell is empty (`0 -> #VALUE!`,
    // `1 -> value`, `>= 2 -> #NUM!`).
    wb.set_cell_input("Sheet1", 10, 0, "Tag").unwrap();
    wb.set_cell_input("Sheet1", 10, 1, "Amt61").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 11, 1, "100").unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "A").unwrap();
    // Row 12 col 1 intentionally left empty!
    wb.set_cell_input("Sheet1", 13, 0, "B").unwrap();
    // Row 13 col 1 intentionally left empty!
    wb.set_cell_input("Sheet1", 15, 0, "Tag").unwrap();
    wb.set_cell_input("Sheet1", 16, 0, "A").unwrap();
    wb.set_cell_input("Sheet1", 15, 1, "Tag").unwrap();
    wb.set_cell_input("Sheet1", 16, 1, "B").unwrap();
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            17,
            0,
            r#"=DGET(A11:B14,"Amt61",A16:A17)"#
        ),
        CellValue::Number(100.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            17,
            1,
            r#"=DGET(A11:B14,"Amt61",B16:B17)"#
        ),
        CellValue::Error(ExcelError::Value)
    );

    // P61-T03: `CAL_UMALQURA` (`0x17`) Pashto/Dari Arabic path + `0x080C` English fallback,
    // plus `CAL_HIJRI` (`0x06`) Win32 `GetCalendarInfoW` weekday/abbreviated month lookup.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            0,
            r#"=TEXT(46105,"[$-170463]ddd|dddd|dd mmm yyyy")"#
        ),
        CellValue::Text("الثلاثاء|الثلاثاء|05 شوال 1447".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            1,
            r#"=TEXT(46105,"[$-17080C]ddd|dddd|dd mmm mmmm mmmmm yyyy")"#
        ),
        CellValue::Text("AthThulatha|AthThulatha|05 Shawwal Shawwal S 1447".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            2,
            r#"=TEXT(46105,"[$-60463]ddd|dddd|dd mmm mmmm mmmmm yyyy")"#
        ),
        CellValue::Text("سه‌شنبه|سه‌شنبه|06 شوّال شوّال ش 1447".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            3,
            r#"=TEXT(46105,"[$-6043E]ddd|dddd|dd mmm mmmm mmmmm yyyy")"#
        ),
        CellValue::Text("Sel|Selasa|06 Syw Syawal S 1447".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            4,
            r#"=TEXT(45200,"B2[$-421]ddd|dddd|mmmm")"#
        ),
        CellValue::Text("Mgg|Minggu|Rabiulawal".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            18,
            5,
            r#"=TEXT(46103,"[$-6380C]ddd|dddd|mmmm")"#
        ),
        CellValue::Text("الأحد|الأحد|شوال".to_string())
    );

    // P61-T04: Sequential `g` latch for `[$-411]`/`[$-011]` and `[$-404]` under `cal_hi == 0`.
    for (col, formula, expected) in [
        (0u16, r#"=TEXT(46115,"[$-411]yy|g|yy")"#, "26|R|08"),
        (1, r#"=TEXT(46115,"[$-411]e|yyyy|g|yy")"#, "8|2026|R|08"),
        (2, r#"=TEXT(46115,"[$-011]yy|g|yy")"#, "26|R|08"),
        (3, r#"=TEXT(46115,"[$-011]ggge|yy|yyyy")"#, "令和8|08|08"),
        (4, r#"=TEXT(46115,"[$-404]yy|g|yy")"#, "26||2026"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 19, col, formula),
            CellValue::Text(expected.to_string()),
            "P61-T04 mismatch for {formula}"
        );
    }

    // P61-T05A/B: Variable fraction denominators + mixed `0`/`#`/`?` integer masks.
    for (col, formula, expected) in [
        (0u16, r##"=TEXT(0.375,"? #/#0")"##, "  3/8"),
        (1, r##"=TEXT(0.375,"? #/?0")"##, "  3/80"),
        (2, r##"=TEXT(0.375,"? #/##?")"##, "  3/8"),
        (3, r##"=TEXT(0.375,"? #/#0#")"##, "  3/08"),
        (4, r##"=TEXT(0.375,"? #/0##")"##, "  3/08"),
        (5, r##"=TEXT(0.375,"? #/?0#")"##, "  3/80"),
        (6, r##"=TEXT(0,"? #/?0#")"##, "0     "),
        (7, r##"=TEXT(614,"?,###0")"##, " 614"),
        (8, r##"=TEXT(7,"0,???")"##, "0,  7"),
        (9, r##"=TEXT(61,"0,???")"##, "0, 61"),
        (10, r##"=TEXT(7,"0,###")"##, "0,7"),
        (11, r##"=TEXT(61,"0,###")"##, "0,61"),
        (12, r##"=TEXT(614,"?,###""-""0")"##, " 61-4"),
        (13, r##"=TEXT(7,"0,??""-""0")"##, "0,  -7"),
        (14, r##"=TEXT(7,"0,###""-""0")"##, "0-7"),
        (15, r##"=TEXT(614,"0,###""-""0")"##, "061-4"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 20, col, formula),
            CellValue::Text(expected.to_string()),
            "P61-T05 mismatch for {formula}"
        );
    }

    // P61-T06: `PROB` allows negative/out-of-[0,1] elements so long as `norm15(sum_p) == 1.0`.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            21,
            0,
            "=PROB({10,20,30,40,50},{-0.1,0.3,0.3,0.3,0.2},20)"
        ),
        CellValue::Number(0.3)
    );

    // P61-T07: Always run `ScriptItemize` on non-ASCII + split ASCII spaces to Calibri only on
    // Lao/Yi/Myanmar/Sylfaen/Ebrima (`lao_native_full=19`, `thai_ascii_full=20`,
    // `yi_multiword=17`, `hebrew_full=19`).
    for (ci, (val, nf, exp_w)) in [
        ("46104", "[$-E000454]dddd, dd mmmm yyyy", 19.0),
        ("46104", "[$-7041E]dddd, dd mmmm yyyy", 20.0),
        (
            "6125",
            "\"\u{A000}\u{A001}\u{A002} \u{A003}\u{A004}\u{A005} \"0.00",
            17.0,
        ),
        ("46105", "[$-8040D]dddd, dd mmmm yyyy", 19.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 22 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, val).unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                25,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P61-T07 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass62_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P62-T01: `TREND`/`GROWTH` lifted over array `const` reads ONLY top-left point of `new_x`
    // after validating `new_x` shape (`#REF!`), succeeding when row 2+ / col 2+ has an error.
    for (r, (y, x1, x2)) in [
        (0u32, (10.0, 1.0, 2.0)),
        (1, (21.0, 2.0, 5.0)),
        (2, (35.0, 3.0, 11.0)),
        (3, (52.0, 4.0, 20.0)),
    ] {
        wb.set_cell_input("Sheet1", r, 0, &y.to_string()).unwrap();
        wb.set_cell_input("Sheet1", r, 1, &x1.to_string()).unwrap();
        wb.set_cell_input("Sheet1", r, 2, &x2.to_string()).unwrap();
    }
    // `new_x` at B6:C7: row 1 clean (`5, 30`), row 2 has `#DIV/0!`
    wb.set_cell_input("Sheet1", 5, 1, "5").unwrap();
    wb.set_cell_input("Sheet1", 5, 2, "30").unwrap();
    wb.set_cell_input("Sheet1", 6, 1, "=1/0").unwrap();
    wb.set_cell_input("Sheet1", 6, 2, "40").unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 5, "=TREND(A1:A4,B1:C4,B6:C7,TRUE)"),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            5,
            "=TREND(A1:A4,B1:C4,B6:C7,{TRUE,FALSE})"
        ),
        CellValue::Number(70.0)
    );
    assert_eq!(
        wb.sheet("Sheet1")
            .unwrap()
            .spill_bounds(CellCoord::new(1, 5).unwrap()),
        Some((1, 5, 1, 6))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            2,
            5,
            "=TREND(A1:A4,B1:C4,B6:B7,{TRUE,FALSE})"
        ),
        CellValue::Error(ExcelError::Ref)
    );

    // P62-T02 & P62-T03: Moroccan UmAlQura (`0x380C`/`0x105F`) + Gregorian MSO overrides
    // (`0x046A`, `0x083E`, `0x0463`, `0x045F`).
    for (col, formula, expected) in [
        (
            0u16,
            r#"=TEXT(46187,"[$-17380C]ddd|dddd|dd mmm mmmm mmmmm yyyy")"#,
            "الأحد|الأحد|28 ذو\u{00A0}الحجة ذو\u{00A0}الحجة ذ 1447",
        ),
        (
            1,
            r#"=TEXT(46187,"[$-17105F]ddd|dddd|dd mmm mmmm mmmmm yyyy")"#,
            "الأحد|الأحد|28 ذو\u{00A0}الحجة ذو\u{00A0}الحجة ذ 1447",
        ),
        (
            2,
            r#"=TEXT(46189,"[$-46A]ddd|dddd|mmm|mmmm")"#,
            "Ìṣg|Ọjọ́ Ìsẹ́gun|Òk|Òkúdu",
        ),
        (
            3,
            r#"=TEXT(46187,"[$-83E]ddd|dddd|mmm|mmmm")"#,
            "Ahad|Ahad|Jun|Jun",
        ),
        (
            4,
            r#"=TEXT(46187,"[$-463]ddd|dddd|mmm|mmmm")"#,
            "يونۍ|يونۍ|چنګا ښ|چنګا ښزمرى",
        ),
        (
            5,
            r#"=TEXT(46188,"[$-45F]ddd|dddd|mmm|mmmm")"#,
            "الإثنين|الإثنين|حزيران|حزيران",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 10, col, formula),
            CellValue::Text(expected.to_string()),
            "P62-T02/T03 mismatch for {formula}"
        );
    }

    // P62-T04: Japanese Emperor Era `ey >= 100` does NOT truncate (`102`, not `02`).
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            0,
            r#"=TEXT(80521,"[$-411]yy|g|yy|ggge|yyyy")"#
        ),
        CellValue::Text("20|R|102|令和102|102".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            11,
            1,
            r#"=TEXT(80521,"[$-30411]yy|g|yy|ggge|yyyy")"#
        ),
        CellValue::Text("102|R|102|令和102|102".to_string())
    );

    // P62-T05 & P62-T06: Fraction denominator `??0??`/`???0??`/`??#?` + scientific `,` grouping
    // + decimal `#`/`?` before `0`.
    for (col, formula, expected) in [
        (0u16, r##"=TEXT(0.375,"? #/??0??")"##, "  3/8 00 "),
        (1, r##"=TEXT(0.375,"? #/???0??")"##, "  3/8  000"),
        (2, r##"=TEXT(0.375,"? #/??#?")"##, "  3/8 0"),
        (3, r##"=TEXT(1/125,"? #/??0??")"##, "  1/1205 "),
        (4, r##"=TEXT(6248.125,"0,###E+00")"##, "6,248E+00"),
        (5, r##"=TEXT(0,"0,###E+00")"##, "0,000E+00"),
        (6, r##"=TEXT(7,"0,###E+00")"##, "0,7E+00"),
        (7, r####"=TEXT(6248.125,"0,""a""###E+00")"####, "6a248E+00"),
        (8, r##"=TEXT(6248.125,"0""a"",###E+00")"##, "6a,248E+00"),
        (9, r##"=TEXT(7,"0?.#0E+00")"##, "07.0E+00"),
        (10, r##"=TEXT(7,"0.#0")"##, "7.0"),
        (11, r##"=TEXT(7.05,"0.#0")"##, "7.05"),
        (12, r##"=TEXT(7,"0.?0")"##, "7. 0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 12, col, formula),
            CellValue::Text(expected.to_string()),
            "P62-T05/T06 mismatch for {formula}"
        );
    }

    // P62-T07: `CHISQ.TEST` equal-count mismatched shapes (`1x2` vs `2x1`, `2x3` vs `3x2`).
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 13, 0, "=CHISQ.TEST({10,20},{10;20})"),
        CellValue::Number(1.0)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            13,
            1,
            "=CHISQ.TEST({10,20,30;40,50,60},{12,18;28,42;48,62})"
        ),
        CellValue::Number(0.6245336123740155)
    );

    // P62-T09: `PHONETIC` & strict-Ref (`0x08`) compile rejection vs split-quoted 3D ref `#NAME?`.
    assert!(
        hms_excel_core::formula::parse_formula("=PHONETIC({1,2})").is_err(),
        "PHONETIC({{1,2}}) must reject at parse time"
    );
    assert!(
        hms_excel_core::formula::parse_formula("=PHONETIC(1)").is_err(),
        "PHONETIC(1) must reject at parse time"
    );
    assert!(
        hms_excel_core::formula::parse_formula("=OFFSET(#NAME?,0,0)").is_err(),
        "OFFSET(#NAME?,0,0) must reject at parse time"
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            13,
            2,
            "=OFFSET(Sheet1:'Data Sheet'!B1,0,0)"
        ),
        CellValue::Error(ExcelError::Name)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            13,
            3,
            "=PHONETIC(Sheet1:'Data Sheet'!B1)"
        ),
        CellValue::Error(ExcelError::Name)
    );

    // P62-T10: `CELL("width")` AutoFit space runs on Tahoma, Gadugi, Javanese Text, Malgun Gothic.
    for (ci, (val, nf, exp_w)) in [
        ("6225", "\"ไทย บาท ถ้วน   \"0", 19.0),
        ("46188", "[$-45C]dddd, dd mmmm yyyy", 26.0),
        ("6225", "\"ᏣᎳᎩ  ᎦᏬᏂᎯ  ᏗᎵᏍᏗ \"0.00", 26.0),
        ("6225", "\"ᐃᓄᒃᑎᑐᑦ  ᐊᑕᒃ   \"0.00", 22.0),
        ("6225", "\"ꦗꦄꦧꦴꦥ  ꦗꦄꦧ  ꦒꦶꦏ \"0.00", 32.0),
        ("6225", "\"한국어  테스트  문자열 \"0.00", 29.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 20 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, val).unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                25,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P62-T10 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass63_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P63-T01, P63-T02, P63-T03 & P63-T04: CAL_HIJRI/B2 LCID fallbacks (`0x0002`, `0x0901`,
    // `0x0014`, `0x0045`, `0x0046`, `0x043C`, `0x0467`, `0x047F`), Yoruba `ddd` (`Aj`/`Ẹt`),
    // bare `B2` / `B2[$-0001]` `0..=59` Monday shift, and 5-digit Thai Buddhist `b`/`bb`.
    for (col, formula, expected) in [
        (
            0u16,
            r####"=TEXT(46200,"[$-60002]ddd|dddd|dd mmm|mmmm|mmmmm yyyy")"####,
            "السبت|السبت|12 محرم|محرم|م 1448",
        ),
        (
            1,
            r####"=TEXT(46200,"B2[$-0002]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "السبت|السبت|12 محرم|محرم 1448",
        ),
        (
            2,
            r####"=TEXT(46200,"B2[$-043C]ddd|dddd|dd mmmm yyyy")"####,
            "السبت|السبت|12 السبت 1448",
        ),
        (
            3,
            r####"=TEXT(46200,"[$-60014]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "السبت|السبت|12 محرم|محرم 1448",
        ),
        (
            4,
            r####"=TEXT(46200,"[$-60045]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "শনি.|শনিবার|12 মহরম|মহরম 1448",
        ),
        (
            5,
            r####"=TEXT(46200,"[$-60046]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "آچ|آچر|12 محرّم|محرّم 1448",
        ),
        (
            6,
            r####"=TEXT(46200,"[$-60467]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "Ase|Asewe|12 haar|haaraana 1448",
        ),
        (7, r####"=TEXT(46202,"[$-6046A]ddd|dddd")"####, "Aj|Ọjọ́ Ajé"),
        (8, r####"=TEXT(46206,"[$-6046A]ddd|dddd")"####, "Ẹt|Ọjọ́ Ẹtì"),
        (
            9,
            r####"=TEXT(0,"B2ddd|dd mmmm yyyy")"####,
            "الإثنين|29 الإثنين 1317",
        ),
        (
            10,
            r####"=TEXT(1,"B2ddd|dd mmmm yyyy")"####,
            "الإثنين|29 الإثنين 1317",
        ),
        (
            11,
            r####"=TEXT(59,"B2ddd|dd mmmm yyyy")"####,
            "الأربعاء|28 الأربعاء 1317",
        ),
        (
            12,
            r####"=TEXT(2958465,"[$-7041E]y|yy|yyy|yyyy|bbbb|bb|e|ee")"####,
            "42|42|10542|10542|10542|54|9999|9999",
        ),
        (
            13,
            r####"=TEXT(2760731,"b|bb|bbbb|yy")"####,
            "00|00|10001|58",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, col, formula),
            CellValue::Text(expected.to_string()),
            "P63-T01..T04 mismatch for {formula}"
        );
    }

    // P63-T05 & P63-T06: Interleaved literals/spaces in fraction denominators & whole part,
    // plus scientific fraction & exponent literals/commas.
    for (col, formula, expected) in [
        (0u16, r####"=TEXT(0.0,"? #/?""x""?")"####, "0      "),
        (1, r####"=TEXT(0.625,"? #/?""x""?")"####, "  5/8x "),
        (2, r####"=TEXT(0.625,"? #/0""a""0")"####, "  5/8a0"),
        (3, r####"=TEXT(0.625,"? #/? ?")"####, "  5/8  "),
        (4, r####"=TEXT(0.625,"? #/??""-""?")"####, "  5/8 -0"),
        (5, r####"=TEXT(0.0625,"? #/??""-""?")"####, "  1/16- "),
        (6, r####"=TEXT(0.625,"? 0""x""0/??")"####, "  0x5/8 "),
        (7, r####"=TEXT(12.375,"? 0""x""0/??")"####, "1 2x3/8 "),
        (8, r####"=TEXT(123.456,"0.0""x""0E+00")"####, "1.2x3E+02"),
        (9, r####"=TEXT(7.0,"0.#""x""0E+00")"####, "7.x0E+00"),
        (10, r####"=TEXT(7.0,"0.?""x""0E+00")"####, "7. x0E+00"),
        (11, r####"=TEXT(1234567,"0.0E+0""x""0")"####, "1.2E+0x6"),
        (12, r####"=TEXT(1234567,"0.0E+,00")"####, "1.2E,+06"),
        (13, r####"=TEXT(-0.00635,"0.0E+,00")"####, "-6.4E,-03"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, col, formula),
            CellValue::Text(expected.to_string()),
            "P63-T05/T06 mismatch for {formula}"
        );
    }

    // P63-T07: Explicit empty trailing-comma arg on `0x08` strict-Ref builtins must compile-reject.
    for bad in [
        r#"=CELL("col",)"#,
        r#"=SUMIF(A1:A3,">0",)"#,
        r#"=AVERAGEIF(A1:A3,">0",)"#,
        "=ROW(,)",
        "=COLUMN(,)",
    ] {
        assert!(
            hms_excel_core::formula::parse_formula(bad).is_err(),
            "P63-T07 expected parse-time reject for {bad}"
        );
    }

    // P63-T08: `CELL("width")` AutoFit on Buginese, Ol Chiki, CJK Unified/Ext-A, Fullwidth, Bopomofo.
    for (ci, (nf, exp_w)) in [
        (r#""ᨀᨁᨂᨃᨄᨅ"            0"#, 19.0),
        (r#""中文测试文本"0"#, 17.0),
        (r#""中文测试文本"                 0"#, 25.0),
        (r#""中文测试文本中文测试文本"0"#, 31.0),
        (r#""㐀㐁㐂㐃㐄㐅"0"#, 17.0),
        (r#""ＡＢＣＤＥＦＧＨ"0"#, 22.0),
        (r#""ㄅㄆㄇㄈㄉㄊㄋㄌ"0"#, 22.0),
        (r#""᱐᱑᱒᱓"            0"#, 14.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, "6325").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                10,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P63-T08 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass64_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P64-T01 & P64-T02: ECMA-376 cal_hi 0x02/0x09/0x0A/0x0B/0x0C forcing + unmapped/neutral/pseudo
    // LCID fallbacks under 0x04/0x08/0x16/0x17.
    for (col, formula, expected) in [
        (
            0u16,
            r####"=TEXT(46215,"[$-20401]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Sun|Sunday|Jul|July|2026",
        ),
        (
            1,
            r####"=TEXT(46215,"[$-90409]ddd|dddd|mmm|mmmm|yyyy")"####,
            "dim.|dimanche|juil.|juillet|2026",
        ),
        (
            2,
            r####"=TEXT(46215,"[$-A0409]ddd|dddd|mmm|mmmm|yyyy")"####,
            "الأحد|الأحد|تموز|تموز|2026",
        ),
        (
            3,
            r####"=TEXT(46215,"[$-B0409]ddd|dddd|mmm|mmmm|yyyy")"####,
            "الأحد|الأحد|يوليو|يوليو|2026",
        ),
        (
            4,
            r####"=TEXT(46215,"[$-C040C]ddd|dddd|mmm|mmmm|yyyy")"####,
            "الأحد|الأحد|يوليو|يوليو|2026",
        ),
        (
            5,
            r####"=TEXT(46215,"[$-40002]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Sun|Sunday|Jul|July|2026",
        ),
        (
            6,
            r####"=TEXT(46215,"[$-80002]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Sun|Sunday|Oct|October|5786",
        ),
        (
            7,
            r####"=TEXT(46215,"[$-80014]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Sun|Sunday|Tamuz|Tamuz|5786",
        ),
        (
            8,
            r####"=TEXT(46215,"[$-160002]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Sun|Sunday|Apr|April|1405",
        ),
        (
            9,
            r####"=TEXT(46215,"[$-171000]ddd|dddd|mmm|mmmm|yyyy")"####,
            "الأحد|الأحد|محرم|محرم|1448",
        ),
        (
            10,
            r####"=TEXT(46215,"[$-17009F]ddd|dddd|dd mmm|mmmm yyyy")"####,
            "الأحد|الأحد|27 محرم|محرم 1448",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, col, formula),
            CellValue::Text(expected.to_string()),
            "P64-T01/T02 mismatch for {formula}"
        );
    }

    // P64-T03, P64-T04, P64-T05, P64-T06, P64-T07 & P64-T08: Fixed-den fractions, commas,
    // fraction %, sci fraction comma, CJK [DBNum1..3], and DateTime subsec with interleaved literal.
    for (col, formula, expected) in [
        (0u16, r####"=TEXT(0.375,"?/016")"####, "6/01 "),
        (1, r####"=TEXT(0.375,"?/008")"####, "3/0  "),
        (2, r####"=TEXT(0.375,"?/0016")"####, "6/00  "),
        (3, r####"=TEXT(0.375,"?/0100")"####, "38/010 "),
        (4, r####"=TEXT(0.375,"?/1""x""6")"####, "2/1x6"),
        (5, r####"=TEXT(0.375,"?/16""x""2")"####, "1/1 x2"),
        (6, r####"=TEXT(0.375,"?/""x""16")"####, "6/x16"),
        (7, r####"=TEXT(1264.625,"0""x"",0 ?/??")"####, "126x,4 5/8 "),
        (8, r####"=TEXT(1264.625,"0,""x""0 ?/??")"####, "126x4 5/8 "),
        (9, r####"=TEXT(0,"0 ?/??,")"####, "0     "),
        (10, r####"=TEXT(0.375,"?/?%")"####, "75/2%"),
        (11, r####"=TEXT(0.375,"0 ?/?%")"####, "37 1/2%"),
        (12, r####"=TEXT(0.375,"?%/?")"####, "75%/2"),
        (13, r####"=TEXT(0.375,"?/?%%")"####, "3750/1%%"),
        (14, r####"=TEXT(6451234,"0.0""a"",0E+00")"####, "6.4a,5E+06"),
        (
            15,
            r####"=TEXT(6451234,"0.0""a"",,0E+00")"####,
            "6.4a,5E+06",
        ),
        (
            16,
            r####"=TEXT(123456,"[DBNum1][$-411]0")"####,
            "一二三四五六",
        ),
        (
            17,
            r####"=TEXT(46208,"[DBNum1][$-804]yyyy-mm-dd")"####,
            "二○二六-○七-○五",
        ),
        (
            18,
            r####"=TEXT(123456,"[DBNum2][$-412]0")"####,
            "壹貳參四伍六",
        ),
        (19, r####"=TEXT(64,"[DBNum3][$-411]0")"####, "６４"),
        (
            20,
            r####"=TEXT(123456,"[DBNum1][$-411]General")"####,
            "十二万三千四百五十六",
        ),
        (21, r####"=TEXT(0.00064,"[s]""x"".00")"####, "55x.30"),
        (22, r####"=TEXT(0.564,"hh:mm:ss .00")"####, "13:32:09 .60"),
        (
            23,
            r####"=TEXT(0.00064,"hh:mm:ss.0 ss.000")"####,
            "00:00:55.2 55.296",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, col, formula),
            CellValue::Text(expected.to_string()),
            "P64-T03..T08 mismatch for {formula}"
        );
    }

    // P64-T03/T04/T07 error paths: i16 fixed-den numerator cap, trailing comma on non-zero, DBNum0.
    for (col, formula) in [
        (0u16, r####"=TEXT(6,"?/32767")"####),
        (1, r####"=TEXT(1264.625,"?/0100")"####),
        (2, r####"=TEXT(0.375,"0 ?/??,")"####),
        (3, r####"=TEXT(6,"[DBNum0][$-411]0")"####),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, col, formula),
            CellValue::Error(ExcelError::Value),
            "P64 expected #VALUE! for {formula}"
        );
    }

    // P64-T09: `CELL("width")` AutoFit on 14 additional Unicode blocks (CJK Punct, FW Symbols,
    // CJK Radicals, Enclosed CJK, Tai Le, New Tai Lue, Phags-pa, Runic, Ogham, Box Drawing,
    // Math Ops, Geometric Shapes, Emoji SMP, CJK Ext-B SMP).
    for (ci, (nf, exp_w)) in [
        (
            "\"\u{3001}\u{3002}\u{300a}\u{300b}\u{300c}\u{300d}\u{3010}\u{3011}\"0",
            16.0,
        ),
        (
            "\"\u{3001}\u{3002}\u{300a}      \u{300b}\u{300c}\u{300d}      \"0",
            19.0,
        ),
        (
            "\"\u{ffe0}\u{ffe1}\u{ffe2}\u{ffe3}\u{ffe4}\u{ffe5}\u{ffe6}\u{ffe5}\"0",
            22.0,
        ),
        (
            "\"\u{ffe0}\u{ffe1}\u{ffe2}      \u{ffe5}\u{ffe6}\u{ffe5}      \"0",
            23.0,
        ),
        (
            "\"\u{2e80}\u{2e81}\u{2e82}\u{2f00}\u{2f01}\u{2f02}\"0",
            17.0,
        ),
        (
            "\"\u{3200}\u{3201}\u{3202}\u{3220}\u{3221}\u{3222}\"0",
            18.0,
        ),
        (
            "\"\u{1950}\u{1951}\u{1952}\u{1953}\u{1954}\u{1955}\u{1956}\u{1957}\"0",
            17.0,
        ),
        (
            "\"\u{1980}\u{1981}\u{1982}\u{1983}\u{1984}\u{1985}\u{1986}\u{1987}\"0",
            17.0,
        ),
        (
            "\"\u{a840}\u{a841}\u{a842}\u{a843}\u{a844}\u{a845}\u{a846}\u{a847}\"0",
            23.0,
        ),
        (
            "\"\u{16a0}\u{16a1}\u{16a2}\u{16a3}\u{16a4}\u{16a5}\u{16a6}\u{16a7}\"0",
            14.0,
        ),
        (
            "\"\u{1681}\u{1682}\u{1683}\u{1684}\u{1685}\u{1686}\u{1687}\u{1688}\"0",
            13.0,
        ),
        (
            "\"\u{2500}\u{2502}\u{250c}\u{2510}\u{2514}\u{2518}\u{251c}\u{2524}\"0",
            16.0,
        ),
        (
            "\"\u{2200}\u{2202}\u{2203}\u{2207}\u{2208}\u{2211}\u{221a}\u{221e}\"0",
            15.0,
        ),
        (
            "\"\u{25a0}\u{25a1}\u{25b2}\u{25bc}\u{25c6}\u{25cb}\u{25cf}\u{25d0}\"0",
            18.0,
        ),
        ("\"\u{1f600}\u{1f601}\u{1f602}\u{1f603}\"0", 17.0),
        ("\"\u{20000}\u{20001}\u{20002}\u{20003}\"0", 13.0),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, "6425").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                10,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P64-T09 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass65_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, ResizeAxisCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P65-T01: `cal_hi` 0x0E..0x14 (INTLDATE.DLL East-Asian Lunar, Saka Era, Korean Traditional).
    for (col, formula, expected) in [
        (
            0u16,
            r####"=TEXT(46233,"[$-E0409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "木|木曜日|六月|六月|六|2026",
        ),
        (
            1,
            r####"=TEXT(46233,"[$-E0412]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "목|목요일|유월|유월|유|2026",
        ),
        (
            2,
            r####"=TEXT(46233,"[$-F0409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "周四|星期四|六月|六月|六|2026",
        ),
        (
            3,
            r####"=TEXT(46233,"[$-F0404]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "週四|星期四|六月|六月|六|2026",
        ),
        (
            4,
            r####"=TEXT(46233,"[$-100409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "Guru|Guruvara|Sravana|Sravana|S|1948",
        ),
        (
            5,
            r####"=TEXT(46233,"[$-100401]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "गुरुवार|गुरुवार|श्रावण|श्रावण|श|1948",
        ),
        (
            6,
            r####"=TEXT(46233,"[$-110409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "周四|星期四|六月|六月|六|2026",
        ),
        (
            7,
            r####"=TEXT(46233,"[$-120409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "Thu|Thursday|Jun|June|J|2026",
        ),
        (
            8,
            r####"=TEXT(46233,"[$-140409]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"####,
            "목|목요일|칠월|칠월|칠|2026",
        ),
        // P65-T02: 7-bit numeral-system byte `0x10..=0x2F` (Myanmar/Ethiopic/Khmer/Mongolian/CJK DBNum).
        (
            9,
            r####"=TEXT(1234567890,"[$-10000409]0")"####,
            "၁၂၃၄၅၆၇၈၉၀",
        ),
        (
            10,
            r####"=TEXT(1234567890,"[$-11000409]0")"####,
            "፩፪፫፬፭፮፯፰፱0",
        ),
        (
            11,
            r####"=TEXT(1234567890,"[$-12000409]0")"####,
            "១២៣៤៥៦៧៨៩០",
        ),
        (
            12,
            r####"=TEXT(1234567890,"[$-13000409]0")"####,
            "᠑᠒᠓᠔᠕᠖᠗᠘᠙᠐",
        ),
        (
            13,
            r####"=TEXT(1234567890,"[$-14000409]0")"####,
            "1234567890",
        ),
        (
            14,
            r####"=TEXT(1234567890,"[$-1B000409]0")"####,
            "一二三四五六七八九〇",
        ),
        (
            15,
            r####"=TEXT(1234567890,"[$-20000409]0")"####,
            "１２３４５６７８９０",
        ),
        (
            16,
            r####"=TEXT(1234567890,"[$-27000409]0")"####,
            "일이삼사오육칠팔구영",
        ),
        (
            17,
            r####"=TEXT(1234.65,"[$-21000409]General")"####,
            "一千二百三十四.六五",
        ),
        // P65-T03: LCID=0 calendar/numsys preservation, B2+cal_hi double offset, Hebrew 0x4C09/0x5C0A.
        (
            18,
            r####"=TEXT(46241,"[$-60000]ddd|mmmm|yyyy")"####,
            "الجمعة|صفر|1448",
        ),
        (
            19,
            r####"=TEXT(46241,"[$-70000]bbbb|yyyy|mmmm")"####,
            "2569|2569|สิงหาคม",
        ),
        (
            20,
            r####"=TEXT(46241,"[$-90000]ddd|mmmm|yyyy")"####,
            "ven.|août|2026",
        ),
        (21, r####"=TEXT(12345,"[$-2000000]0")"####, "١٢٣٤٥"),
        (
            22,
            r####"=TEXT(46241,"B2[$-7041E]ddd|dd mmmm bbbb")"####,
            "ศ.|07 สิงหาคม 3112",
        ),
        (
            23,
            r####"=TEXT(46241,"[$-84C09]ddd|dddd|mmm|mmmm|yyyy")"####,
            "Yom Shishi|Yom Shishi|Tamuz|Tamuz|5786",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, col, formula),
            CellValue::Text(expected.to_string()),
            "P65-T01..T03 mismatch for {formula}"
        );
    }

    // P65-T04..T10: Fractions, DBNum Chinese zero/trillion/yy/elapsed, numsys override, subsecond.
    for (col, formula, expected) in [
        (0u16, r####"=TEXT(0.3125,"?/,16")"####, "5/,16"),
        (1, r####"=TEXT(5.3125,"?/1""a"",6")"####, "32/1a,6"),
        (2, r####"=TEXT(7,"?/16""x""0")"####, "7/1 x0"),
        (3, r####"=TEXT(0.99999,"?/32769")"####, "99999/32769"),
        (4, r####"=TEXT(0.99999,"0 ?/32769")"####, "0 99999/32769"),
        (5, r####"=TEXT(0.4375,"?/32769")"####, "7/32   "),
        (
            6,
            r####"=TEXT(1E+20,"0 ?/8")"####,
            "100000000000000000000    ",
        ),
        (7, r####"=TEXT(0.3125,"0 ?/??""a"",")"####, "0 5/16a,"),
        (8, r####"=TEXT(0.3125,"0 ?/??""a"",," )"####, "0 5/16a,"),
        (9, r####"=TEXT(1E+307,"?/?%")"####, "0/1%"),
        (10, r####"=TEXT(-1E+307,"?/?%")"####, "0/1%"),
        (
            11,
            r####"=TEXT(603125,"[DBNum1][$-804]General")"####,
            "六十万三千一百二十五",
        ),
        (
            12,
            r####"=TEXT(1000000000000,"[DBNum1][$-411]General")"####,
            "一兆",
        ),
        (
            13,
            r####"=TEXT(1000000000000,"[DBNum2][$-404]General")"####,
            "壹兆",
        ),
        (
            14,
            r####"=TEXT(46231,"[DBNum1][$-411]yy/m/d")"####,
            "二十六/七/二十八",
        ),
        (
            15,
            r####"=TEXT(1.65125,"[DBNum1][$-411][h]:mm:ss")"####,
            "三十九:三十七:四十八",
        ),
        (
            16,
            r####"=TEXT(1.65125,"[DBNum3][$-411][h]:mm:ss")"####,
            "３十９:３７:４８",
        ),
        (17, r####"=TEXT(16543,"[DBNum1][$-2000411]0")"####, "١٦٥٤٣"),
        (18, r####"=TEXT(0.000654,"mm.00")"####, "00.51"),
        (19, r####"=TEXT(0.000654,"B2.00")"####, ".51"),
        (20, r####"=TEXT(12345,"[DBNum1][$-411]@")"####, "12345"),
        (21, r####"=TEXT(12345,"[$-2000409]@")"####, "12345"),
        (
            22,
            r####"=TEXT(12345,"[$-27000409]General")"####,
            "일만이천삼백사십오",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, col, formula),
            CellValue::Text(expected.to_string()),
            "P65-T04..T10 mismatch for {formula}"
        );
    }

    // P65 error paths: serial 60 on non-Gregorian cal_hi, mixed fixed/var den, 1e12 ?/??,
    // duplicate/spaced [DBNum*], bogus [g]/[e] tags, leading `.00 ss`.
    for (col, formula) in [
        (0u16, r####"=TEXT(60,"[$-90409]ddd|mmmm|yyyy")"####),
        (1, r####"=TEXT(0.3125,"?/16?")"####),
        (2, r####"=TEXT(0.3125,"?/?16")"####),
        (3, r####"=TEXT(0.3125,"?/""x""16#")"####),
        (4, r####"=TEXT(0.99999,"0 ?/32768")"####),
        (5, r####"=TEXT(1E+12,"?/??")"####),
        (6, r####"=TEXT(16543,"[DBNum1][DBNum2][$-411]0")"####),
        (7, r####"=TEXT(16544,"[ DBNum1 ][$-411]0")"####),
        (8, r####"=TEXT(46231,"[g]yyyy")"####),
        (9, r####"=TEXT(46231,"[ee]yyyy")"####),
        (10, r####"=TEXT(0.000654,".00 ss")"####),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, col, formula),
            CellValue::Error(ExcelError::Value),
            "P65 expected #VALUE! for {formula}"
        );
    }

    // P65-T05 cell display `#`-fill on fixed-denominator overflow (`cf65_291`).
    hist.execute(
        Box::new(ResizeAxisCommand::col_width(
            "Sheet1",
            5,
            Some(18.0 * 7.0 + 5.0),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 5, 5, "0.99999").unwrap();
    let p_ovf = StylePatch::from_json(r#"{"num_format":"0 ?/32768"}"#).unwrap();
    let cc_ovf = CellCoord::new(5, 5).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range("Sheet1", cc_ovf, cc_ovf, p_ovf)),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        wb.get_cell_display("Sheet1", 5, 5).unwrap(),
        "##################"
    );

    // P65-T11: `CELL("width")` AutoFit across all 16 newly verified Unicode blocks.
    for (ci, (nf, exp_w)) in [
        (
            "\"\u{2103}\u{2109}\u{2116}\u{2122}\u{2126}\u{212b}\u{2105}\u{2113}\"0",
            18.0,
        ),
        (
            "\"\u{2153}\u{2154}\u{215b}\u{2160}\u{2161}\u{2162}\u{2163}\u{2164}\"0",
            19.0,
        ),
        (
            "\"\u{2460}\u{2461}\u{2462}\u{2463}\u{2464}\u{24b6}\u{24b7}\u{24b8}\"0",
            25.0,
        ),
        (
            "\"\u{27c0}\u{27c1}\u{27c2}\u{27c5}\u{27c6}\u{2980}\u{2981}\u{2982}\"0",
            15.0,
        ),
        (
            "\"\u{2a00}\u{2a01}\u{2a02}\u{2a03}\u{2a04}\u{2a05}\u{2a06}\u{2a07}\"0",
            18.0,
        ),
        (
            "\"\u{27f0}\u{27f1}\u{27f5}\u{27f6}\u{2900}\u{2901}\u{2902}\u{2903}\"0",
            22.0,
        ),
        (
            "\"\u{2b00}\u{2b01}\u{2b05}\u{2b06}\u{2b50}\u{2b55}\u{2b1b}\u{2b1c}\"0",
            19.0,
        ),
        (
            "\"\u{2400}\u{2401}\u{2402}\u{2403}\u{2404}\u{2405}\u{2406}\u{2407}\"0",
            15.0,
        ),
        (
            "\"\u{3190}\u{3191}\u{3192}\u{3193}\u{3194}\u{3195}\u{3196}\u{3197}\"0",
            22.0,
        ),
        (
            "\"\u{31a0}\u{31a1}\u{31a2}\u{31a3}\u{31a4}\u{31a5}\u{31a6}\u{31a7}\"0",
            22.0,
        ),
        (
            "\"\u{2ff0}\u{2ff1}\u{2ff2}\u{2ff3}\u{2ff4}\u{2ff5}\u{2ff6}\u{2ff7}\"0",
            22.0,
        ),
        (
            "\"\u{fe10}\u{fe11}\u{fe12}\u{fe13}\u{fe14}\u{fe15}\u{fe16}\u{fe17}\"0",
            22.0,
        ),
        (
            "\"\u{fb00}\u{fb01}\u{fb02}\u{fb03}\u{fb04}\u{fb05}\u{fb06}\u{fb13}\"0",
            17.0,
        ),
        (
            "\"\u{a900}\u{a901}\u{a902}\u{a903}\u{a904}\u{a905}\u{a906}\u{a907}\"0",
            9.0,
        ),
        (
            "\"\u{1f100}\u{1f101}\u{1f130}\u{1f131}\u{1f132}\u{1f133}\"0",
            13.0,
        ),
        (
            "\"\u{1f200}\u{1f201}\u{1f210}\u{1f211}\u{1f212}\u{1f213}\"0",
            17.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(3, col).unwrap();
        wb.set_cell_input("Sheet1", 3, col, "6525").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                10,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}4),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P65-T11 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass66_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P66-T01: BINOM.DIST(0, 66, 0.01, TRUE) exact 0-ULP bit match (0x3fe07c00d6094f73)
    match eval_cell(&mut wb, "Sheet1", 0, 0, "=BINOM.DIST(0,66,0.01,TRUE)") {
        CellValue::Number(v) => assert_eq!(v.to_bits(), 0x3fe0_7c00_d609_4f73),
        other => panic!("P66-T01 expected number, got {other:?}"),
    }

    // P66-T02: "@" Text-formatted cell preserves "=..." verbatim as text (computed D* criteria)
    let c_at = CellCoord::new(1, 0).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_at,
            c_at,
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet1", 1, 0, "=1+1").unwrap();
    assert_eq!(
        wb.get_cell_value("Sheet1", 1, 0).unwrap(),
        CellValue::Text("=1+1".to_string())
    );

    // P66-T03: Mixed fixed denominator digit + '?'/'#' rejected by NumberFormat parser
    assert!(hms_excel_core::format::parser::parse_format("?/16?").is_err());
    assert!(hms_excel_core::format::parser::parse_format("?/?16").is_err());

    // P66-T04: Continued-fraction MulDiv signed-i32 / unsigned-u32 improper numerators
    for (formula, exp) in [
        (r#"=TEXT(2147483646.6,"?/?")"#, "4294967293/2"),
        (r#"=TEXT(-2147483646.6,"?/??")"#, "-4294967293/2 "),
        (r#"=TEXT(1073741823.4,"?/?")"#, "3221225470/3"),
        (r#"=TEXT(1073741823.6,"?/???")"#, "3221225471/3  "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, 0, formula),
            CellValue::Text(exp.to_string()),
            "P66-T04 mismatch for {formula}"
        );
    }

    // P66-T05: Zero-fraction trailing literal blanking, literal digits before '0', comma in den, -2E+307% sign
    for (formula, exp) in [
        (r#"=TEXT(66-66,"0 ?/16""x""000")"#, "0         "),
        (r#"=TEXT(0.3125,"?/1""a""23""b""0")"#, "5/1a23b60"),
        (r#"=TEXT(0.3125,"?/1,""a""6")"#, "2/1a6"),
        (r#"=TEXT(-2E+307,"0 ?/?%")"#, "-0    %"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 3, 0, formula),
            CellValue::Text(exp.to_string()),
            "P66-T05 mismatch for {formula}"
        );
    }

    // P66-T06: [DBNum] >255 fallback to General, [$-27] two-digit omit_one, elapsed [h]/[m]/[s], narrow ###
    for (formula, exp) in [
        (r#"=TEXT(1E-300,"[DBNum1][$-411]General")"#, "1E-300"),
        (r#"=TEXT(1E+300,"[DBNum1][$-804]General")"#, "1E+300"),
        (
            r#"=TEXT(46246,"[$-27000409]yyyy-mm-dd")"#,
            "이영이육-영팔-십이",
        ),
        (r#"=TEXT(10/24,"[DBNum1][$-804][h]:mm:ss")"#, "一十:○○:○○"),
        (
            r#"=TEXT(101/24,"[DBNum3][$-804][h]:mm:ss")"#,
            "１百０１:００:００",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 0, formula),
            CellValue::Text(exp.to_string()),
            "P66-T06 mismatch for {formula}"
        );
    }
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(5, Some(40.0))
        .unwrap();
    wb.set_cell_input("Sheet1", 4, 5, "66123").unwrap();
    let c_db = CellCoord::new(4, 5).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_db,
            c_db,
            StylePatch::from_json(r#"{"num_format":"[$-27000409]General"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(wb.get_cell_display("Sheet1", 4, 5).unwrap(), "#####");

    // P66-T07: Lunar 0x0F/0x11 4C09/5C0A dddd, B2[$-D/15] #VALUE!, B2[$-14] Korean Lunar, B2[$-3/5/7], Hebrew 0x08 Adar
    for (formula, exp) in [
        (
            r#"=TEXT(46246,"[$-F4C09]ddd|dddd|mmm|mmmm|mmmmm|yyyy")"#,
            "Wed|星期三|六月|六月|六|2026",
        ),
        (
            r#"=TEXT(46246,"B2[$-30409]ddd|dd mmmm yyyy|bbbb|e|g")"#,
            "Wed|12 August 4294965437|08|4294965437|M",
        ),
        (
            r#"=TEXT(46246,"B2[$-50409]ddd|dd mmmm yyyy|bbbb|e|g")"#,
            "Wed|12 August 6692|4359|4359|",
        ),
        (
            r#"=TEXT(46246,"B2[$-70409]ddd|dd mmmm yyyy|bbbb|e|g")"#,
            "พ.|12 สิงหาคม 3112|3112|2569|",
        ),
        (
            r#"=TEXT(46246,"B2[$-140409]ddd|dd mmmm yyyy|bbbb|e|g")"#,
            "수|30 유월 2026|2026|2026|",
        ),
        (
            r#"=TEXT(45334,"[$-84C09]yyyy-mm-dd|mmm|mmmm|mmmmm")"#,
            "5784-06-03|Adar|Adar|Adar",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 5, 0, formula),
            CellValue::Text(exp.to_string()),
            "P66-T07 mismatch for {formula}"
        );
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            1,
            r#"=TEXT(46246,"B2[$-D0409]ddd|dd mmmm yyyy|bbbb|e|g")"#
        ),
        CellValue::Error(hms_excel_core::grid::ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            2,
            r#"=TEXT(46246,"B2[$-150409]ddd|dd mmmm yyyy|bbbb|e|g")"#
        ),
        CellValue::Error(hms_excel_core::grid::ExcelError::Value)
    );

    // P66-T08: DateSecond arms minutes for subsequent mm
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            6,
            0,
            r#"=TEXT(46246.500664,"ss.00""x""mm")"#
        ),
        CellValue::Text("57.37x00".to_string())
    );

    // P66-T09: Uniscribe ScriptItemize(eScript) CELL("width") across historic, SMP, CJK ExtB, symbols
    for (ci, (nf, exp_w)) in [
        (
            "\"\u{2de0}\u{2de1}\u{2de2}\u{2de3}\u{a640}\u{a641}\u{a642}\u{a643}\"0",
            8.0,
        ),
        (
            "\"\u{1cd0}\u{1cd1}\u{1cd2}\u{1ce9}\u{1cea}\u{1ceb}\u{1cec}\u{1ced}\"0",
            13.0,
        ),
        (
            "\"\u{a830}\u{a831}\u{a832}\u{a833}\u{a834}\u{a835}\u{a836}\u{a837}\"0",
            9.0,
        ),
        (
            "\"\u{10800}\u{10801}\u{10802}\u{10803}\u{10804}\u{10805}\"0",
            13.0,
        ),
        (
            "\"\u{11005}\u{11006}\u{11007}\u{11008}\u{11009}\u{1100a}\"0",
            13.0,
        ),
        (
            "\"\u{11103}\u{11104}\u{11105}\u{11106}\u{11107}\u{11108}\"0",
            11.0,
        ),
        (
            "\"\u{1b000}\u{1b001}\u{1b002}\u{1b003}\u{1b004}\u{1b005}\"0",
            11.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(8, col).unwrap();
        wb.set_cell_input("Sheet1", 8, col, "6626").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                12,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}9),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P66-T09 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass67_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, SetRangeCommand, SetStyleCommand,
    };
    use hms_excel_core::grid::{CellCoord, ExcelError, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    wb.add_sheet_direct("Sheet2_67").unwrap();

    // P67-T01: "@" Text-formatted cell "=SUM(AtLateTbl67)" via SetRangeCommand must NOT poison unresolved_name_table
    let c_trap = CellCoord::new(62, 0).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_trap,
            c_trap,
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            c_trap,
            "=SUM(AtLateTbl67)",
        )),
        &mut wb,
    )
    .unwrap();
    wb.set_cell_input("Sheet2_67", 19, 0, "Amt").unwrap();
    wb.set_cell_input("Sheet2_67", 20, 0, "40").unwrap();
    wb.set_cell_input("Sheet2_67", 21, 0, "27").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet2_67",
            CellCoord::new(19, 0).unwrap(),
            CellCoord::new(21, 0).unwrap(),
            Some("AtLateTbl67".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 62, 1, "=SUM(AtLateTbl67)"),
        CellValue::Number(67.0)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 62, 2, "=SUM(AtLateTbl67[Amt])"),
        CellValue::Number(67.0)
    );

    // P67-T02: Quoted-literal-separated trailing placeholder in fixed fraction denominator
    assert!(hms_excel_core::format::parser::parse_format(r#"?/1"x"6?"#).is_ok());
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, r#"=TEXT(0.4375,"?/1""x""6?")"#),
        CellValue::Text("3/1x6 ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, r#"=TEXT(67,"?/1""x""6?")"#),
        CellValue::Text("402/1x6 ".to_string())
    );

    // P67-T03: Negative non-zero subnormals preserve '-' under [DBNum] / [$-27]
    for (formula, exp) in [
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-411]General")"#,
            "-〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-804]General")"#,
            "-○",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum3][$-804]General")"#,
            "-０",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum2][$-404]General")"#,
            "-零",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[$-27000409]General")"#,
            "-영",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, 0, formula),
            CellValue::Text(exp.to_string()),
            "P67-T03 mismatch for {formula}"
        );
    }

    // P67-T04: Explicit nn7 in 0x1B..=0x27 without [DBNum] uses General scientific + digit map
    for (formula, exp) in [
        (r#"=TEXT(1E+18,"[$-1E000409]General")"#, "一E+一八"),
        (r#"=TEXT(-1E+254,"[$-20000409]General")"#, "-１E+２５４"),
        (r#"=TEXT(1E+299,"[$-9B000409]General")"#, "一E+二九九"),
        (r#"=TEXT(-1E-253,"[$-A0000409]General")"#, "-１E-２５３"),
        (r#"=TEXT(1E-299,"[$-9E000409]General")"#, "一E-二九九"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, 0, formula),
            CellValue::Text(exp.to_string()),
            "P67-T04 mismatch for {formula}"
        );
    }

    // P67-T05: B2[$-cal] serial 60 reject, B2[$-3] double-era + bb/bbbb, B2[$-4] ROC year < 1912 reject & short year
    for fmt in [
        "B2[$-20409]yyyy",
        "B2[$-30409]yyyy",
        "B2[$-50409]yyyy",
        "B2[$-70409]yyyy",
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 3, 0, &format!(r#"=TEXT(60,"{fmt}")"#)),
            CellValue::Error(ExcelError::Value),
            "P67-T05A serial 60 should be #VALUE! for {fmt}"
        );
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            1,
            r#"=TEXT(1,"B2[$-30409]yy|yyyy|bb|bbbb|e|ee|g|ggg|ddd|mmmm")"#
        ),
        CellValue::Text(
            "4294965462|4294965462|94|03|4294965462|4294965462|M|明治|Sun|January".to_string()
        )
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            2,
            r#"=TEXT(2958465,"B2[$-30409]yy|yyyy|bb|bbbb|e|ee|g|ggg|ddd|mmmm")"#
        ),
        CellValue::Text("5963|5963|81|7981|5963|5963|R|令和|Fri|December".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 3, r#"=TEXT(1,"B2[$-40409]yyyy")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            4,
            r#"=TEXT(32516,"B2[$-40409]yy|yyyy|bbbb|e|ee")"#
        ),
        CellValue::Text("07|07|07|07|07".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            5,
            r#"=TEXT(2958465,"B2[$-40409]yy|yyyy|bbbb|e|ee")"#
        ),
        CellValue::Text("8088|8088|8088|8088|8088".to_string())
    );

    // P67-T06: Minute-arming across y/b/e/g/mmm, single-use ss arming, and [s]"x"mm elapsed transfer
    for (formula, exp) in [
        (r#"=TEXT(46247.523456,"h""y""yy""m""mm")"#, "12y26m33"),
        (r#"=TEXT(46247.523456,"ss""y""yyyy""m""mm")"#, "47y2026m33"),
        (
            r#"=TEXT(46247.523456,"[h]""y""yyyy""m""mm")"#,
            "1109940y2026m33",
        ),
        (r#"=TEXT(46247.523456,"[s]""x""mm")"#, "47x67821"),
        (r#"=TEXT(46247.523456,"mm""x""ss""y""mm")"#, "33x47y08"),
        (r#"=TEXT(46247.523456,"ss:mm:ss:mm")"#, "47:33:47:08"),
        (
            r#"=TEXT(46247.523456,"[m]""s""ss""m""mm")"#,
            "66596433s47m08",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 0, formula),
            CellValue::Text(exp.to_string()),
            "P67-T06 mismatch for {formula}"
        );
    }

    // P67-T07: Mixed-subrun Uniscribe CELL("width") AutoFit
    for (ci, (nf, exp_w)) in [
        (
            "\"\u{aae0}\u{aae1}\u{aae2}      \u{aae3}\u{aae4}\u{aae5}      \"0",
            9.0,
        ),
        (
            "\"\u{abc0}\u{abc1}\u{aae0}\u{aae1}\u{abc2}\u{aae2}\"0",
            10.0,
        ),
        ("\"\u{abc0}\u{aae0}      \u{abc1}\u{aae1}      \"0", 14.0),
        ("\"Th\u{01b0}\u{0301}\u{1cd0}\u{1cd1}\u{1cd2}\"0", 8.0),
        (
            "\"a\u{fe20}\u{fe21}\u{fe22}b\u{fe23}\u{fe24}\u{fe25}\"0",
            8.0,
        ),
        ("\"\u{3042}\u{3044}\u{1b000}\u{1b001}\"0", 11.0),
        (
            "\"\u{1fb00}\u{1fb01}\u{1fb02}\u{1fb03}\u{1fb04}\u{1fb05}\"0",
            11.0,
        ),
        (
            "\"\u{25a0}\u{25a1}\u{25b2}\u{25b3}\u{25cf}\u{25cb}\u{25c6}\u{25c7}\"0",
            17.0,
        ),
        (
            "\"\u{10380}\u{10381}\u{10382}\u{10383}\u{10384}\u{10385}\"0",
            15.0,
        ),
        (
            "\"\u{103a0}\u{103a1}\u{103a2}\u{103a3}\u{103a4}\u{103a5}\"0",
            19.0,
        ),
        (
            "\"\u{12000}\u{12001}\u{12002}\u{12003}\u{12004}\u{12005}\"0",
            19.0,
        ),
        (
            "\"\u{ab70}\u{ab71}\u{ab72}\u{ab73}\u{ab74}\u{ab75}\u{ab76}\u{ab77}\"0",
            11.0,
        ),
        (
            "\"\u{ff66}\u{ff67}\u{3042}\u{3044}\u{30a2}\u{30a4}\"0",
            16.0,
        ),
        (
            "\"\u{3042}\u{3044}\u{ff66}\u{ff67}\u{30a2}\u{30a4}\"0",
            16.0,
        ),
        (
            "\"\u{3042}\u{3044}\u{30a2}\u{30a4}\u{ff66}\u{ff67}\"0",
            15.0,
        ),
        (
            "\"\u{ff66}\u{ff67}\u{3042}\u{3044}\u{1b000}\u{1b001}\"0",
            14.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(6, col).unwrap();
        wb.set_cell_input("Sheet1", 6, col, "6727").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                14,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}7),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P67-T07 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass68_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, SetRangeCommand, SetStyleCommand,
    };
    use hms_excel_core::format::{format_cell_display_value, parser::parse_format};
    use hms_excel_core::grid::{CellCoord, StylePatch, Workbook};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P68-T01: Column/row "@" inheritance and color-tagged "[Red]@" Text format must store
    // `=TblLater[Val]` verbatim as text without poisoning unresolved-name tracking.
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            CellCoord::new(1_048_575, 1).unwrap(),
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord::new(2, 0).unwrap(),
            CellCoord::new(2, 16_383).unwrap(),
            StylePatch::from_json(r#"{"num_format":"@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    let c_red = CellCoord::new(0, 2).unwrap();
    hist.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            c_red,
            c_red,
            StylePatch::from_json(r#"{"num_format":"[Red]@"}"#).unwrap(),
        )),
        &mut wb,
    )
    .unwrap();
    assert!(wb.is_text_num_format_at("Sheet1", 0, 1));
    assert!(wb.is_text_num_format_at("Sheet1", 2, 0));
    assert!(wb.is_text_num_format_at("Sheet1", 0, 2));
    // Column "@" cell via SetRangeCommand
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord::new(0, 1).unwrap(),
            "=SUM(TblP68[Amt])".to_string(),
        )),
        &mut wb,
    )
    .unwrap();
    // Row "@" cell via direct input
    wb.set_cell_input("Sheet1", 2, 0, "=SUM(TblP68[Amt])")
        .unwrap();
    // Color-tagged "[Red]@" cell via SetRangeCommand
    hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            c_red,
            "=SUM(TblP68[Amt])".to_string(),
        )),
        &mut wb,
    )
    .unwrap();
    // Create table AFTER entering text formulas in Text-formatted cells
    wb.set_cell_input("Sheet1", 10, 0, "Amt").unwrap();
    wb.set_cell_input("Sheet1", 11, 0, "42").unwrap();
    wb.set_cell_input("Sheet1", 12, 0, "58").unwrap();
    hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord::new(10, 0).unwrap(),
            CellCoord::new(12, 0).unwrap(),
            Some("TblP68".to_string()),
            true,
            None,
        )),
        &mut wb,
    )
    .unwrap();
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 1).unwrap(),
        CellValue::Text("=SUM(TblP68[Amt])".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 2, 0).unwrap(),
        CellValue::Text("=SUM(TblP68[Amt])".to_string())
    );
    assert_eq!(
        wb.get_cell_value("Sheet1", 0, 2).unwrap(),
        CellValue::Text("=SUM(TblP68[Amt])".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 3, "=SUM(TblP68[Amt])"),
        CellValue::Number(100.0)
    );

    // P68-T02: Fixed-denominator trailing `?`/`#`/`0` state machine, comma handling & zero-frac hiding
    for (formula, exp) in [
        (r####"=TEXT(0.5,"?/25""x""?")"####, "1/2 x0"),
        (r####"=TEXT(0.5,"?/25""x""#")"####, "1/2 x"),
        (r####"=TEXT(0.5,"?/25""x""##")"####, "1/2 x0"),
        (r####"=TEXT(0.5,"?/25""x""6?")"####, "3/2 x60"),
        (r####"=TEXT(0.5,"?/25""x""6#")"####, "3/2 x6"),
        (r####"=TEXT(0.5,"?/1""x""6?0")"####, "30/1x6000"),
        (r####"=TEXT(0.4375,"?/1""x""6?0")"####, "26/1x6000"),
        (r####"=TEXT(68.4375,"?/1""x""0?")"####, "1095/1x600"),
        (r####"=TEXT(0.5,"?/1""x""6#2")"####, "31/1x6202"),
        (r####"=TEXT(0.5,"?/1""x""6?2")"####, "31/1x622"),
        (r####"=TEXT(0.5,"?/1""x""6#?")"####, "3/1x600"),
        (r####"=TEXT(0.5,"?/1""x""60?")"####, "30/1x6000"),
        (r####"=TEXT(0.5,"?/1""x""6,?")"####, "3/1x6 "),
        (r####"=TEXT(0.5,"?/16""x"",?")"####, "1/1 x,0"),
        (r####"=TEXT(0,"0 ?/16""x""000")"####, "0         "),
        (r####"=TEXT(0,"0 ?/16""x""?")"####, "0       "),
        (r####"=TEXT(0,"0 ?/16""x""#")"####, "0      "),
        (r####"=TEXT(0,"0 ?/25""x""##")"####, "0       "),
        (r####"=TEXT(0,"0 ?/1""x""6?%")"####, "0       %"),
        (r####"=TEXT(0,"0 ?/1""a""2""b""#")"####, "0        "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 0, formula),
            CellValue::Text(exp.to_string()),
            "P68-T02 mismatch for {formula}"
        );
    }

    // P68-T03: `[DBNum1][$-27000409]General` positional Hangul (`조`), `[DBNum1][$-01000411]General`
    // ASCII fixed-point expansion, and `> 255` UTF-16 `#`-fill in direct cell display / preview.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(2E+12,"[DBNum1][$-27000409]General")"#
        ),
        CellValue::Text("이조".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(3E+16,"[DBNum1][$-27000409]General")"#
        ),
        CellValue::Text("삼영영영영조".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(2E+12,"[DBNum1][$-01000411]General")"#
        ),
        CellValue::Text("2000000000000".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(-2E+254,"[DBNum1][$-01000411]General")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            4,
            r#"=TEXT(2E+12,"[DBNum4][$-412]General")"#
        ),
        CellValue::Text("2E+12".to_string())
    );
    let disp_over255 = format_cell_display_value(
        &CellValue::Number(-2e-253),
        "[DBNum1][$-411]General",
        24,
        false,
    )
    .unwrap();
    assert_eq!(disp_over255.text, "#".repeat(24));

    // P68-T04: `B2[$-3...]` 2-digit zero-padding on `yy/yyyy/ee` and `ey >= 1000` `bb` (`% 100`),
    // plus `B2[$-4...]` `roc >= 1000` `bb` (`% 100`).
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            r#"=TEXT(725366,"B2[$-30409]yy|yyyy|bb|bbbb|e|ee|g|ggg")"#
        ),
        CellValue::Text("00|00|67|1867|0|00|M|明治".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            r#"=TEXT(725567,"B2[$-30409]yy|yyyy|bb|bbbb|e|ee|g|ggg")"#
        ),
        CellValue::Text("01|01|68|1868|1|01|M|明治".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            r#"=TEXT(369262,"B2[$-40409]yy|yyyy|bb|bbbb|e|ee")"#
        ),
        CellValue::Text("1000|1000|00|1000|1000|1000".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            4,
            2,
            r#"=TEXT(2958465,"B2[$-40409]yy|yyyy|bb|bbbb|e|ee")"#
        ),
        CellValue::Text("8088|8088|88|8088|8088|8088".to_string())
    );

    // P68-T05: Parse-time elapsed-bracket conflict rejection, multi-token `[h]` inheritance, and
    // negative pure-elapsed serials.
    for bad in [
        r#"hh"x"[h]"#,
        r#"hh:mm:[h]"#,
        r#"hh"x"[m]"#,
        r#"mm:ss:[m]"#,
        r#"hh"x"[s]"#,
        r#"ss"x"[s]"#,
        r#"[h]"x"[m]"#,
        r#"[h] AM/PM"#,
    ] {
        assert!(
            parse_format(bad).is_err(),
            "expected parse reject for {bad}"
        );
    }
    for (formula, exp) in [
        (r#"=TEXT(46258.615133,"[h]""x""hh")"#, "1110206x1110206"),
        (
            r#"=TEXT(46258.615133,"[h]""x""hh""y""mm")"#,
            "1110206x1110206y45",
        ),
        (r#"=TEXT(46258.615133,"[m]""x""hh""y""hh")"#, "45x1151y1151"),
        (r#"=TEXT(46258.615133,"[s]""x""hh""y""hh")"#, "47x1151y1151"),
        (r#"=TEXT(-1.68,"[h]")"#, "-40"),
        (r#"=TEXT(-1.68,"[m]")"#, "-2419"),
        (r#"=TEXT(-1.68,"[s]")"#, "-145152"),
        (r#"=TEXT(-0.68,"[h]")"#, "-16"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 3, formula),
            CellValue::Text(exp.to_string()),
            "P68-T05 mismatch for {formula}"
        );
    }

    // P68-T06: Uniscribe AutoFit widths for Kana combining marks, Cherokee sticky Gadugi,
    // `eScript == 195` U+2600/U+2601 + U+1F900..1F9FF emoji, Carian U+102A0..102DF, and Number Forms
    // Malgun->Tahoma fallback.
    for (ci, (nf, exp_w)) in [
        (
            "\"\u{304b}\u{3099}\u{304d}\u{3099}\u{30fc}\u{304f}\u{309a}\"0",
            14.0,
        ),
        (
            "\"\u{13a0}\u{13a1}\u{ab70}\u{ab71}\u{13a2}\u{ab72}\"0",
            12.0,
        ),
        ("\"\u{2600}\u{2601}      \u{1f600}\u{1f601}      \"0", 19.0),
        ("\"\u{1f600}\u{1f601}      \u{2600}\u{2601}      \"0", 19.0),
        (
            "\"\u{102a0}\u{102a1}\u{102a2}\u{102a3}\u{102a4}\u{102a5}\"0",
            12.0,
        ),
        (
            "\"\u{2150}\u{2151}\u{2152}\u{2153}\u{2154}\u{2160}\u{2161}\u{2162}\"0",
            19.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(8, col).unwrap();
        wb.set_cell_input("Sheet1", 8, col, "6806").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                16,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}9),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P68-T06 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass69_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::format::format_cell_display_value;
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P69-T01: Multi-section empty+TextOnly `@` formats (`;@`, `;;@`, `;;;@`, `"a";"b";"c";@`)
    // enter literal text input mode (`ISFORMULA == FALSE`), while `0;0;0;@` and `;;;` do not.
    for (col, (nf, expect_literal)) in [
        (";;@", true),
        (";;;@", true),
        (r#""a";"b";"c";@"#, true),
        ("0;0;0;@", false),
        (";;;", false),
    ]
    .into_iter()
    .enumerate()
    {
        let c = col as u16;
        let coord = CellCoord::new(0, c).unwrap();
        let patch = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        wb.set_cell_input("Sheet1", 0, c, "=60+9").unwrap();
        wb.recalculate();
        let col_let = hms_excel_core::grid::col_to_letters(c);
        if expect_literal {
            assert_eq!(
                wb.get_cell_value("Sheet1", 0, c),
                Ok(CellValue::Text("=60+9".to_string())),
                "P69-T01 literal mismatch for {nf}"
            );
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", 1, c, &format!("=ISFORMULA({col_let}1)")),
                CellValue::Bool(false),
                "P69-T01 ISFORMULA mismatch for {nf}"
            );
        } else {
            assert_eq!(
                wb.get_cell_value("Sheet1", 0, c),
                Ok(CellValue::Number(69.0)),
                "P69-T01 formula eval mismatch for {nf}"
            );
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", 1, c, &format!("=ISFORMULA({col_let}1)")),
                CellValue::Bool(true),
                "P69-T01 ISFORMULA mismatch for {nf}"
            );
        }
    }

    // P69-T02: Fixed-denominator tail `(deficit, extra_pos, q_cnt, pending_q_zero)` state machine,
    // post-separator comma acceptance (`?/1"x"6,2`), and `>99999` subsequent run fallback to variable.
    for (formula, exp) in [
        (r####"=TEXT(0.375,"?/1""x""128?0")"####, "480/1x12828000"),
        (r####"=TEXT(0.375,"?/1""x""128?#")"####, "48/1x1282800"),
        (r####"=TEXT(0.375,"?/1""x""128??0")"####, "480/1x128280000"),
        (r####"=TEXT(0.375,"?/1""x""128#?0")"####, "480/1x1282800000"),
        (
            r####"=TEXT(0.375,"?/1""x""128?0?0")"####,
            "4800/1x128280000000",
        ),
        (r####"=TEXT(0.375,"?/1""x""1024??")"####, "384/1x10240240 "),
        (
            r####"=TEXT(0.375,"?/1""x""1024?0")"####,
            "3840/1x10240024000",
        ),
        (
            r####"=TEXT(0.375,"?/1""x""1024??0")"####,
            "3840/1x102400240 00",
        ),
        (r####"=TEXT(0.375,"?/1""x""1024?#")"####, "384/1x1024024000"),
        (r####"=TEXT(0.375,"?/1""x""12345?0")"####, "3/1x12345 0"),
        (
            r####"=TEXT(0.375,"?/1""x""12345??#")"####,
            "4629/1x123452345000",
        ),
        (r####"=TEXT(0.375,"?/16""x""0?0")"####, "3/1 x0000"),
        (r####"=TEXT(0.375,"?/1""x""6,2")"####, "23/1x62"),
        (r####"=TEXT(0.375,"?/1""x""6,0")"####, "23/1x600"),
        (r####"=TEXT(0.375,"?/1""x""6?,2")"####, "23/1x622"),
        (r####"=TEXT(0.375,"?/1""x""6#,2")"####, "23/1x6202"),
        (r####"=TEXT(0,"0 ?/1""x""1024?0")"####, "0                "),
        (r####"=TEXT(0,"0 ?/1""x""1024?#")"####, "0               "),
        (r####"=TEXT(0,"0 ?/1""x""12345?0")"####, "0            "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, 0, formula),
            CellValue::Text(exp.to_string()),
            "P69-T02 mismatch for {formula}"
        );
    }

    // P69-T03: Bare `[DBNum4]General` fixed-point + `#`-fill, negative subnormal `-` on native
    // `nn7` & mixed `General`, and 2/3-section unsigned zero clamp.
    for (formula, exp) in [
        (r#"=TEXT(3E+12,"[DBNum4]General")"#, "3000000000000"),
        (r#"=TEXT(3E+12,"[DBNum4]""k""General")"#, "k3000000000000"),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-02000401]General")"#,
            "-٠",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum4][$-02000401]General")"#,
            "-٠",
        ),
        (r#"=TEXT(0-POWER(0.5,1055.25),"[$-02000401]General")"#, "-٠"),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-411]""k""General")"#,
            "-k〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-02000401]""k""General")"#,
            "-k٠",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-09000449]General")"#,
            "0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-1100045E]General")"#,
            "0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.25),"[DBNum1][$-411]General;[DBNum2][$-411]General")"#,
            "〇",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 3, 0, formula),
            CellValue::Text(exp.to_string()),
            "P69-T03 mismatch for {formula}"
        );
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            3,
            1,
            r#"=TEXT(-3E+254,"[DBNum4]General")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    let db4_hash =
        format_cell_display_value(&CellValue::Number(3e12), "[DBNum4]General", 8, false).unwrap();
    assert_eq!(db4_hash.text, "########");

    // P69-T04: `B2[$-3/4/5/7]` `mmm` stale-table latch and `B2[DBNum1][$-3/4]` positional years.
    for (formula, exp) in [
        (
            r#"=TEXT(DATE(2027,8,15),"B2[$-30409]yyyy~mmm~mmmm~dd~ddd~dddd")"#,
            "4294965438~Aug~August~15~Sat~Saturday",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[$-30411]yyyy~mmm~mmmm~dd~ddd~dddd")"#,
            "4294965438~Aug~August~15~Sat~Saturday",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[$-30411]ddd~mmm~mmmm~ddd~dddd")"#,
            "日~Aug~August~Sat~Saturday",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[$-40404]yyyy~mmm~mmmm~dd~ddd~dddd")"#,
            "01~八月~八月~15~週六~星期六",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[$-50412]ddd~mmm~mmmm~ddd~dddd")"#,
            "일~Aug~August~Sat~Saturday",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[DBNum1][$-30411]yyyy~mm~dd~e~g")"#,
            "十~〇八~十五~十~M",
        ),
        (
            r#"=TEXT(DATE(2027,8,15),"B2[DBNum1][$-40404]yyyy~mm~dd~e~g")"#,
            "十六~○八~十五~十六~",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 0, formula),
            CellValue::Text(exp.to_string()),
            "P69-T04 mismatch for {formula}"
        );
    }

    // P69-T05: Inherited `[h]"a"h` / `[h]"a"h"b"hh` / `[s]"a"s` preserve pure-elapsed-only mode.
    for (formula, exp) in [
        (r#"=TEXT(-1.69,"[h]""a""h")"#, "-40a40"),
        (r#"=TEXT(-3000000,"[h]""a""h")"#, "-72000000a72000000"),
        (
            r#"=TEXT(-3000000,"[h]""a""h""b""hh")"#,
            "-72000000a72000000b72000000",
        ),
        (r#"=TEXT(-1.69,"[s]""a""s")"#, "-146016a146016"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 5, 0, formula),
            CellValue::Text(exp.to_string()),
            "P69-T05 mismatch for {formula}"
        );
    }

    // P69-T06: `Segoe UI Emoji` bidirectional stickiness + BMP Emoji_Presentation (`☕`/`⚡`) +
    // Number Forms `0x2180..=0x218F` Microsoft YaHei fallback.
    for (ci, (nf, exp_w)) in [
        ("\"\u{1f300}\u{1f355}\u{1f525}\u{2600}\u{2605}\"0", 16.0),
        ("\"\u{1f910}\u{1f980}\u{1f9e0}\u{2600}\u{2615}\"0", 19.0),
        ("\"\u{2600}ab\u{1f680}cd\u{26a1}ef\u{1f980}\"0", 21.0),
        ("\"\u{1f680}ab\u{2600}cd\u{1f980}ef\u{26a1}\"0", 21.0),
        (
            "\"\u{2183}\u{2184}\u{2185}\u{2186}\u{2187}\u{2188}\u{2189}\"0",
            17.0,
        ),
        (
            "\"ab\u{2150}\u{2151} 12 \u{2160}\u{2170} \u{2180}\u{2189}cd\"0",
            24.0,
        ),
        (
            "\"\u{2150}      \u{2153}      \u{2180}      \u{2189}\"0",
            20.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(9, col).unwrap();
        wb.set_cell_input("Sheet1", 9, col, "6929").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                17,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}10),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P69-T06 CELL width mismatch for {nf}"
        );
    }
}

#[test]
fn pass70_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P70-T01: `General;;;@` / `General;@` enter literal text mode, while `0;;;@` / `yyyy;;;@` do not.
    for (col, (nf, expect_literal)) in [
        ("General;@", true),
        ("General;;;@", true),
        ("General;General;General;@", true),
        ("0;;;@", false),
        ("yyyy;;;@", false),
    ]
    .into_iter()
    .enumerate()
    {
        let c = col as u16;
        let coord = CellCoord::new(0, c).unwrap();
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"{nf}"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", coord, coord, patch)),
            &mut wb,
        )
        .unwrap();
        wb.set_cell_input("Sheet1", 0, c, "=70+7").unwrap();
        wb.recalculate();
        assert_eq!(
            wb.get_cell_value("Sheet1", 0, c),
            Ok(if expect_literal {
                CellValue::Text("=70+7".to_string())
            } else {
                CellValue::Number(77.0)
            }),
            "P70-T01 mismatch for {nf}"
        );
    }

    // P70-T02: Counted `pending_q_zeros` across embedded zeros, `u16` wrap `1..=32768`, bare comma reject.
    for (formula, exp) in [
        (r####"=TEXT(0.625,"?/1""x""1008??")"####, "630/1x100800800"),
        (
            r####"=TEXT(0.625,"?/1""x""1008??0")"####,
            "6300/1x1008000800000",
        ),
        (
            r####"=TEXT(0.625,"?/1""x""1008??#")"####,
            "630/1x100800800000",
        ),
        (r####"=TEXT(0.625,"?/1""x""5000??")"####, "3125/1x500000000"),
        (r####"=TEXT(0.625,"?/1""x""5000??0")"####, "5/1x500000000"),
        (
            r####"=TEXT(0.625,"?/1""x""99999?0")"####,
            "10594/1x99999695000",
        ),
        (
            r####"=TEXT(0.625,"?/1""x""54321?0")"####,
            "11826/1x54321892200",
        ),
        (
            r####"=TEXT(0.625,"?/1""x""100000?0")"####,
            "10600/1x1696000000000",
        ),
        (r####"=TEXT(0.625,"?/1""x""999999")"####, "10599/1x999999"),
        (
            r####"=TEXT(0.625,"?/10""x""54321?0")"####,
            "11826/10x5432192200",
        ),
        (r####"=TEXT(0.625,"?/1""p""10""q""08??")"####, "5/1p10q0800"),
        (r####"=TEXT(0,"0 ?/1""x""99999?0")"####, "0                "),
        (r####"=TEXT(0,"0 ?/1""x""54321?0")"####, "0                "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, 0, formula),
            CellValue::Text(exp.to_string()),
            "P70-T02 mismatch for {formula}"
        );
    }
    for bad_f in [
        r#"=TEXT(0.625,"?/1,?")"#,
        r#"=TEXT(0.625,"?/1,#")"#,
        r#"=TEXT(0.625,"?/1,?8")"#,
        r#"=TEXT(0.625,"?/1,#8")"#,
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 2, 1, bad_f),
            CellValue::Error(ExcelError::Value),
            "P70-T02 reject mismatch for {bad_f}"
        );
    }

    // P70-T03: Multi-section negative subnormal selection.
    for (formula, exp) in [
        (
            r#"=TEXT(0-POWER(0.5,1053.75),"[DBNum1][$-411]General;[DBNum2][$-411]General;[DBNum3][$-411]General")"#,
            "〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1053.75),"[DBNum1][$-411]General;-[DBNum2][$-411]General;[DBNum3][$-411]General")"#,
            "-〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1053.75),"[DBNum1][$-411]""p""General;[DBNum2][$-411]""q""General")"#,
            "q〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1053.75),"[$-02000401]""p""General;[$-04000439]""q""General")"#,
            "q٠",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 3, 0, formula),
            CellValue::Text(exp.to_string()),
            "P70-T03 mismatch for {formula}"
        );
    }

    // P70-T04: `b2_mmm_clobbered` uses `(month-1).min(6)` & `mmmmm` English; `ey/roc == 100` -> `〇〇`.
    for (formula, exp) in [
        (
            r#"=TEXT(DATE(2028,3,15),"B2[$-30409]ddd~mmm~mmmm~ddd~dddd")"#,
            "Wed~Mar~March~Tue~Tuesday",
        ),
        (
            r#"=TEXT(DATE(2028,3,15),"B2[$-30411]mmm~mmmmm~ddd")"#,
            "Mar~M~Tue",
        ),
        (
            r#"=TEXT(DATE(3886,9,10),"B2[$-50412]mmm~mmmmm~ddd")"#,
            "Sep~S~Sat",
        ),
        (
            r#"=TEXT(DATE(2118,7,15),"B2[DBNum1][$-30411]yy~yyyy~e~ee~bbbb~g~ggg")"#,
            "十~十~十~十~〇〇~M~明治",
        ),
        (
            r#"=TEXT(DATE(2011,3,15),"B2[DBNum1][$-40404]yy~yyyy~e~ee~bbbb~g~ggg")"#,
            "○○~○○~○○~○○~○○~~",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 4, 0, formula),
            CellValue::Text(exp.to_string()),
            "P70-T04 mismatch for {formula}"
        );
    }

    // P70-T05: `[m]"a"m.0` keeps second `m` as month (`1`), while `h:mm:mm:ss` / `h:m:m.00` stay min.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r#"=TEXT(2E-6,"[m]""a""m.0")"#),
        CellValue::Text("0a1.2".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            0,
            r#"=TEXT(46246.500664,"h:mm:mm:ss")"#
        ),
        CellValue::Text("12:00:00:57".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 5, 0, r#"=TEXT(46246.500664,"h:m:m.00")"#),
        CellValue::Text("12:0:0.37".to_string())
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            5,
            0,
            r#"=TEXT(46246.500664,"[h]:mm:mm:ss")"#
        ),
        CellValue::Text("1109916:00:08:57".to_string())
    );

    // P70-T06: `0x25FD..=0x25FE` Emoji_Presentation, `U+2189` Yu Gothic (15px), `U+218A..218B` `.notdef`.
    for (ci, (nf, exp_w)) in [
        ("\"\u{25fd}\u{25fe}\u{2600}\u{2b50}\u{2b55}\"0", 16.0),
        (
            "\"\u{2189}\u{2189}\u{2189}\u{2189}\u{2189}\u{2189}\"0",
            17.0,
        ),
        ("\"\u{218a}\u{218b}\u{218a}\u{218b}\u{218a}\u{218b}\"0", 8.0),
        (
            "\"xy\u{2152}\u{215e} 70 \u{2168}\u{2178} \u{2183}\u{2188}\u{2189}zw\"0",
            25.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(10, col).unwrap();
        wb.set_cell_input("Sheet1", 10, col, "7031").unwrap();
        let p = StylePatch::from_json(&format!(
            r#"{{"num_format":"{}"}}"#,
            nf.replace('"', r#"\""#)
        ))
        .unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                18,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}11),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P70-T06 CELL width mismatch for {nf}"
        );
    }

    // P70-T02 parse-time reject: bare comma(s) after first fixed denominator run followed directly
    // by digit/`?`/`#` fail `StylePatch::from_json` (Excel 16 `Range.NumberFormat` reject).
    for bad in [
        "?/1,8", "?/1,?8", "?/1,#8", "?/1,?", "?/1,#", "?/1,0", "?/0,8", "?/1,,8",
    ] {
        assert!(
            StylePatch::from_json(&format!(r#"{{"num_format":"{bad}"}}"#)).is_err(),
            "expected parse-time reject for {bad}"
        );
    }
    for ok_fmt in ["?/1, 8", "?/1,a8", r#"?/1"x"6,2"#, "?/1,"] {
        let escaped = ok_fmt.replace('"', r#"\""#);
        assert!(
            StylePatch::from_json(&format!(r#"{{"num_format":"{escaped}"}}"#)).is_ok(),
            "expected parse-time accept for {ok_fmt}"
        );
    }

    // P70-T06 (`cf70_0076`): fullwidth digits `U+FF10..=U+FF19` link to `Microsoft YaHei` (`15px`).
    let fw_fmt = "B2[DBNum3][$-30411]yy~yyyy~e~ee~bbbb~g~ggg";
    assert_eq!(
        hms_excel_core::format::format_cell_display_value_ex(
            &CellValue::Number(2_958_463.0),
            fw_fmt,
            54,
            false,
            true,
        )
        .unwrap()
        .text,
        "#".repeat(54)
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value_ex(
            &CellValue::Number(2_958_463.0),
            fw_fmt,
            55,
            false,
            true,
        )
        .unwrap()
        .text,
        "５９６３~５９６３~５９６３~５９６３~７９８１~R~令和"
    );
}

#[test]
fn pass71_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P71-T01: `u32` saturating fixed-denom parse keeping `32769..=65535`, plus exact `pending_q_zeros`
    // (`pending_q_zeros += 1 + q_cnt + q_sp` on `0`/`#`).
    for (formula, exp) in [
        (r#"=TEXT(0.6875,"?/1""z""65535")"#, "2/1z65535"),
        (r#"=TEXT(0.6875,"?/1""z""65535??????")"#, "2/1z65535      "),
        (
            r#"=TEXT(-0.8125,"?/1""z""65535??????")"#,
            "-4/1z65535      ",
        ),
        (
            r#"=TEXT(0.6875,"?/1""z""65535###????")"#,
            "2/1z65535000000 ",
        ),
        (r#"=TEXT(0.6875,"?/1""z""65535??#")"#, "2/1z65535  0"),
        (r#"=TEXT(0.5625,"?/1""w""32767000000")"#, "4/1w32767000000"),
        (r#"=TEXT(0.5625,"?/1""w""65534000000")"#, "4/1w65534000000"),
        (
            r#"=TEXT(0.5625,"?/1""w""131071###???")"#,
            "4/1w131071000000",
        ),
        (
            r#"=TEXT(0.5625,"?/1""w""196609000000")"#,
            "4/1w196609000000",
        ),
        (
            r#"=TEXT(0.5625,"?/1""w""500000000000")"#,
            "4/1w500000000000",
        ),
        (r#"=TEXT(0.6875,"?/1""z""2147483648")"#, "11/1z2147483648"),
        (
            r#"=TEXT(0.6875,"?/1""z""3276700000")"#,
            "21362/1z32767107200000",
        ),
        (r#"=TEXT(67-67,"?/1""w""327670??#??")"#, "0/1w3276700 0000"),
        (
            r#"=TEXT(0.5625,"?/1""w""327670??#??")"#,
            "9/1w32767600 0000",
        ),
        (
            r#"=TEXT(67-67,"?/1""w""327670??##?????")"#,
            "0/1w3276700 0000000 ",
        ),
        (
            r#"=TEXT(67-67,"?/1""w""3276700??#?????")"#,
            "0/1w327670000000000  ",
        ),
        (
            r#"=TEXT(67-67,"?/1""w""327670?#?#??")"#,
            "0/1w32767000000000",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, 0, formula),
            CellValue::Text(exp.to_string()),
            "P71-T01 mismatch for {formula}"
        );
    }

    // P71-T02: Negative subnormal multi-section routing (`[DBNum4]`, leading `-`, `nn7=0x11`).
    for (formula, exp) in [
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[DBNum4][$-404]General;[DBNum1][$-404]General;[DBNum2][$-404]General")"#,
            "○",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[DBNum4]General;[DBNum1]General;[DBNum2]General")"#,
            "0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"-[DBNum1][$-411]General;[DBNum2][$-411]General;-[DBNum3][$-411]General")"#,
            "〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[DBNum1][$-411]General;-[DBNum2][$-411]General;-[DBNum3][$-411]General")"#,
            "-〇",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[$-09000409]""f""General;[$-11000411]""j""General;[$-02000401]""a""General")"#,
            "a0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[$-09000409]""f""General;[$-11000411]""j""General")"#,
            "f0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[$-11000401]""r""General;-[$-02000401]""s""General;[$-04000439]""t""General")"#,
            "t0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1051.25),"[$-02000401]""a""General;General;[$-0D00041E]""z""General")"#,
            "٠",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 1, 0, formula),
            CellValue::Text(exp.to_string()),
            "P71-T02 mismatch for {formula}"
        );
    }

    // P71-T03: Arrows (`0x2190..=0x21FF`) use `Cambria Math`, and `0x2580..=0x25FF` stays sticky
    // in `Segoe UI Symbol` once a `Segoe UI Symbol` run is active.
    for (ci, (s, exp_w)) in [
        (
            "\u{2198}\u{2199}\u{219a}\u{219b}\u{219c}\u{219d}\u{219e}\u{219f}",
            16.0,
        ),
        (
            "\u{21b0}\u{21b1}\u{21b2}\u{21b3}\u{21b4}\u{21b5}\u{21b6}\u{21b7}",
            12.0,
        ),
        (
            "\u{25a0}\u{25a1}\u{25a2}\u{25a3}\u{25a4}\u{25a5}\u{25a6}\u{25a7}",
            15.0,
        ),
        (
            "\u{25b0}\u{25b1}\u{25b2}\u{25b3}\u{25b4}\u{25b5}\u{25b6}\u{25b7}",
            17.0,
        ),
        (
            "\u{25c0}\u{25c1}\u{25c2}\u{25c3}\u{25c4}\u{25c5}\u{25c6}\u{25c7}",
            16.0,
        ),
        (
            "\u{25cf}\u{25d0}\u{25d1}\u{25d2}\u{25d3}\u{25d4}\u{25d5}\u{25d6}\u{25d7}",
            18.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(10, col).unwrap();
        wb.set_cell_input("Sheet1", 10, col, "1").unwrap();
        let p = StylePatch::from_json(&format!(r#"{{"num_format":"\"{s}\"0"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                18,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}11),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P71-T03 CELL width mismatch for {s}"
        );
    }
}

#[test]
fn pass72_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    // P72-T01: `0x2B60..=0x2BFF` (`esc == 5`) -> `Segoe UI Symbol`, and Enclosed Alphanumerics
    // `0x2474..=0x2482` -> `Malgun Gothic` (15px), `0x2483..=0x24E9` -> `MS Gothic` (16px) /
    // `Segoe UI Symbol` (13px).
    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();
    for (ci, (s, exp_w)) in [
        (
            "\u{2b60}\u{2b61}\u{2b62}\u{2b63}\u{2b64}\u{2b65}\u{2b66}\u{2b67}",
            13.0,
        ),
        (
            "\u{2bc0}\u{2bc1}\u{2bc2}\u{2bc3}\u{2bc5}\u{2bc6}\u{2bc7}\u{2bc8}",
            16.0,
        ),
        (
            "\u{2474}\u{2475}\u{2476}\u{2477}\u{2478}\u{2479}\u{247a}\u{247b}",
            19.0,
        ),
        (
            "\u{2488}\u{2489}\u{248a}\u{248b}\u{248c}\u{248d}\u{248e}\u{248f}",
            20.0,
        ),
        (
            "\u{249c}\u{249d}\u{249e}\u{249f}\u{24a0}\u{24a1}\u{24a2}\u{24a3}",
            20.0,
        ),
        (
            "\u{24d0}\u{24d1}\u{24d2}\u{24d3}\u{24d4}\u{24d5}\u{24d6}\u{24d7}",
            20.0,
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let col = 10 + ci as u16;
        let cc = CellCoord::new(10, col).unwrap();
        wb.set_cell_input("Sheet1", 10, col, "1").unwrap();
        let p = StylePatch::from_json(&format!(r#"{{"num_format":"\"{s}\"0"}}"#)).unwrap();
        hist.execute(
            Box::new(SetStyleCommand::range("Sheet1", cc, cc, p)),
            &mut wb,
        )
        .unwrap();
        let col_let = hms_excel_core::grid::col_to_letters(col);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                18,
                col,
                &format!(r#"=INDEX(CELL("width",{col_let}11),1,1)"#)
            ),
            CellValue::Number(exp_w),
            "P72-T01 CELL width mismatch for {s}"
        );
    }

    // P72-T02: 1904 multi-section formats mixing unquoted `e` (DateTime) with `General`.
    let mut wb04 = Workbook::new();
    wb04.set_date_1904(true);
    for (formula, exp) in [
        (
            r#"=TEXT(0-POWER(0.5,1055.5)+0,"[$-09000449]""""t""""General;[$-1100045E]""""e""""General;[$-02000401]""""a""""General")"#,
            "௧௯0௪0.௫",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.5)+0,"[$-11000409]""""e""""General;-[$-09000409]""""t""""General")"#,
            "፩፱0፬0.፭",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.5)+0,"""""e""""General;""""t""""General;""""z""""General")"#,
            "z0",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1055.5)+0,"[$-11000409]""""e""""General;-[$-09000409]""""t""""General;""""z""""General")"#,
            "z0",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb04, "Sheet1", 0, 0, formula),
            CellValue::Text(exp.to_string()),
            "P72-T02 mismatch for {formula}"
        );
    }
}

#[test]
fn pass73_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, SetRangeCommand, SetStyleCommand,
    };
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut hist = CommandHistory::new();

    // P73-T01: 1900 negative non-zero subnormals clamped to 0.0 for DateTime+General sections.
    for (formula, exp) in [
        (
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"eGeneral;General")"#,
            "19000.5",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"yyyyGeneral;General")"#,
            "19000.5",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"General;General;eGeneral")"#,
            "19000.5",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"[$-11000409]eGeneral;-[$-09000409]tGeneral")"#,
            "፩፱000.፭",
        ),
        // P73-T02: 1-sec `[h]General` on real non-zero negative subnormals emits unsigned `"00"`.
        (r#"=TEXT(0-POWER(0.5,1069.25)+0,"[h]General")"#, "00"),
        (r#"=TEXT(0-POWER(0.5,1051.75)+0,"[h]General")"#, "00"),
        // P73-T04: `[DBNum1..4]` + `eGeneral`/`General` full precision.
        (
            r#"=TEXT(0-POWER(0.5,1022),"[DBNum1]eGeneral;[DBNum2]General")"#,
            "2.2250738585072E-308",
        ),
        (r#"=TEXT(1E-12,"[DBNum1]eGeneral")"#, "19000.5000000864"),
        (r#"=TEXT(1E-12,"[DBNum4]eGeneral")"#, "19000.5000000864"),
        // P73-T05: Fixed-den overflow placement (`?` after lit, `#`/`0` before lit).
        (r##"=TEXT(0.6875,"#/1""q""999000")"##, "10973/15960q999000"),
        (r##"=TEXT(0.6875,"0/1""q""00?0#")"##, "11/16q000000"),
        (r##"=TEXT(0.6875,"#/8""a""00")"##, "11/86a00"),
        (r##"=TEXT(0.6875,"000/1""q""00")"##, "011/16q00"),
        (r##"=TEXT(0.6875,"?/1""q""999000")"##, "10973/1q9995960000"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, 0, formula),
            CellValue::Text(exp.to_string()),
            "P73 1900 mismatch for {formula}"
        );
    }
    // P73-T01: `eGeneral;-eGeneral` in 1900 still errors `#VALUE!`.
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            0,
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"eGeneral;-eGeneral")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
    // P73-T06: Decimal+fraction & invalid den/comma rejects.
    for bad in [
        r##"=TEXT(0.6875,"0.0 ?/8")"##,
        r##"=TEXT(0.6875,"0.0 #/8")"##,
        r##"=TEXT(0.6875,"# ?/4294967295")"##,
        r##"=TEXT(0.6875,"#,? /16")"##,
        r##"=TEXT(0.6875,"#,?/16")"##,
        r##"=TEXT(0.6875,"#,,?/16")"##,
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, 0, bad),
            CellValue::Error(ExcelError::Value),
            "P73-T06 reject mismatch for {bad}"
        );
    }
    // P73-T07: Left-to-right binary arithmetic error precedence.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, r#"="x"+1/0"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 0, r#"=1/0+"x""#),
        CellValue::Error(ExcelError::Div0)
    );

    // P73-T02 & P73-T03 (1904 epoch)
    let mut wb04 = Workbook::new();
    wb04.set_date_1904(true);
    for (formula, exp) in [
        (r#"=TEXT(0-POWER(0.5,1055.5)+0,"[h]General")"#, "00"),
        (
            r#"=TEXT(0-POWER(0.5,1055.5)+0,"eGeneral;-eGeneral")"#,
            "-19040.5",
        ),
        (
            r#"=TEXT(0-POWER(0.5,1069.25)+0,"eGeneral;-eGeneral")"#,
            "-19040.5",
        ),
        (r#"=TEXT(1E-12,"[DBNum1]eGeneral")"#, "19040.5000000864"),
    ] {
        assert_eq!(
            eval_cell(&mut wb04, "Sheet1", 0, 0, formula),
            CellValue::Text(exp.to_string()),
            "P73 1904 mismatch for {formula}"
        );
    }

    // P73-T08: Structured-ref formula directly below a table enables Totals Row (`ShowTotals=True`)
    // keeping `DataBodyRange` unchanged so `AVERAGE(Tbl_73[Item73])` stays `28.0`.
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 30, col: 0 },
            "Item73",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 30, col: 1 },
            "Qty73",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 31, col: 0 },
            "12",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 31, col: 1 },
            "33",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 32, col: 0 },
            "44",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 32, col: 1 },
            "55",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(CreateTableCommand::new(
            "Sheet1",
            CellCoord { row: 30, col: 0 },
            CellCoord { row: 32, col: 1 },
            Some("Tbl_73".to_string()),
            true,
            None,
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 33, col: 0 },
            "=SUM(Tbl_73[Qty73])",
        )),
        &mut wb,
    );
    let _ = hist.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 34, col: 0 },
            "=AVERAGE(Tbl_73[Item73])",
        )),
        &mut wb,
    );
    wb.recalculate();
    assert_eq!(
        wb.get_cell_value("Sheet1", 34, 0),
        Ok(CellValue::Number(28.0)),
        "P73-T08 AVERAGE(Tbl_73[Item73])"
    );

    // P73-T09: Unicode BMP & mixed-order `CELL("width")` checks.
    for (label, text, exp_w) in [
        (
            "2300_2307",
            "\u{2300}\u{2301}\u{2302}\u{2303}\u{2304}\u{2305}\u{2306}\u{2307}",
            11.0,
        ),
        (
            "256c_2573",
            "\u{256C}\u{256D}\u{256E}\u{256F}\u{2570}\u{2571}\u{2572}\u{2573}",
            14.0,
        ),
        (
            "2b58_2b5f",
            "\u{2B58}\u{2B59}\u{2B5A}\u{2B5B}\u{2B5C}\u{2B5D}\u{2B5E}\u{2B5F}",
            16.0,
        ),
        (
            "2bd0_2bd7",
            "\u{2BD0}\u{2BD1}\u{2BD2}\u{2BD3}\u{2BD4}\u{2BD5}\u{2BD6}\u{2BD7}",
            8.0,
        ),
        (
            "2be0_2be7",
            "\u{2BE0}\u{2BE1}\u{2BE2}\u{2BE3}\u{2BE4}\u{2BE5}\u{2BE6}\u{2BE7}",
            8.0,
        ),
        (
            "3020_3027",
            "\u{3020}\u{3021}\u{3022}\u{3023}\u{3024}\u{3025}\u{3026}\u{3027}",
            19.0,
        ),
        (
            "3030_3037",
            "\u{3030}\u{3031}\u{3032}\u{3033}\u{3034}\u{3035}\u{3036}\u{3037}",
            20.0,
        ),
        (
            "mix_cal_sym_mal",
            "A\u{2B60}\u{2474}\u{2488}\u{24B6}\u{24D0}",
            12.0,
        ),
        (
            "mix_sym_mal_msg",
            "\u{2B60}\u{2474}\u{2488}\u{24B6}\u{24D0}",
            11.0,
        ),
    ] {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"\"{text}\"0"}}"#)).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        let got = eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#);
        assert_eq!(got, CellValue::Number(exp_w), "P73-T09 {label}");
    }
}

#[test]
fn pass74_remediation_parity() {
    use hms_excel_core::commands::{
        CommandHistory, CreateTableCommand, SetRangeCommand, SetStyleCommand,
    };
    use hms_excel_core::grid::{CellCoord, StylePatch};

    // P74-T01 & P74-T02: negative subnormal routing in 3-sec elapsed General & conditional [=0]
    for date_1904 in [false, true] {
        let mut wb = Workbook::new();
        wb.set_date_1904(date_1904);
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                0,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"[h]General;-[h]General;""0""")"#
            ),
            CellValue::Text("0".to_string()),
            "P74-T01 [h] d1904={date_1904}"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                1,
                r#"=TEXT(0-POWER(0.5,1066.75)+0,"[m]General;-[m]General;""0""")"#
            ),
            CellValue::Text("0".to_string()),
            "P74-T01 [m] d1904={date_1904}"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                2,
                r#"=TEXT(0-POWER(0.5,1045.5)+0,"[s]General;-[s]General;""0""")"#
            ),
            CellValue::Text("0".to_string()),
            "P74-T01 [s] d1904={date_1904}"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                3,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"eGeneral;-eGeneral;""0""")"#
            ),
            if date_1904 {
                CellValue::Text("-19040.5".to_string())
            } else {
                CellValue::Error(ExcelError::Value)
            },
            "P74-T01 non-elapsed d1904={date_1904}"
        );
    }
    {
        let mut wb = Workbook::new();
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                0,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"[=0]eGeneral;General")"#
            ),
            CellValue::Text("19000.5".to_string()),
            "P74-T02 [=0]"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                1,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"[<>0]eGeneral;General")"#
            ),
            CellValue::Error(ExcelError::Value),
            "P74-T02 [<>0]"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                2,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"[<=0]eGeneral;General")"#
            ),
            CellValue::Error(ExcelError::Value),
            "P74-T02 [<=0]"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                3,
                r#"=TEXT(0-POWER(0.5,1050.25)+0,"[>0]eGeneral;General")"#
            ),
            CellValue::Text("0".to_string()),
            "P74-T02 [>0]"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                4,
                r#"=TEXT(0-POWER(0.5,1022)+0,"[=0]eGeneral;General")"#
            ),
            CellValue::Text("-2.2251E-308".to_string()),
            "P74-T02 min_normal"
        );
    }

    // P74-T03: DBNum1/DBNum2 >= 1E+255 preserves full 15 sig figs
    {
        let mut wb = Workbook::new();
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                0,
                r#"=TEXT(1.23456789012345E+255,"[DBNum1][$-411]General")"#
            ),
            CellValue::Text("1.23456789012345E+255".to_string()),
            "P74-T03 DBNum1 1e255"
        );
        assert_eq!(
            eval_cell(
                &mut wb,
                "Sheet1",
                0,
                1,
                r#"=TEXT(-1.23456789012345E+256,"[DBNum2][$-804]General")"#
            ),
            CellValue::Text("-1.23456789012345E+256".to_string()),
            "P74-T03 DBNum2 -1e256"
        );
    }

    // P74-T04..T08: fraction fixed-den padding/overflow, dot-in-fraction, comma blanking
    {
        let mut wb = Workbook::new();
        let cases = [
            (r##"=TEXT(0.3125,"# #/99999""end""")"##, "5/99end"),
            (r##"=TEXT(0.3125,"# 0/99999""end""")"##, "5/99end"),
            (r##"=TEXT(0.3125,"# ?/99999""end""")"##, " 5/99   end"),
            (r#"=TEXT(0.3125,"0 0/99999")"#, "0 5/99"),
            (r##"=TEXT(0.00001,"# #/99999""end""")"##, "1/999990end"),
            (r##"=TEXT(-0.00001,"# 0/99999""end""")"##, "-1/999990end"),
            (r##"=TEXT(0.00001,"# ?/99999""end""")"##, " 1/99999end"),
            (r#"=TEXT(0.3125,"0/1""q""123")"#, "38/123q123"),
            (r##"=TEXT(0.3125,"#/1""q""123")"##, "38/123q123"),
            (r#"=TEXT(0.3125,"?/1""q""123")"#, "38/1q123"),
            (r#"=TEXT(0.3125,"0/2""q""123")"#, "38/223q123"),
            (r#"=TEXT(0.3125,"0/1""q""123?")"#, "38/123q123 "),
            (r#"=TEXT(0.3125,"0/1""q""123456")"#, "5/16q123456"),
            (r#"=TEXT(0,"0/1""q""123")"#, "0/123q123"),
            (r##"=TEXT(0,"# #/1""q""123")"##, "0q123"),
            (r##"=TEXT(0,"#/16""a""00")"##, "0/1a00"),
            (r#"=TEXT(0,"0/16""a""00")"#, "0/1a00"),
            (r#"=TEXT(0,"?/16""a""00")"#, "0/1 a00"),
            (r#"=TEXT(0.625,"0. 0/8")"#, "05. 0/8"),
            (r#"=TEXT(12.375,"0. 0/8")"#, "123. 0/8"),
            (r#"=TEXT(-3.25,"0. 0/8")"#, "-32. 0/8"),
            (r#"=TEXT(0,"0. 0/8")"#, "00. 0/8"),
            (r#"=TEXT(12.375,"0. #/8")"#, "123. /8"),
            (r#"=TEXT(12.375,"0. ?/8")"#, "123.  /8"),
            (r#"=TEXT(1,"0. #/8")"#, "1"),
            (r#"=TEXT(1,"0. ?/8")"#, "1      "),
            (r##"=TEXT(0.625,"#""x"",?/8")"##, "  5/8"),
            (r##"=TEXT(12.375,"#""x"",?/8")"##, "12x,3/8"),
        ];
        for (idx, (formula, expected)) in cases.iter().enumerate() {
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", idx as u32, 0, formula),
                CellValue::Text((*expected).to_string()),
                "P74-T04..T08 {formula}"
            );
        }
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 40, 0, r##"=TEXT(0.625,"#. 0/8")"##),
            CellValue::Error(ExcelError::Value),
            "P74-T07 #. 0/8 on 0.625"
        );
    }

    // P74-T09: LHS-first arithmetic coercion with cell references
    {
        let mut wb = Workbook::new();
        let _ = wb.set_cell_input("Sheet1", 0, 0, "pulsar74");
        let _ = wb.set_cell_input("Sheet1", 5, 0, r#"="""#);
        let _ = wb.set_cell_input("Sheet1", 10, 0, "=1/0");
        let _ = wb.set_cell_input("Sheet1", 11, 0, "=NA()");
        let _ = wb.set_cell_input("Sheet1", 13, 0, "=SQRT(-1)");
        wb.recalculate();
        for (idx, f) in ["=A1+A11", "=A6+A11", "=A1+A14", "=A1+A12", "=A1^A11"]
            .iter()
            .enumerate()
        {
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", idx as u32, 3, f),
                CellValue::Error(ExcelError::Value),
                "P74-T09 {f}"
            );
        }
    }

    // P74-T10: plain formula directly below a table enables ShowTotals & preserves DataBodyRange
    {
        let mut wb = Workbook::new();
        let mut hist = CommandHistory::new();
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 50, col: 0 },
                "ItemC",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 50, col: 1 },
                "QtyC",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 51, col: 0 },
                "a",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 51, col: 1 },
                "10",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 52, col: 0 },
                "b",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 52, col: 1 },
                "20",
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(CreateTableCommand::new(
                "Sheet1",
                CellCoord { row: 50, col: 0 },
                CellCoord { row: 52, col: 1 },
                Some("TblC_74".to_string()),
                true,
                None,
            )),
            &mut wb,
        );
        let _ = hist.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 53, col: 0 },
                "=1+2",
            )),
            &mut wb,
        );
        let tbl = wb
            .sheet("Sheet1")
            .unwrap()
            .tables()
            .iter()
            .find(|t| t.name == "TblC_74")
            .unwrap();
        assert_eq!(tbl.totals_row_count, 1, "P74-T10 ShowTotals");
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 0, 4, "=ROWS(TblC_74[QtyC])"),
            CellValue::Number(2.0),
            "P74-T10 DataBodyRange rows"
        );
    }

    // P74-T11: 8 fresh BMP Unicode fallback width samples + u_2020_2027 regression guard
    #[cfg(windows)]
    for (label, text, exp_w) in [
        (
            "u_2020_2027",
            "\u{2020}\u{2021}\u{2022}\u{2023}\u{2024}\u{2025}\u{2026}\u{2027}",
            9.0,
        ),
        (
            "u_2030_2037",
            "\u{2030}\u{2031}\u{2032}\u{2033}\u{2034}\u{2035}\u{2036}\u{2037}",
            13.0,
        ),
        (
            "u_2038_203f",
            "\u{2038}\u{2039}\u{203A}\u{203B}\u{203C}\u{203D}\u{203E}\u{203F}",
            10.0,
        ),
        (
            "u_23a0_23a7",
            "\u{23A0}\u{23A1}\u{23A2}\u{23A3}\u{23A4}\u{23A5}\u{23A6}\u{23A7}",
            8.0,
        ),
        ("u_26a1_2474_24d0", "\u{26A1}\u{2474}\u{24D0}", 8.0),
        (
            "u_3028_302f",
            "\u{3028}\u{3029}\u{302A}\u{302B}\u{302C}\u{302D}\u{302E}\u{302F}",
            21.0,
        ),
        (
            "u_30f8_30ff",
            "\u{30F8}\u{30F9}\u{30FA}\u{30FB}\u{30FC}\u{30FD}\u{30FE}\u{30FF}",
            20.0,
        ),
        (
            "u_fb40_fb47",
            "\u{FB40}\u{FB41}\u{FB42}\u{FB43}\u{FB44}\u{FB45}\u{FB46}\u{FB47}",
            10.0,
        ),
        ("mix_hwk_fw_cjk", "\u{FF71}\u{FF21}\u{3010}\u{3042}", 9.0),
    ] {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"\"{text}\"0"}}"#)).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        let got = eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#);
        assert_eq!(got, CellValue::Number(exp_w), "P74-T11 {label}");
    }
}

#[test]
fn pass75_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    // P75-T01 & P75-T02: 2-sec elapsed General, negative subnormal conditional truth table,
    // and -f64::MIN_POSITIVE literal fallback sign preservation.
    {
        let mut wb = Workbook::new();
        let _ = wb.set_cell_input("Sheet1", 4, 6, "=0-POWER(0.5,1051.5)");
        let _ = wb.set_cell_input("Sheet1", 10, 6, "=0-POWER(0.5,1022)");
        wb.recalculate();
        let cases = [
            (r##"=TEXT(G5,"[h]General;-[h]General")"##, "00"),
            (r##"=TEXT(G5,"[m]General;-[m]General")"##, "00"),
            (r##"=TEXT(G5,"[s]General;-[s]General")"##, "00"),
            (r##"=TEXT(G5,"[=0]eGeneral;General")"##, "19000.5"),
            (r##"=TEXT(G5,"[>=0]eGeneral;General")"##, "19000.5"),
            (r##"=TEXT(G5,"[=0]General;""neg75""")"##, "-neg75"),
            (r##"=TEXT(G5,"[=0]""hit75"";""miss75""")"##, "-miss75"),
            (r##"=TEXT(G5,"[=0][s]General;""fb75""")"##, "-fb75"),
            (r##"=TEXT(G5,"[<=0]""hit75"";""miss75""")"##, "-hit75"),
            (r##"=TEXT(G5,"[<>0]""hit75"";""miss75""")"##, "-hit75"),
            (r##"=TEXT(G5,"[<0]""hit75"";""miss75""")"##, "hit75"),
            (r##"=TEXT(G5,"[>=0]""hit75"";""miss75""")"##, "miss75"),
            (r##"=TEXT(G5,"[<0]General;""neg75""")"##, "neg75"),
            (r##"=TEXT(G5,"[<>0]General;""neg75""")"##, "neg75"),
            (r##"=TEXT(G5,"[<=0]General;""neg75""")"##, "0"),
            (r##"=TEXT(G5,"[>=0]General;""neg75""")"##, "neg75"),
            (r##"=TEXT(G5,"[<0][h]General;General")"##, "0"),
            (r##"=TEXT(G5,"[<>0][h]General;General")"##, "0"),
            (r##"=TEXT(G5,"[<=0][h]General;General")"##, "00"),
            (r##"=TEXT(G5,"[>=0][h]General;General")"##, "00"),
            (r##"=TEXT(G5,"[=0][h]General;General")"##, "00"),
            (r##"=TEXT(G5,"[=0][m]General;0.0")"##, "00"),
            (r##"=TEXT(G5,"[>=0][m]General;0.0")"##, "0.0"),
            (r##"=TEXT(G5,"[>=0][s]General;""fb75""")"##, "fb75"),
            (r##"=TEXT(G5,"[>=0]eGeneral;""lt""")"##, "lt"),
            (r##"=TEXT(G11,"[=0][s]General;""fb75""")"##, "-fb75"),
        ];
        for (idx, (formula, expected)) in cases.iter().enumerate() {
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", idx as u32, 0, formula),
                CellValue::Text((*expected).to_string()),
                "P75-T01/T02 {formula}"
            );
        }
        for (idx, formula) in [
            r##"=TEXT(G5,"[<=0]eGeneral;General")"##,
            r##"=TEXT(G5,"[<>0]eGeneral;General")"##,
            r##"=TEXT(G5,"[<0]eGeneral;General")"##,
        ]
        .iter()
        .enumerate()
        {
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", idx as u32, 1, formula),
                CellValue::Error(ExcelError::Value),
                "P75-T01 err {formula}"
            );
        }
    }

    // P75-T03..T05: fixed-den ??# deficit space, ?. 0/8 reject, #"",?/8 valid
    {
        let mut wb = Workbook::new();
        let cases = [
            (r##"=TEXT(0,"0/16""p""??#")"##, "0/1p  0"),
            (r##"=TEXT(1,"0/16""p""??#")"##, "1/1p  0"),
            (r##"=TEXT(0.625,"0/16""p""??#")"##, "5/1p  0"),
            (r##"=TEXT(0,"#/16""p""??#")"##, "0/1p  0"),
            (r##"=TEXT(0.625,"#/16""p""??#")"##, "5/1p  0"),
            (r##"=TEXT(0.625,"?/16""p""??#")"##, "5/1 p0 0"),
            (r##"=TEXT(0.375,"#"""",?/8")"##, " 3/8"),
            (r##"=TEXT(12.375,"#"""",?/8")"##, "12,3/8"),
            (r##"=TEXT(0,"#"""",?/8")"##, "0    "),
            (r##"=TEXT(-3.25,"#"""",?/8")"##, "-3,2/8"),
            (r##"=TEXT(2.875,"#"""",?/8")"##, "2,7/8"),
            (r#"=TEXT(0,"?. 0/8")"#, "00. 0/8"),
            (r#"=TEXT(0,"?. ?/16")"#, "0       "),
        ];
        for (idx, (formula, expected)) in cases.iter().enumerate() {
            assert_eq!(
                eval_cell(&mut wb, "Sheet1", idx as u32, 0, formula),
                CellValue::Text((*expected).to_string()),
                "P75-T03/T05 {formula}"
            );
        }
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 20, 0, r#"=TEXT(0.375,"?. 0/8")"#),
            CellValue::Error(ExcelError::Value),
            "P75-T04 ?. 0/8"
        );
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", 21, 0, r#"=TEXT(0.625,"?. ?/16")"#),
            CellValue::Error(ExcelError::Value),
            "P75-T04 ?. ?/16"
        );
    }

    // P75-T06: 3 fresh BMP Unicode width samples
    #[cfg(windows)]
    for (label, text, exp_w) in [
        (
            "u_2044_204b",
            "\u{2044}\u{2045}\u{2046}\u{2047}\u{2048}\u{2049}\u{204A}\u{204B}",
            11.0,
        ),
        (
            "u_31b8_31bf",
            "\u{31B8}\u{31B9}\u{31BA}\u{31BB}\u{31BC}\u{31BD}\u{31BE}\u{31BF}",
            8.0,
        ),
        ("mix_arr_ding_math", "\u{2192}\u{2713}\u{2983}\u{2B50}", 8.0),
    ] {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"\"{text}\"0"}}"#)).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        let got = eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#);
        assert_eq!(got, CellValue::Number(exp_w), "P75-T06 {label}");
    }

    // Regression guards for Pass 66 (`p65_miscsymarr_12sp`) & Pass 74 (`1904 [>0]eGeneral;[<=0]eGeneral`).
    #[cfg(windows)]
    {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "6626.0",
            )),
            &mut wbw,
        );
        let patch = StylePatch::from_json(
            r#"{"num_format":"\"\u2b00\u2b01\u2b05      \u2b50\u2b55\u2b1b      \"0"}"#,
        )
        .unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        assert_eq!(
            eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#),
            CellValue::Number(24.0),
            "P66 regression p65_miscsymarr_12sp"
        );
    }
    {
        let mut wb04 = Workbook::new();
        wb04.set_date_1904(true);
        assert_eq!(
            eval_cell(
                &mut wb04,
                "Sheet1",
                0,
                0,
                r#"=TEXT(0-POWER(0.5,1066.75)+0,"[>0]eGeneral;[<=0]eGeneral")"#
            ),
            CellValue::Text("-19040.5".to_string()),
            "P74 regression 1904 [>0]eGeneral;[<=0]eGeneral"
        );
    }
}

#[test]
fn pass76_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.add_sheet_direct("X-Y76").unwrap();
    wb.set_cell_input("X-Y76", 2, 0, "dash76").unwrap();
    wb.set_cell_input("Sheet1", 0, 6, "=0-POWER(0.5,1060.25)")
        .unwrap(); // G1 (G5)
    wb.set_cell_input("Sheet1", 1, 6, "=0-POWER(0.5,1022)")
        .unwrap(); // G2 (G7)
    wb.set_cell_input("Sheet1", 2, 6, "=0-POWER(0.5,1044.5)")
        .unwrap(); // G3 (G25)
    wb.set_cell_input("Sheet1", 3, 6, "=0-POWER(0.5,1021.5)")
        .unwrap(); // G4 (G26)
    wb.set_cell_input("Sheet1", 4, 6, "0.0").unwrap(); // G5 (0.0)

    // P76-T01: 3-/4-sec conditional formats, len-5 sec[2] TextOnly alias, and neg rounding-to-zero
    for (r, formula, expected) in [
        (
            0,
            r#"=TEXT(G2,"[=0]eGeneral;General;""end76""")"#,
            "-2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(G1,"[=0]eGeneral;""mid76"";""end76""")"#,
            "-mid76",
        ),
        (
            2,
            r#"=TEXT(G2,"[=0]eGeneral;""mid76"";""end76""")"#,
            "-mid76",
        ),
        (3, r#"=TEXT(G2,"[<=0]0.0;General;""end76""")"#, "end76"),
        (4, r#"=TEXT(G5,"[<0]eGeneral;General;""end76""")"#, "0"),
        (
            5,
            r#"=TEXT(G5,"[<0]eGeneral;""mid76"";""end76""")"#,
            "mid76",
        ),
        (
            6,
            r#"=TEXT(G1,"[<0][h]General;General;""end76""")"#,
            "end76",
        ),
        (
            7,
            r#"=TEXT(G1,"""pos76"";[=0]eGeneral;""end76""")"#,
            "-end76",
        ),
        (8, r#"=TEXT(G2,"General;[=0]eGeneral;0.0")"#, "2.2251E-308"),
        (
            9,
            r#"=TEXT(G1,"""pos76"";[<0][h]General;""end76""")"#,
            "end76",
        ),
        (10, r#"=TEXT(G1,"""pos76"";[<>0]0.0;""end76""")"#, "end76"),
        (11, r#"=TEXT(G1,"[>0]General;[=0]""b76"";General")"#, "b76"),
        (
            12,
            r#"=TEXT(G2,"[>0][h]General;[=0][m]General;0.0")"#,
            "02.2251E-308",
        ),
        (13, r#"=TEXT(G2,"[<=0]0.0;General")"#, "2.2251E-308"),
        (14, r#"=TEXT(G4,"[<=0]0.0;General")"#, "3.1467E-308"),
        (15, r#"=TEXT(G3,"[>0]eGeneral;General;""z76""")"#, "z76"),
        (16, r#"=TEXT(G3,"""p76"";[=0]General;""z76""")"#, "-z76"),
        (17, r#"=TEXT(G3,"""p76"";[<>0][s]General;""z76""")"#, "z76"),
        (
            18,
            r#"=TEXT(G1,"[>0]0.0;[=0]eGeneral;""end76"";@")"#,
            "-end76",
        ),
        (19, r#"=TEXT(G1,"0.0;[=0]General;""end76"";@")"#, "-end76"),
        (20, r#"=TEXT(G1,"General;[>=0]""c1hit"";0.0")"#, "c1hit"),
        (21, r#"=TEXT(G1,"[=0][s]General;[<>0]0.0;General")"#, "00"),
        (22, r#"=TEXT(G1,"[=0][s]General;[<=0]0.0;General")"#, "00"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(expected.to_string()),
            "P76-T01 row {r} {formula}"
        );
    }

    // P76-T02: Fixed-den tail placeholder deficit state machine (20/20 Excel 16 truth table)
    for (r, formula, expected) in [
        (0, r##"=TEXT(0,"0/32""r""#?#")"##, "0/3r0000"),
        (1, r#####"=TEXT(0,"0/100""r""####")"#####, "0/1r0000"),
        (2, r#####"=TEXT(0,"0/32""r""###")"#####, "0/3r000"),
        (3, r##"=TEXT(0,"0/100""r""0??0")"##, "0/1r00 00"),
        (4, r##"=TEXT(0,"#/100""r""0??0")"##, "0/1r00 00"),
        (5, r##"=TEXT(0,"0/100""r""0??")"##, "0/1r00 "),
        (6, r##"=TEXT(0,"0/100""r""??0")"##, "0/1r  0"),
        (7, r##"=TEXT(0,"0/100""r""0?0")"##, "0/1r0000"),
        (8, r##"=TEXT(0,"0/16""p""??#")"##, "0/1p  0"),
        (9, r##"=TEXT(0.3125,"?/16""p""??#")"##, "5/16p  0"),
        (10, r##"=TEXT(0.5,"?/16""p""??#")"##, "1/1 p0 0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(expected.to_string()),
            "P76-T02 row {r} {formula}"
        );
    }

    // P76-T03: Dot-space padding & `0?.` reject + cell-display hash fill
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, r#"=TEXT(0,"?. #/16")"#),
        CellValue::Text("0      ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 2, r#"=TEXT(1,"?. #/32")"#),
        CellValue::Text("1      ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 2, r#"=TEXT(0.25,"0?. 0/8")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, r#"=TEXT(0,"0?. 0/8")"#),
        CellValue::Text("000. 0/8".to_string())
    );
    {
        let mut wbc = Workbook::new();
        wbc.set_cell_input("Sheet1", 0, 0, "0.25").unwrap();
        wbc.sheet_mut("Sheet1")
            .unwrap()
            .set_col_width(0, Some((18 * 7 + 5) as f64))
            .unwrap();
        let mut hc = CommandHistory::new();
        let patch = StylePatch::from_json(r#"{"num_format":"?. 0/16"}"#).unwrap();
        let _ = hc.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbc,
        );
        assert_eq!(
            wbc.get_cell_display("Sheet1", 0, 0).unwrap(),
            "#".repeat(18),
            "P76-T03 cf76_0034 hash fill"
        );
    }

    // P76-T04: Empty quoted literal `#""` comma collapse & literal-numerator fixed-den
    for (r, formula, expected) in [
        (0, r##"=TEXT(0,"#"""",#"""",0/8")"##, ",0/8"),
        (1, r##"=TEXT(0,"#"""",1/16")"##, "0"),
        (2, r##"=TEXT(0.25,"#"""",1/16")"##, ",1/16"),
        (3, r##"=TEXT(12.25,"#"""",1/16")"##, "12,1/16"),
        (4, r##"=TEXT(-3.5,"#"""",1/16")"##, "-3,1/16"),
        (5, r##"=TEXT(-0.375,"#"""",1/16")"##, "-,1/16"),
        (6, r##"=TEXT(0.25,"#"""",3/8")"##, ",3/8"),
        (7, r##"=TEXT(0.25,"#"""",#"""",1/16")"##, ",,1/16"),
        (8, r##"=TEXT(0,"#"""",#"""",1/16")"##, ",0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(expected.to_string()),
            "P76-T04 row {r} {formula}"
        );
    }

    // P76-T05: INDIRECT rejects unquoted sheet names with `-` / formula delimiters
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 4, r#"=INDIRECT("X-Y76!A3")"#),
        CellValue::Error(ExcelError::Ref)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 4, r#"=INDIRECT("'X-Y76'!A3")"#),
        CellValue::Text("dash76".to_string())
    );

    // P76-T06: General `last_non_math_fallback`, `0x2057`, and `0x30A0` (no `0x2B50` overfit)
    #[cfg(windows)]
    for (label, text, exp_w) in [
        (
            "u76_2057_205e",
            "\u{2057}\u{2058}\u{2059}\u{205A}\u{205B}\u{205C}\u{205D}\u{205E}",
            11.0,
        ),
        (
            "u76_30a0_30a7",
            "\u{30A0}\u{30A1}\u{30A2}\u{30A3}\u{30A4}\u{30A5}\u{30A6}\u{30A7}",
            20.0,
        ),
        ("mix76_2b55", "\u{2192}\u{2713}\u{2983}\u{2B55}", 8.0),
        ("mix76_2705", "\u{2192}\u{2713}\u{2983}\u{2705}", 8.0),
        ("mix76_reord", "\u{2713}\u{2192}\u{2983}\u{2B50}", 9.0),
    ] {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch = StylePatch::from_json(&format!(r#"{{"num_format":"\"{text}\"0"}}"#)).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        assert_eq!(
            eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#),
            CellValue::Number(exp_w),
            "P76-T06 {label}"
        );
    }
}

#[test]
fn pass77_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 6, "=0-POWER(0.5,1022)")
        .unwrap(); // G1
    wb.set_cell_input("Sheet1", 1, 6, "-0.004").unwrap(); // G2
    wb.set_cell_input("Sheet1", 2, 6, "-0.049").unwrap(); // G3

    // P77-T01: Escaped len-5 sec[2] literal, [>0]/[>=0] + [<=0]0.00, [>0]0.0;[=0]eGeneral;0.0
    for (r, formula, expected) in [
        (
            0,
            r#"=TEXT(G1,"[=0]eGeneral;General;""a""""bcd""")"#,
            "-2.2251E-308",
        ),
        (1, r#"=TEXT(0,"[<0]eGeneral;General;""a""""bcd""")"#, "0"),
        (2, r#"=TEXT(G1,"[>0]0.0;[=0]eGeneral;0.0")"#, "0.0"),
        (3, r#"=TEXT(G2,"[>0]0.0;[=0]eGeneral;0.00")"#, "0.0"),
        (4, r#"=TEXT(G1,"[>0]0.0;[<=0]0.00;""z77""")"#, "0.0"),
        (5, r#"=TEXT(G1,"[>=0]0.0;[<=0]0.00;""z77""")"#, "0.0"),
        (
            6,
            r#"=TEXT(G3,"[>-0.01]eGeneral;[<=0]0.0;""z77""")"#,
            "190034.1",
        ),
        (7, r#"=TEXT(G3,"[<=0]0.0;[<=0]0.00;""z77""")"#, "z77"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(expected.to_string()),
            "P77-T01 row {r} {formula}"
        );
    }

    // P77-T02: Fixed-den tail machine (deficit only when has_any_question + # #/100 tail pad)
    for (r, formula, expected) in [
        (0, r##"=TEXT(0,"0/1000""r""0?0?")"##, "0/1r00000"),
        (1, r##"=TEXT(0,"0/1000""r""#?#")"##, "0/1r0000"),
        (2, r##"=TEXT(0,"0/10000""r""0#?#0")"##, "0/1r000000"),
        (3, r##"=TEXT(0,"0/10000""r""0??0")"##, "0/1r00 00"),
        (4, r##"=TEXT(0,"?/100""r""0?0?")"##, "0/1  r0000"),
        (5, r##"=TEXT(0,"?/100""r""#?#")"##, "0/1  r00"),
        (6, r##"=TEXT(0,"?/100""r""0??0")"##, "0/1  r00000"),
        (7, r##"=TEXT(0,"# ?/1000""r""#0??#")"##, "0             "),
        (8, r##"=TEXT(0,"# #/100""r""0?0?")"##, "0    "),
        (9, r##"=TEXT(0,"# #/100""r""?#?#")"##, "0      "),
        (10, r##"=TEXT(0,"# #/100""r""??#0")"##, "0     "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(expected.to_string()),
            "P77-T02 row {r} {formula}"
        );
    }

    // P77-T03: `0#.` and `##.` dot-space fraction reject
    for (r, formula) in [
        (0, r#"=TEXT(0,"0#. ?/8")"#),
        (1, r#"=TEXT(0,"0#. 0/16")"#),
        (2, r##"=TEXT(0,"0#. #/8")"##),
        (3, r###"=TEXT(0,"##. ?/8")"###),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Error(ExcelError::Value),
            "P77-T03 row {r} {formula}"
        );
    }

    // P77-T04: Quoted literal + space/multiple commas before fixed numerator & `?"""",#"""",1/8`
    for (r, formula, expected) in [
        (0, r##"=TEXT(0,"?"""" ,3/16")"##, "0      "),
        (1, r##"=TEXT(0.25,"?"""" ,3/16")"##, "  ,3/16"),
        (2, r##"=TEXT(0.25,"#"""",,2/16")"##, ",2/16"),
        (3, r##"=TEXT(0.25,"#""x"",,2/16")"##, "x,2/16"),
        (4, r##"=TEXT(0.25,"#"""",,,2/16")"##, ",2/16"),
        (5, r##"=TEXT(0,"?"""",#"""",1/8")"##, " ,0"),
        (6, r##"=TEXT(1,"?"""",#"""",1/8")"##, " ,1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(expected.to_string()),
            "P77-T04 row {r} {formula}"
        );
    }

    // P77-T05: `0x3098` `esc == 0` -> 8px (`mix77_51_3098_309f_30a0_30af` = 9.0)
    #[cfg(windows)]
    {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch =
            StylePatch::from_json(r#"{"num_format":"\"\u3098\u309F\u30A0\u30AF\"0"}"#).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        assert_eq!(
            eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#),
            CellValue::Number(9.0),
            "P77-T05 mix77_51_3098_309f_30a0_30af"
        );
    }
}

#[test]
fn pass78_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 6, "=POWER(0.5,1022)")
        .unwrap(); // G1 = +2^-1022 (+MIN_POSITIVE)
    wb.set_cell_input("Sheet1", 1, 6, "=0-POWER(0.5,1022)")
        .unwrap(); // G2 = -2^-1022 (-MIN_POSITIVE)

    // P78-T01a: Exact Excel 16 compiled 12-byte sec[2] alias rule
    // (`2 + 2 * utf16_len` per quoted segment, `3 * utf16_len` per `\x`/`_x`/bare literal).
    for (r, formula, expected) in [
        (
            0,
            r#"=TEXT(G1,"[=0]eGeneral;General;""ab""\c""de""")"#,
            "abcde",
        ),
        (
            1,
            r#"=TEXT(G2,"[=0]eGeneral;General;""ab""\c""de"";@")"#,
            "2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(G1,"[=0]eGeneral;General;\a\b\c\d")"#,
            "2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(G1,"[=0]eGeneral;General;""""\a\b""c""")"#,
            "2.2251E-308",
        ),
        (
            4,
            r#"=TEXT(G1,"[=0]eGeneral;General;""a😀😀""")"#,
            "2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(G1,"[=0]eGeneral;General;\😀\a\b")"#,
            "2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(G1,"[=0]eGeneral;General;""a""""b""\c""d""")"#,
            "abcd",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(expected.to_string()),
            "P78-T01a row {r} {formula}"
        );
    }

    // P78-T01b..f: Exact 2-pass conditional selection (re-run from index 0 with `n.abs()` when
    // negative normal float rounds to zero on Pass 1).
    for (r, formula, expected) in [
        (0, r#"=TEXT(-0.004,"eGeneral;[<=0]0.0;0.00")"#, "190046.1"),
        (1, r#"=TEXT(G2,"[>0]0.0;[>=0][m]General;0.00")"#, "0.0"),
        (2, r#"=TEXT(-0.004,"[>0]0.0;[>=0][m]General;0.00")"#, "0.0"),
        (3, r#"=TEXT(-0.004,"[>0]0.0;[>=0][s]General;0.00")"#, "0.0"),
        (
            4,
            r#"=TEXT(G2,"[>0]eGeneral;[=0][h]General;0.0")"#,
            "19000.5",
        ),
        (5, r#"=TEXT(G2,"[>0]eGeneral;[=0]eGeneral;0.0")"#, "19000.5"),
        (6, r#"=TEXT(G2,"[>0]eGeneral;[<>0]0.0;""z78""")"#, "19000.5"),
        (7, r#"=TEXT(G2,"[>0.01]0.0;[<=0]0.0;""z78""")"#, "z78"),
        (8, r#"=TEXT(G2,"[>0.01]eGeneral;[<=0]0.0;""z78""")"#, "z78"),
        (
            9,
            r#"=TEXT(-0.005,"[>=-0.02]0.00;[<=0]0.0;""z78""")"#,
            "-0.01",
        ),
        (10, r#"=TEXT(-0.04,"[<=0.01]0.0;[<=0]0.0;""z78""")"#, "z78"),
        (11, r#"=TEXT(G2,"[>0]0;[>=0]General;0.0")"#, "0"),
        (12, r#"=TEXT(G2,"[>0]0;[<>0]0.0;""z78""")"#, "0"),
        (
            13,
            r#"=TEXT(-0.0004,"[<=0]0.000;[>=0]0.000;""m78""")"#,
            "0.000",
        ),
        (14, r#"=TEXT(-0.004,"[>0]0.000;[=0]eGeneral;0.0")"#, "0.004"),
        (15, r#"=TEXT(-0.004,"[>0]0;[<0]0.0;""z78""")"#, "0.0"),
        (
            16,
            r#"=TEXT(-0.004,"[<-0.001]0.0;[<=0]0.00;""z78""")"#,
            "0.0",
        ),
        (17, r#"=TEXT(-0.004,"[=0]eGeneral;0.0;""a4b4""")"#, "0.0"),
        (18, r#"=TEXT(-0.004,"[>=0]0.00;0.0;""a4b4""")"#, "0.0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(expected.to_string()),
            "P78-T01b..f row {r} {formula}"
        );
    }

    // P78-T03: Dot-space fraction prefixes (`0?0.`, `?0#.`, `#?#.`, `?##.`)
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 2, r#"=TEXT(0.25,"0?0. 0/8")"#),
        CellValue::Text("0 02. 0/8".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 2, r###"=TEXT(0,"0?0. #/8")"###),
        CellValue::Text("0 0".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 2, r###"=TEXT(0,"0?0. #/16")"###),
        CellValue::Text("0 0".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 3, 2, r#"=TEXT(0,"0?0. ?/8")"#),
        CellValue::Text("0 0      ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 4, 2, r###"=TEXT(1.25,"?0#. 0/8")"###),
        CellValue::Text(" 012. 0/8".to_string())
    );
    for (r, formula) in [
        (5, r###"=TEXT(0,"?0#. ?/8")"###),
        (6, r###"=TEXT(0,"#?#. 0/8")"###),
        (7, r###"=TEXT(0,"?##. ?/8")"###),
        (8, r###"=TEXT(0,"0?#. #/8")"###),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Error(ExcelError::Value),
            "P78-T03 reject row {r} {formula}"
        );
    }

    // P78-T04: Non-space literals, tabs, and multi-comma before fixed numerator
    for (r, formula, expected) in [
        (0, "=TEXT(0,\"0\"\"a\"\"\t,2/16\")", "0"),
        (1, "=TEXT(0.25,\"0\"\"a\"\"\t,2/16\")", "0a\t,2/16"),
        (2, r###"=TEXT(0,"#""a""x,2/16")"###, "0"),
        (3, r###"=TEXT(0.25,"#""a""x,2/16")"###, "ax,2/16"),
        (4, "=TEXT(0,\"0\"\"\"\"\t\t,2/16\")", "0"),
        (5, "=TEXT(0,\"?\"\"n\"\"\t ,5/16\")", "0        "),
        (6, r#"=TEXT(0,"0""p""q,r,2/8")"#, "0"),
        (7, r#"=TEXT(0.25,"0""p""q,r,2/8")"#, "0pq,r,2/8"),
        (8, r#"=TEXT(0.25,"0x,2/16")"#, "0x,2/16"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(expected.to_string()),
            "P78-T04 row {r} {formula}"
        );
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 9, 3, r#"=TEXT(0,"0,2/16")"#),
        CellValue::Error(ExcelError::Value),
        "P78-T04 bare comma must reject"
    );

    // P78-T05: `0x3097` unassigned Kana neighbor (`0x3097..=0x3098`) width parity -> 9.0
    #[cfg(windows)]
    {
        let mut wbw = Workbook::new();
        let mut h2 = CommandHistory::new();
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                "1.0",
            )),
            &mut wbw,
        );
        let patch =
            StylePatch::from_json(r#"{"num_format":"\"\u3097\u309F\u30A0\u30B0\"0"}"#).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: 0, col: 0 },
                CellCoord { row: 0, col: 0 },
                patch,
            )),
            &mut wbw,
        );
        assert_eq!(
            eval_cell(&mut wbw, "Sheet1", 0, 1, r#"=CELL("width",A1)"#),
            CellValue::Number(9.0),
            "P78-T05 u78_057_m309x_08"
        );
    }
}

#[test]
fn pass79_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 6, "=POWER(0.5,1022)")
        .unwrap(); // G1 = +2^-1022
    wb.set_cell_input("Sheet1", 1, 6, "=0-POWER(0.5,1022)")
        .unwrap(); // G2 = -2^-1022

    // P79-T01a: `FillRepeat` (`*x`) counts as 3 bytes per UTF-16 code unit in 12B alias rule
    for (r, formula, expected) in [
        (
            0,
            r#"=TEXT(G1,"[=0]eGeneral;General;*x\j\k\l")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(G2,"[=0]eGeneral;General;*x\j\k\l")"#,
            "-2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(G2,"[=0]eGeneral;General;*j*k*l*m")"#,
            "-2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(G2,"[=0]eGeneral;General;*x\j\k\l;@")"#,
            "-2.2251E-308",
        ),
        // P79-T01b: 13B pure-elapsed `[=0][h]General;General;<quoted len>=2>` keeps `-` on sec[1]
        (
            4,
            r#"=TEXT(G2,"[=0][h]General;General;""jklm"" ")"#,
            "-2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(G2,"[=0][h]General;General;""ab""\c""d""")"#,
            "-2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(G2,"[=0][h]General;General;""a""""bc""d")"#,
            "2.2251E-308",
        ),
        (
            7,
            r#"=TEXT(G2,"[=0]eGeneral;General;""jklm"" ")"#,
            "2.2251E-308",
        ),
        (8, r#"=TEXT(-5,"[=0][h]General;General;""jklm"" ")"#, "-5"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(expected.to_string()),
            "P79-T01 row {r} {formula}"
        );
    }

    // P79-T02: Dot-space fraction emits unpadded `num.to_string()` & suppresses pad on `0?#. #/n`
    for (r, formula, expected) in [
        (0, r#"=TEXT(0,"000. 00/16")"#, "0000. 00/16"),
        (1, r#"=TEXT(1.25,"000. 00/16")"#, "0014. 00/16"),
        (2, r#"=TEXT(0.625,"000. 00/16")"#, "00010. 00/16"),
        (3, r#"=TEXT(1.25,"000. ??/16")"#, "0014.   /16"),
        (4, r#"=TEXT(0.625,"000. ??/16")"#, "00010.   /16"),
        (5, r###"=TEXT(1,"0?#. #/8")"###, "0 1"),
        (6, r###"=TEXT(1,"0?#. ##/16")"###, "0 1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(expected.to_string()),
            "P79-T02 row {r} {formula}"
        );
    }

    // P79-T03: `section_rounds_to_zero` scales `%`, trailing `,`, and evaluates `/`; 2-sec `[<-x]`
    for (r, formula, expected) in [
        (0, r#"=TEXT(-0.005,"[<=0]0.0%;""p79"";""z79""")"#, "-0.5%"),
        (1, r#"=TEXT(-0.004,"[>0]0.0%;[<=0]0.0%;""z79""")"#, "-0.4%"),
        (2, r#"=TEXT(-400,"[<=0]0,;""p79"";""z79""")"#, "z79"),
        (3, r#"=TEXT(-400,"[>0]0.0;[<=0]0,;""z79""")"#, "400.0"),
        (4, r#"=TEXT(G2,"[<=0]0/8;""p79"";""z79""")"#, "z79"),
        (5, r#"=TEXT(-0.004,"[>0]0.0;[<=0]0/8;""z79""")"#, "0.0"),
        (6, r#"=TEXT(-0.005,"[<-0.005]0.0;0.00")"#, "0.01"),
        (7, r#"=TEXT(-0.005,"[<=-0.01]0.0;0.00")"#, "0.01"),
        (8, r#"=TEXT(-0.005,"[=-0.01]0.0;0.00")"#, "-0.01"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(expected.to_string()),
            "P79-T03 row {r} {formula}"
        );
    }

    // P79-T04: Quoted digit improper fraction, suppressed leading comma, `FillRepeat` at val=0
    for (r, formula, expected) in [
        (0, r#"=TEXT(0,"0""x"",""2""/8")"#, "0x,2/8"),
        (1, r#"=TEXT(1.25,"0""x"",""2""/8")"#, "10x,2/8"),
        (2, r#"=TEXT(0.25,"0,x,2/16")"#, "0x,2/16"),
        (3, r#"=TEXT(1.25,"0,""x"",2/16")"#, "1x,2/16"),
        (4, r#"=TEXT(0.25,"0,""2""/16")"#, "42/16"),
        (5, r#"=TEXT(0.25,"0,""x"",""2""/16")"#, "4x,2/16"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(expected.to_string()),
            "P79-T04 row {r} {formula}"
        );
    }
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(4, Some((20 * 7 + 5) as f64))
        .unwrap();
    let mut h2 = CommandHistory::new();
    let _ = h2.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 0, col: 4 },
            "0.0",
        )),
        &mut wb,
    );
    let patch = StylePatch::from_json(r#"{"num_format":"0*p,2/16"}"#).unwrap();
    let _ = h2.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord { row: 0, col: 4 },
            CellCoord { row: 0, col: 4 },
            patch,
        )),
        &mut wb,
    );
    assert_eq!(
        wb.get_cell_display("Sheet1", 0, 4).unwrap(),
        "0pppppppppppppppp",
        "P79-T04c cf79_0142"
    );
}

#[test]
fn pass80_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    wb.set_cell_input("Sheet1", 0, 6, "=POWER(0.5,1022)")
        .unwrap(); // G1 = +2^-1022
    wb.set_cell_input("Sheet1", 1, 6, "=0-POWER(0.5,1022)")
        .unwrap(); // G2 = -2^-1022

    // P80-T01a: `*` / `_` consume a single UTF-16 code unit (leaving low surrogate literal)
    let lo_surr = hms_excel_core::formula::excel_formula_xll_calc::excel_utf16_to_str(&[0xDE00]);
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            0,
            0,
            r#"=TEXT(G1,"[=0]eGeneral;General;*😀""p""")"#
        ),
        CellValue::Text(format!("{lo_surr}p"))
    );
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            1,
            0,
            r#"=TEXT(G1,"[=0]eGeneral;General;*😀""pqr""")"#
        ),
        CellValue::Text(format!("{lo_surr}pqr"))
    );

    // P80-T01b: ALL 13B pure-literal sec[2] keep `-` under `[=0][h|m|s]General;General;<13B>`
    for (r, formula, expected) in [
        (
            2,
            r#"=TEXT(G2,"[=0][h]General;General;""p""\q\r\s")"#,
            "-2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(G2,"[=0][h]General;General;"""" ""pqr""")"#,
            "-2.2251E-308",
        ),
        (
            4,
            r#"=TEXT(G2,"[=0][h]General;General;\p""qrst""")"#,
            "-2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(G2,"[=0][h]General;General;*p""qrst""")"#,
            "-2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(G2,"[=0][m]General;""neg80"";""p""\q\r\s")"#,
            "-neg80",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(expected.to_string()),
            "P80-T01b row {r} {formula}"
        );
    }

    // P80-T02: Exact `sep_has_dot` run/consume numerator template rule (`91/91` live Excel 16)
    for (r, formula, expected) in [
        (0, r#"=TEXT(0,"000. 0?0/16")"#, "0000. 000/16"),
        (1, r#"=TEXT(0,"000. 0??/16")"#, "0000. 00 /16"),
        (2, r###"=TEXT(0,"000. 0?#/16")"###, "0000. 00/16"),
        (3, r###"=TEXT(0,"000. 0#0/16")"###, "0000. 000/16"),
        (4, r###"=TEXT(0,"000. 00#/16")"###, "0000. 000/16"),
        (5, r###"=TEXT(0,"000. #?0/16")"###, "0000. 00/16"),
        (6, r###"=TEXT(0.0625,"000. #??/16")"###, "0001. 0 /16"),
        (7, r###"=TEXT(0,"000. ??#/16")"###, "000         "),
        (8, r###"=TEXT(0,"000. ?#?/16")"###, "000         "),
        (
            9,
            r###"=TEXT(0.0625,"000. 000#??/16")"###,
            "0001. 000000/16",
        ),
        (
            10,
            r###"=TEXT(0.0625,"000. ???0??/16")"###,
            "0001.    000/16",
        ),
        (11, r###"=TEXT(0.0625,"000. ##00??/16")"###, "0001. 00  /16"),
        (12, r###"=TEXT(0.0625,"000. ###00#/16")"###, "0001. 000/16"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(expected.to_string()),
            "P80-T02 row {r} {formula}"
        );
    }

    // P80-T03a..e: Mixed fractions, `%`/`,` overflow, `0/8,`, huge negative improper, `0/65535`
    for (r, formula, expected) in [
        (0, r#"=TEXT(G2,"[<=0]0 ?/16%;""p80"";""z80""")"#, "-0     %"),
        (
            1,
            r#"=TEXT(-0.0001,"[<=0]0 0/16%;""p80"";""z80""")"#,
            "-0 0/16%",
        ),
        (
            2,
            r###"=TEXT(-0.0001,"[<=0]0 #/16%;""p80"";""z80""")"###,
            "-0%",
        ),
        (3, r#"=TEXT(-1E+306,"[<=0]0/8%;""p80"";""z80""")"#, "z80"),
        (4, r#"=TEXT(-1E+306,"[<=0]0/32768;""p80"";""z80""")"#, "z80"),
        (5, r#"=TEXT(-1E+306,"[<=0]0/8,;""p80"";""z80""")"#, "z80"),
        (6, r#"=TEXT(-0.05,"[<=0]0/65535;""p80"";""z80""")"#, "z80"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(expected.to_string()),
            "P80-T03 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (7, r#"=TEXT(-1E+306,"[<=0]0.0%%;""p80"";""z80""")"#),
        (8, r#"=TEXT(-1E+308,"[<=0]0.0%;""p80"";""z80""")"#),
        (9, r#"=TEXT(-0.05,"[<=0]0/8,;""p80"";""z80""")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Error(ExcelError::Value),
            "P80-T03 err row {r} {formula}"
        );
    }

    // P80-T04a/b: `FillRepeat` in `sep_w` == 0 and literal-before-`FillRepeat` cell `#`-fill
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 3, r#"=TEXT(0,"?*p,2/16")"#),
        CellValue::Text("0     ".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 3, r#"=TEXT(0,"0*p,2/??")"#),
        CellValue::Text("0     ".to_string())
    );
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(5, Some((20 * 7 + 5) as f64))
        .unwrap();
    let mut h2 = CommandHistory::new();
    for (r, fmt, exp) in [
        (0u32, r#"?*p,2/16"#, "0pppppppppppppp     "),
        (1u32, r#"0"a"*p,2/16"#, "####################"),
        (2u32, r#"0,x*p,2/16"#, "####################"),
        (3u32, r#"0""*p,2/16"#, "0pppppppppppppppp"),
    ] {
        let _ = h2.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: r, col: 5 },
                "0.0",
            )),
            &mut wb,
        );
        let patch =
            StylePatch::from_json(&serde_json::json!({"num_format": fmt}).to_string()).unwrap();
        let _ = h2.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: r, col: 5 },
                CellCoord { row: r, col: 5 },
                patch,
            )),
            &mut wb,
        );
        assert_eq!(
            wb.get_cell_display("Sheet1", r, 5).unwrap(),
            exp,
            "P80-T04 Sub-C row {r} {fmt}"
        );
    }
}

#[test]
fn pass81_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::formula::excel_formula_xll_calc::{excel_str_to_utf16, excel_utf16_to_str};
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut h = CommandHistory::new();

    // P81-T01a: `*<non-BMP>` repeats high surrogate (0xD83D px=13, 0xD840 overflows at w>=12).
    let d83d = 0xD83Du16;
    let de80 = 0xDE80u16;
    let dc48 = 0xDC48u16;
    for (col, w) in [(0u16, 16usize), (1u16, 20usize)] {
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_col_width(col, Some((w * 7 + 5) as f64))
            .unwrap();
    }
    let cases_t01a: Vec<(u32, u16, &str, Vec<u16>)> = vec![
        (0, 0, "*\u{1f680}0", {
            let mut u = vec![d83d; 7];
            u.push(de80);
            u.push(b'0' as u16);
            u
        }),
        (0, 1, "*\u{1f680}0", {
            let mut u = vec![d83d; 9];
            u.push(de80);
            u.push(b'0' as u16);
            u
        }),
        (1, 0, "_\u{20048}0", vec![b' ' as u16, dc48, b'0' as u16]),
        (1, 1, "_\u{20048}0", vec![b' ' as u16, dc48, b'0' as u16]),
        (2, 0, "*\u{20048}0", vec![b'#' as u16; 16]),
        (2, 1, "*\u{20048}0", vec![b'#' as u16; 20]),
        (3, 0, "0*\u{1f680}\"x\"", {
            let mut u = vec![b'0' as u16];
            u.extend(std::iter::repeat_n(d83d, 6));
            u.push(de80);
            u.push(b'x' as u16);
            u
        }),
        (3, 1, "0*\u{1f680}\"x\"", {
            let mut u = vec![b'0' as u16];
            u.extend(std::iter::repeat_n(d83d, 9));
            u.push(de80);
            u.push(b'x' as u16);
            u
        }),
        (4, 0, "*\u{1f680}_\u{20048}0", {
            let mut u = vec![d83d; 6];
            u.extend([de80, b' ' as u16, dc48, b'0' as u16]);
            u
        }),
        (4, 1, "*\u{1f680}_\u{20048}0", {
            let mut u = vec![d83d; 8];
            u.extend([de80, b' ' as u16, dc48, b'0' as u16]);
            u
        }),
        (5, 0, "\\\u{1f680}*\u{20048}0", vec![b'#' as u16; 16]),
        (5, 1, "\\\u{1f680}*\u{20048}0", vec![b'#' as u16; 20]),
    ];
    for (r, c, fmt, exp_u16) in cases_t01a {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: r, col: c },
                "0.0",
            )),
            &mut wb,
        );
        let patch =
            StylePatch::from_json(&serde_json::json!({"num_format": fmt}).to_string()).unwrap();
        let _ = h.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: r, col: c },
                CellCoord { row: r, col: c },
                patch,
            )),
            &mut wb,
        );
        let got = wb.get_cell_display("Sheet1", r, c).unwrap();
        assert_eq!(
            excel_str_to_utf16(&got),
            exp_u16,
            "P81-T01a row {r} col {c} {fmt}"
        );
    }

    // P81-T01b: `[=0][h|m|s]General;General;<13B pure-lit>` aliases to `sec[1]` at ±2^-1022.
    let _ = eval_cell(&mut wb, "Sheet1", 10, 0, "=POWER(0.5,1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 10, 1, "=0-POWER(0.5,1022)");
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A11,"[=0][h]General;General;*🚀""a""\b")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(A11,"[=0][m]General;General;_𠁈""a""\b")"#,
            "2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(A11,"[=0][h]General;General;\🚀""a""\b")"#,
            "2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(A11,"[=0][s]General;General;*x""abcd""")"#,
            "2.2251E-308",
        ),
        (
            4,
            r#"=TEXT(B11,"[=0][h]General;General;*🚀""a""\b")"#,
            "-2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(B11,"[=0][m]General;General;_𠁈""a""\b")"#,
            "-2.2251E-308",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P81-T01b row {r} {formula}"
        );
    }

    // P81-T01c: Auto-negative '-' placed BEFORE SkipWidth (`_A0`, `_🚀0`, `_𠁈0`).
    for (r, formula, exp_u16) in [
        (
            0u32,
            r#"=TEXT(-5,"_A0")"#,
            "- 5".encode_utf16().collect::<Vec<u16>>(),
        ),
        (
            1,
            "=TEXT(-5,\"_\u{20048}0\")",
            vec![b'-' as u16, b' ' as u16, dc48, b'5' as u16],
        ),
        (
            2,
            "=TEXT(-5,\"_\u{1f680}0\")",
            vec![b'-' as u16, b' ' as u16, de80, b'5' as u16],
        ),
        (
            3,
            "=TEXT(-5,\"_\u{1f680}_\u{20048}0\")",
            vec![
                b'-' as u16,
                b' ' as u16,
                de80,
                b' ' as u16,
                dc48,
                b'5' as u16,
            ],
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(excel_utf16_to_str(&exp_u16)),
            "P81-T01c row {r} {formula}"
        );
    }

    // P81-T02a: Exact f64::MAX overflow flip predicate in `section_rounds_to_zero`.
    // Seed large magnitudes via cell values (inline `1E+308` literal is rejected by Excel 16).
    for (col, val_s) in [
        (2u16, "=-POWER(10,308)"),
        (3, "-1e306"),
        (4, "-1e307"),
        (5, "-1e56"),
        (6, "-1e304"),
        (7, "-1e10"),
        (8, "-1e20"),
    ] {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 10, col },
                val_s,
            )),
            &mut wb,
        );
    }
    for (r, formula) in [
        (0u32, r#"=TEXT(H11,"[<=0]0/32768;""p81"";""z81""")"#),
        (1, r#"=TEXT(I11,"[<=0]0/32769%;""p81"";""z81""")"#),
        (2, r#"=TEXT(I11,"[<=0]0/8,,;""p81"";""z81""")"#),
        (3, r#"=TEXT(D11,"[<=0]0/32769%;""p81"";""z81""")"#),
        (4, r#"=TEXT(D11,"[<=0]0/65535%;""p81"";""z81""")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Error(ExcelError::Value),
            "P81-T02a err row {r} {formula}"
        );
    }
    for (r, formula, exp) in [
        (5u32, r#"=TEXT(C11,"[<=0]0/8;""p81"";""z81""")"#, "z81"),
        (6, r#"=TEXT(C11,"[<=0]0/16;""p81"";""z81""")"#, "z81"),
        (7, r#"=TEXT(E11,"[<=0]0/32769%;""p81"";""z81""")"#, "z81"),
        (8, r#"=TEXT(F11,"[<=0]0/32769,;""p81"";""z81""")"#, "z81"),
        (9, r#"=TEXT(G11,"[<=0]0/32768;""p81"";""z81""")"#, "z81"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Text(exp.to_string()),
            "P81-T02a flip row {r} {formula}"
        );
    }

    // P81-T02b/c: Mixed fraction trailing comma overflow -> `-0...` & 255-char total reservation.
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(D11,"[<=0]0 ?/16,;""p81"";""z81""")"#,
            "-0     ",
        ),
        (1, r#"=TEXT(D11,"[<=0]0 0/16,;""p81"";""z81""")"#, "-0 0/16"),
        (2, r#"=TEXT(D11,"[<=0]0 #/16,;""p81"";""z81""")"#, "-0"),
        (3, r#"=TEXT(C11,"[<=0]0 ?/8,,;""p81"";""z81""")"#, "-0    "),
        (4, r#"=TEXT(F11,"[<=0]0 #/16,;""p81"";""z81""")"#, "-0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P81-T02b row {r} {formula}"
        );
    }
    for (r, formula) in [
        (5u32, r#"=TEXT(-0.004,"[<=0]0 #/16,;""p81"";""z81""")"#),
        (6, r#"=TEXT(-0.05,"[<=0]0 #/16,;""p81"";""z81""")"#),
        (7, r#"=TEXT(-1,"[<=0]0 #/8,,;""p81"";""z81""")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Error(ExcelError::Value),
            "P81-T02c err row {r} {formula}"
        );
    }
    // Exact 255 boundary: `0 #/16,` at `-1e-5` (1 + 249 + 5 = 255) succeeds!
    match eval_cell(
        &mut wb,
        "Sheet1",
        8,
        5,
        r#"=TEXT(-0.00001,"[<=0]0 #/16,;""p81"";""z81""")"#,
    ) {
        CellValue::Text(s) => assert_eq!(s.len(), 250, "P81-T02c exact 255 boundary"),
        other => panic!("expected Text len 250, got {other:?}"),
    }
}

#[test]
fn pass82_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16;
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut h = CommandHistory::new();

    // P82-T01: Auto-negative '-' placed BEFORE leading FillRepeat across BMP/non-BMP formats.
    for (col, w) in [(0u16, 6usize), (1, 8), (2, 10), (3, 11), (4, 20)] {
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_col_width(col, Some((w * 7 + 5) as f64))
            .unwrap();
    }
    let d83d = 0xD83Du16;
    let de80 = 0xDE80u16;
    let d840 = 0xD840u16;
    let dc48 = 0xDC48u16;
    let t01_cases: Vec<(u32, u16, &str, &str, Vec<u16>)> = vec![
        (0, 0, "-5.25", "*W0", "-WW5".encode_utf16().collect()),
        (1, 0, "-5.25", "*A0", "-AAA5".encode_utf16().collect()),
        (2, 0, "-5.25", "*中0", "-中中5".encode_utf16().collect()),
        (
            3,
            1,
            "-5.25",
            "*\u{1f680}0",
            vec![b'-' as u16, d83d, d83d, de80, b'5' as u16],
        ),
        (
            4,
            4,
            "-1.0",
            "*A0%",
            "-AAAAAAAAAAA100%".encode_utf16().collect(),
        ),
        (
            5,
            4,
            "-1.0",
            "*A0E+0",
            "-AAAAAAAAAAA1E+0".encode_utf16().collect(),
        ),
        (
            6,
            4,
            "-3.14",
            "*A0 ?/8",
            "-AAAAAAAAAAA3 1/8".encode_utf16().collect(),
        ),
        (
            7,
            4,
            "-3.14",
            "*A0/8",
            "-AAAAAAAAAAAA25/8".encode_utf16().collect(),
        ),
        // P82-T02: 0xD840 exact width budget (w=10 -> 6 repeats, w=11 -> 11 '#', -5.25 w=8 -> 8 '#')
        (8, 2, "0.0", "*\u{20048}0", {
            let mut u = vec![d840; 7];
            u.push(dc48);
            u.push(b'0' as u16);
            u
        }),
        (9, 3, "0.0", "*\u{20048}0", vec![b'#' as u16; 11]),
        (10, 2, "0.5", "*\u{20048}0", {
            let mut u = vec![d840; 7];
            u.push(dc48);
            u.push(b'1' as u16);
            u
        }),
        (11, 3, "0.5", "*\u{20048}0", vec![b'#' as u16; 11]),
        (12, 1, "-5.25", "*\u{20048}0", vec![b'#' as u16; 8]),
        (13, 0, "-5.25", "*\u{20048}0", vec![b'#' as u16; 6]),
    ];
    for (r, c, val_s, fmt, exp_u16) in t01_cases {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: r, col: c },
                val_s,
            )),
            &mut wb,
        );
        let patch =
            StylePatch::from_json(&serde_json::json!({"num_format": fmt}).to_string()).unwrap();
        let _ = h.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: r, col: c },
                CellCoord { row: r, col: c },
                patch,
            )),
            &mut wb,
        );
        let got = wb.get_cell_display("Sheet1", r, c).unwrap();
        assert_eq!(
            excel_str_to_utf16(&got),
            exp_u16,
            "P82-T01/T02 row {r} col {c} {fmt} val={val_s}"
        );
    }

    // P82-T03: Compiled bytecode length equality for DateTime+General sec[0] vs pure-lit sec[2].
    let _ = eval_cell(&mut wb, "Sheet1", 20, 0, "=POWER(0.5,1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 20, 1, "=0-POWER(0.5,1022)");
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A21,"[<0][h]General;General;*x""abcd""")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(1.5,"[<=0][m]General;General;*🚀""z""\y")"#,
            "1.5",
        ),
        (
            2,
            r#"=TEXT(A21,"[=0][h]:mmGeneral;General;""pqrst""")"#,
            "pqrst",
        ),
        (
            3,
            r#"=TEXT(A21,"[=0]h:mmGeneral;General;""pqrst""")"#,
            "pqrst",
        ),
        (
            4,
            r#"=TEXT(A21,"[=0]h:mmGeneral;General;""pqrstu""")"#,
            "2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(A21,"[=0]h:mm:ssGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(B21,"[=0]h:mmGeneral;General;""abcdef""")"#,
            "-2.2251E-308",
        ),
        (
            7,
            r#"=TEXT(A21,"[=0][h]:mm:ss.0General;General;""abcdefgh""\x")"#,
            "2.2251E-308",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 6, formula),
            CellValue::Text(exp.to_string()),
            "P82-T03 row {r} {formula}"
        );
    }

    // P82-T04: `[<0]` / default `sec[1]` improper fraction overflow resets to zero fraction.
    for (col, val_s) in [(2u16, "-1e55"), (3, "-1e56"), (4, "-1e306"), (5, "-1e307")] {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 20, col },
                val_s,
            )),
            &mut wb,
        );
    }
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(E21,"[>=0]0;[<0]0/8%;""z82""")"#, "0/8%"),
        (1, r#"=TEXT(E21,"[>=0]0;[<0]0/32768%;""z82""")"#, "0/32768%"),
        (2, r#"=TEXT(F21,"[>=0]0;[<0]0/32769%;""z82""")"#, "0/3%"),
        (3, r#"=TEXT(C21,"[>=0]0;[<0]0/8,;""z82""")"#, "0/8"),
        (4, r#"=TEXT(C21,"[>=0]0;[<0]0/32768,;""z82""")"#, "0/32768"),
        (5, r#"=TEXT(D21,"[>=0]0;[<0]0/32769,;""z82""")"#, "0/3"),
        (6, r#"=TEXT(D21,"[>=0]0;[<0]0/65535,;""z82""")"#, "0/6"),
        (7, r#"=TEXT(C21,"[>=0]""p"";0/8,")"#, "0/8"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 7, formula),
            CellValue::Text(exp.to_string()),
            "P82-T04 row {r} {formula}"
        );
    }
    assert_eq!(
        eval_cell(
            &mut wb,
            "Sheet1",
            8,
            7,
            r#"=TEXT(C21,"[>=0]0;[<0]0/32769,;""z82""")"#
        ),
        CellValue::Error(ExcelError::Value)
    );
}

#[test]
fn pass83_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16;
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut h = CommandHistory::new();

    // P83-T01: `.00`/`.000` == `+4`, `\x` == `+3`, `*🚀` == `+6`, standalone `b1`/`b2` == `+1`.
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "=POWER(0.5,1022)");
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,"[=0][h]:mm:ss.00General;General;""abcdefgh""\x")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(A1,"[=0][h]:mm:ss.000General;General;""abcdefgh""\x")"#,
            "2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(A1,"[=0][h]\yGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(A1,"[=0]\xhGeneral;General;""abcde""\b")"#,
            "2.2251E-308",
        ),
        (
            4,
            r#"=TEXT(A1,"[=0]*🚀hGeneral;General;""abcdefg""\b")"#,
            "abcdefgb",
        ),
        (
            5,
            r#"=TEXT(A1,"[=0]*🚀hGeneral;General;""abcdefgh""")"#,
            "2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(A1,"[=0]b1General;General;""abcde""")"#,
            "2.2251E-308",
        ),
        (
            7,
            r#"=TEXT(A1,"[=0]b2General;General;""abcde""")"#,
            "2.2251E-308",
        ),
        (
            8,
            r#"=TEXT(A1,"[=0]b1yyyyGeneral;General;""abcd""\b")"#,
            "2.2251E-308",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P83-T01 row {r} {formula}"
        );
    }

    // P83-T02: Plain improper fractions (`0/8`, `0/32768`, no `,`, no `%`) reset to `0/d` on overflow.
    let fmax = f64::MAX;
    for (col, val) in [
        (0u16, (fmax / 16.0) * 1.05),
        (1, -(fmax / 16.0) * 1.05),
        (2, (fmax / 65536.0) * 1.05),
        (3, -(fmax / 65536.0) * 1.05),
    ] {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: 15, col },
                format!("{val:.17e}"),
            )),
            &mut wb,
        );
    }
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A16,"0/8")"#, "0/8"),
        (1, r#"=TEXT(B16,"0/8")"#, "0/8"),
        (2, r#"=TEXT(B16,"[>=0]0;[<0]0/8;""z83""")"#, "0/8"),
        (3, r#"=TEXT(C16,"0/32768")"#, "0/32768"),
        (4, r#"=TEXT(D16,"0/32768")"#, "0/32768"),
        (5, r#"=TEXT(D16,"[>=0]0;[<0]0/32768;""z83""")"#, "0/32768"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P83-T02 row {r} {formula}"
        );
    }

    // P83-T03 & P83-T04: Narrow `*𠁈` (`count == 0` no +7px) & fractional column widths (`col_px - 5`).
    let d83d = 0xD83Du16;
    let de80 = 0xDE80u16;
    let d840 = 0xD840u16;
    let dc48 = 0xDC48u16;
    for (col, px) in [
        (4u16, 26.0f64), // w=3 (avail=21)
        (5, 40.0),       // w=5 (avail=35)
        (6, 68.0),       // w=9 (avail=63)
        (7, 58.0),       // w=7.5 -> actual 7.57 (avail=53)
        (8, 79.0),       // w=10.5 -> actual 10.57 (avail=74)
        (9, 72.0),       // w=9.5 -> actual 9.57 (avail=67)
    ] {
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_col_width(col, Some(px))
            .unwrap();
    }
    let sub_cases: Vec<(u32, u16, &str, &str, Vec<u16>)> = vec![
        (0, 4, "1.0", "*\u{20048}0", vec![dc48, b'1' as u16]),
        (
            1,
            4,
            "-1.0",
            "*\u{20048}0",
            vec![b'-' as u16, dc48, b'1' as u16],
        ),
        (
            2,
            5,
            "-123.0",
            "*\u{20048}0",
            vec![b'-' as u16, dc48, b'1' as u16, b'2' as u16, b'3' as u16],
        ),
        (
            3,
            6,
            "12345.0",
            "*\u{20048}0.00",
            vec![
                dc48,
                b'1' as u16,
                b'2' as u16,
                b'3' as u16,
                b'4' as u16,
                b'5' as u16,
                b'.' as u16,
                b'0' as u16,
                b'0' as u16,
            ],
        ),
        (4, 7, "2.0", "*\u{20048}0", vec![b'#' as u16; 7]),
        (5, 8, "2.0", "*\u{20048}0", vec![b'#' as u16; 10]),
        (
            6,
            7,
            "-7.0",
            "*\u{20048}0",
            vec![b'-' as u16, d840, d840, d840, d840, dc48, b'7' as u16],
        ),
        (
            7,
            7,
            "2.0",
            "*\u{1f680}0",
            vec![d83d, d83d, de80, b'2' as u16],
        ),
        (
            8,
            9,
            "-7.0",
            "*\u{1f600}0.0",
            vec![
                b'-' as u16,
                d83d,
                d83d,
                0xDE00u16,
                b'7' as u16,
                b'.' as u16,
                b'0' as u16,
            ],
        ),
    ];
    for (r, c, val_s, fmt, exp_u16) in sub_cases {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: r, col: c },
                val_s,
            )),
            &mut wb,
        );
        let patch =
            StylePatch::from_json(&serde_json::json!({"num_format": fmt}).to_string()).unwrap();
        let _ = h.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: r, col: c },
                CellCoord { row: r, col: c },
                patch,
            )),
            &mut wb,
        );
        let got = wb.get_cell_display("Sheet1", r, c).unwrap();
        assert_eq!(
            excel_str_to_utf16(&got),
            exp_u16,
            "P83-T03/T04 row {r} col {c} {fmt} val={val_s}"
        );
    }
}

#[test]
fn pass84_remediation_parity() {
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16;
    use hms_excel_core::grid::{CellCoord, StylePatch};

    let mut wb = Workbook::new();
    let mut h = CommandHistory::new();

    // P84-T01: `AM/PM`/`am/pm` compiles to +11 bytes in `section_datetime_general_compiled_bytes`.
    // P84-T02: `,` or consecutive comma run (`,,`) compiles to +3 bytes.
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "=POWER(0.5,1022)");
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,"[=0]h:mm AM/PMGeneral;General;""abcdefghijklm""")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(A1,"[=0]h:mm am/pmGeneral;General;""abcdefghij""\m\n")"#,
            "2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(A1,"[=0]AM/PMGeneral;General;""abcdefghij""")"#,
            "2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(A1,"[=0]am/pmGeneral;General;""abcdefghi""")"#,
            "abcdefghi",
        ),
        (
            4,
            r#"=TEXT(A1,"[=0]h AM/PMGeneral;General;""abcdefghijkl""")"#,
            "2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(A1,"[=0]yyyy,mm,ddGeneral;General;""abcdefghi""")"#,
            "2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(A1,"[=0]h,mGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
        (
            7,
            r#"=TEXT(A1,"[=0]h,,mGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
        (
            8,
            r#"=TEXT(A1,"[=0]b1,hGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P84-T01/T02 row {r} {formula}"
        );
    }

    // P84-T03: Non-last `FillRepeat(0xD840)` (`*𠁈*A0`, `*𠁈* 0`, `*𠁈*W0`) overflows to `#` at narrow widths.
    for (col, px) in [
        (3u16, 12.0f64), // w=1.0 (avail=7)
        (4, 19.0),       // w=2.0 (avail=14)
        (5, 23.0),       // w=2.5 -> actual 2.57 (avail=18 -> 2 `#`)
        (6, 29.0),       // w=3.5 -> actual 3.43 (avail=24 -> 3 `#`)
    ] {
        wb.sheet_mut("Sheet1")
            .unwrap()
            .set_col_width(col, Some(px))
            .unwrap();
    }
    for (r, c, val_s, fmt, exp_u16) in [
        (
            0u32,
            3u16,
            "0.0",
            "*\u{20048}*A0",
            "#".encode_utf16().collect::<Vec<u16>>(),
        ),
        (1, 4, "0.0", "*\u{20048}*A0", "##".encode_utf16().collect()),
        (2, 5, "-1.0", "*\u{20048}*A0", "##".encode_utf16().collect()),
        (
            3,
            6,
            "-12.0",
            "*\u{20048}*A0",
            "###".encode_utf16().collect(),
        ),
        (
            4,
            6,
            "12345.0",
            "*\u{20048}*W0",
            "###".encode_utf16().collect(),
        ),
        (
            5,
            5,
            "0.0",
            "*\u{20048}* 0",
            vec![0xDC48u16, b' ' as u16, b'0' as u16],
        ),
    ] {
        let _ = h.execute(
            Box::new(SetRangeCommand::single(
                "Sheet1",
                CellCoord { row: r, col: c },
                val_s,
            )),
            &mut wb,
        );
        let patch =
            StylePatch::from_json(&serde_json::json!({"num_format": fmt}).to_string()).unwrap();
        let _ = h.execute(
            Box::new(SetStyleCommand::range(
                "Sheet1",
                CellCoord { row: r, col: c },
                CellCoord { row: r, col: c },
                patch,
            )),
            &mut wb,
        );
        let got = wb.get_cell_display("Sheet1", r, c).unwrap();
        assert_eq!(
            excel_str_to_utf16(&got),
            exp_u16,
            "P84-T03 row {r} col {c} {fmt} val={val_s}"
        );
    }
}

#[test]
fn pass85_remediation_parity() {
    let mut wb = Workbook::new();

    // P85-T01: Collapse consecutive unquoted/unescaped `,` runs in DateTime sections.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(0.5,"h,,,mGeneral")"#, "12,00.5"),
        (1, r#"=TEXT(0.5,"b1,,hGeneral")"#, ",120.5"),
        (2, r#"=TEXT(0.5,"h,,m")"#, "12,0"),
        (3, r#"=TEXT(0.5,",,h:mm")"#, ",12:00"),
        (4, r#"=TEXT(0.5,"h:mm,,")"#, "12:00,"),
        (5, r#"=TEXT(0.5,"yyyy,,mm,,,dd")"#, "1900,01,00"),
        // Quoted and escaped commas remain preserved.
        (6, r#"=TEXT(0.5,"h,"",""m")"#, "12,,0"),
        (7, r#"=TEXT(0.5,"h\,\,m")"#, "12,,0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(exp.to_string()),
            "P85-T01 row {r} {formula}"
        );
    }

    // P85-T02..T04: non-General DateTime `sec[0]`, bare `:` run collapse + DT-arming, bare `$`=+1.
    let _ = eval_cell(&mut wb, "Sheet1", 0, 1, "=POWER(0.5,1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 1, 1, "=0-POWER(0.5,1022)");
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(B1,"[=0]h;General;""aaa""\z")"#,
            "2.2251E-308",
        ),
        (
            1,
            r#"=TEXT(B1,"[=0]h:mm;General;""aaaa""\z")"#,
            "2.2251E-308",
        ),
        (
            2,
            r#"=TEXT(B1,"[=0]h:mm AM/PM;General;""abcdefghijk""\z")"#,
            "2.2251E-308",
        ),
        (
            3,
            r#"=TEXT(B1,"[=0]General;General;""aaa""\z")"#,
            "2.2251E-308",
        ),
        (
            4,
            r#"=TEXT(B2,"[=0]h:mm;General;""aaaa""\z")"#,
            "-2.2251E-308",
        ),
        (
            5,
            r#"=TEXT(B1,"[=0]h::mmGeneral;General;""abcdef""")"#,
            "2.2251E-308",
        ),
        (
            6,
            r#"=TEXT(B1,"[=0]h::::mmGeneral;General;""abcdef""")"#,
            "2.2251E-308",
        ),
        (
            7,
            r#"=TEXT(B1,"[=0]:hGeneral;General;""abcde""\z")"#,
            "2.2251E-308",
        ),
        (
            8,
            r#"=TEXT(B1,"[=0]::hGeneral;General;""abcde""\z")"#,
            "2.2251E-308",
        ),
        (
            9,
            r#"=TEXT(B1,"[=0]b1:hGeneral;General;""abcdefg""")"#,
            "2.2251E-308",
        ),
        (
            10,
            r#"=TEXT(B1,"[=0]AM/PM:hGeneral;General;""abcdefghijkl""")"#,
            "2.2251E-308",
        ),
        (
            11,
            r#"=TEXT(B1,"[=0]""x"":hGeneral;General;""abcdefg""\z")"#,
            "2.2251E-308",
        ),
        (
            12,
            r#"=TEXT(B1,"[=0]h""x"":mGeneral;General;""abcdefgh""")"#,
            "2.2251E-308",
        ),
        (
            13,
            r#"=TEXT(B1,"[=0]h$General;General;""aaaa""\z")"#,
            "2.2251E-308",
        ),
        (
            14,
            r#"=TEXT(B1,"[=0]h$$General;General;""abcdef""")"#,
            "2.2251E-308",
        ),
        (
            15,
            r#"=TEXT(B1,"[=0]h$m;General;""aaaa""\z")"#,
            "2.2251E-308",
        ),
        (
            16,
            r#"=TEXT(B1,"[=0]h$::mGeneral;General;""abcde""\z")"#,
            "2.2251E-308",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P85-T02..T04 row {r} {formula}"
        );
    }
}

#[test]
fn pass86_remediation_parity() {
    let mut wb = Workbook::new();
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "=POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 1, 0, "=-POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 2, 0, "5.25");
    let _ = eval_cell(&mut wb, "Sheet1", 3, 0, "-5.25");
    let _ = eval_cell(&mut wb, "Sheet1", 4, 0, "12.5");
    let _ = eval_cell(&mut wb, "Sheet1", 5, 0, "0.5");
    let _ = eval_cell(&mut wb, "Sheet1", 6, 0, "46292.75");
    let _ = eval_cell(&mut wb, "Sheet1", 7, 0, "1.25");

    // P86-T01: Bare `:` run collapse on render (DateTime, General-mixed, numeric) + preserve quoted/escaped.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A6,"h::m")"#, "12:0"),
        (1, r#"=TEXT(A7,"hh::mm:::ss")"#, "18:00:00"),
        (2, r#"=TEXT(A7,"yyyy::mm::dd")"#, "2026:09:27"),
        (3, r#"=TEXT(A8,"[h]::mm")"#, "30:00"),
        (4, r#"=TEXT(A6,"h::mGeneral")"#, "12:00.5"),
        (5, r#"=TEXT(A6,"h:::mGeneral")"#, "12:00.5"),
        (6, r#"=TEXT(A6,":::hGeneral")"#, ":120.5"),
        (7, r#"=TEXT(A6,"""q""::mGeneral")"#, "q:10.5"),
        (8, r#"=TEXT(A6,"AM/PM::sGeneral")"#, "PM:00.5"),
        (9, r#"=TEXT(A6,"General::h")"#, "0.5:12"),
        (10, r#"=TEXT(A6,"h$::m")"#, "12$:0"),
        (11, r#"=TEXT(A6,"h,,::m")"#, "12,:0"),
        (12, r#"=TEXT(A6,"h::m::")"#, "12:0:"),
        (13, r#"=TEXT(A5,"General::")"#, "12.5:"),
        (14, r#"=TEXT(A5,"General:::")"#, "12.5:"),
        (15, r#"=TEXT(A5,"::General")"#, ":12.5"),
        (16, r#"=TEXT(A5,"General,,::")"#, "12.5,:"),
        (17, r#"=TEXT(A5,"General::,,")"#, "12.5:,"),
        (18, r#"=TEXT(A5,"General::a")"#, "12.5:a"),
        (19, r#"=TEXT(A5,"a::General")"#, "a:12.5"),
        (20, r#"=TEXT(A5,"0::")"#, "13:"),
        (21, r#"=TEXT(A5,"0:::::")"#, "13:"),
        (22, r#"=TEXT(A5,":::::")"#, ":"),
        (23, r##"=TEXT(A5,"#,##0::")"##, "13:"),
        (24, r#"=TEXT(A5,"0.00::")"#, "12.50:"),
        (25, r#"=TEXT(A5,"0E+0::")"#, "1E+1:"),
        (26, r#"=TEXT(A5,"0%::")"#, "1250%:"),
        (27, r#"=TEXT(A5,"0/8::")"#, "100/8:"),
        (28, r##"=TEXT(A5,"# ?/?::")"##, "12 1/2:"),
        (29, r#"=TEXT(A5,"0::""a""")"#, "13:a"),
        (30, r#"=TEXT(A5,"0,,::")"#, "0:"),
        (31, r#"=TEXT(A5,"0::,,")"#, "13:,"),
        (32, r#"=TEXT(A5,"0$::")"#, "13$:"),
        (33, r#"=TEXT(A5,"0::$")"#, "13:$"),
        (34, r#"=TEXT(A5,"0::%")"#, "1250:%"),
        // Preserved quoted/escaped colons & non-colon runs
        (35, r#"=TEXT(A6,"h""::""m")"#, "12::0"),
        (36, r#"=TEXT(A6,"h"":"""":""m")"#, "12::0"),
        (37, r#"=TEXT(A5,"0""::""0")"#, "1::3"),
        (38, r#"=TEXT(A6,"h\:\:m")"#, "12::0"),
        (39, r#"=TEXT(A6,"h\::m")"#, "12::0"),
        (40, r#"=TEXT(A6,"h:\:m")"#, "12::0"),
        (41, r#"=TEXT(A5,"0\:\:0")"#, "1::3"),
        (42, r#"=TEXT(A5,"0\::")"#, "13::"),
        (43, r#"=TEXT(A5,"0:\:")"#, "13::"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P86-T01 row {r} {formula}"
        );
    }
    for (r, formula, exp) in [
        (44u32, r#"=TEXT(A5,"0"":"":")"#, "13::"),
        (45, r#"=TEXT(A5,"0:"":"":")"#, "13:::"),
        (46, r#"=TEXT(A5,"0\:\::")"#, "13:::"),
        (47, r#"=TEXT(A5,"0::\:")"#, "13::"),
        (48, r#"=TEXT(A6,"h"":"":m")"#, "12::0"),
        (49, r#"=TEXT(A6,"h:"":"":m")"#, "12:::0"),
        (50, r#"=TEXT(A5,"0$$--")"#, "13$$--"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P86-T01 quoted/escaped row {r} {formula}"
        );
    }

    // P86-T02: Compiled bytecode alias for General-mixed, pure-literal, and numeric `sec[0]`.
    let make_sec2 = |len: usize| -> String {
        if len.is_multiple_of(2) {
            format!("\"\"{}\"\"", "c".repeat((len - 2) / 2))
        } else if len == 3 {
            r"\q".to_string()
        } else {
            format!(r#"\q""{}"""#, "c".repeat((len - 5) / 2))
        }
    };
    for (i, (body, hit_len)) in [
        (r#"General""a"""#, 15usize),
        (r#"General""ab"""#, 17),
        (r#"""a""General"#, 15),
        (r#"General\a"#, 14),
        ("General:", 14),
        ("General::", 14),
        (":General", 14),
        ("General,", 14),
        ("General$", 12),
        ("General$$", 13),
        (r#""""""#, 12),
        (r#"""a"""#, 14),
        (r#"""ab"""#, 16),
        (r#"\a"#, 13),
        ("a", 13),
        ("_a", 13),
        ("*a", 13),
        (":", 13),
        ("::", 13),
        (",", 13),
        ("$", 11),
        ("$$", 12),
        ("0", 16),
        ("00", 16),
        ("#", 16),
        ("?", 16),
        ("0.0", 19),
        ("0.00", 19),
        ("0.#", 19),
        ("0.0#", 21),
        ("#,##0", 19),
        ("#,###", 17),
        ("0,0", 19),
        ("0,000", 17),
        ("0,#", 21),
        ("0,#0", 23),
        ("0,000.0", 20),
        ("0,", 16),
        ("0%", 19),
        ("0%%", 22),
        ("0E+0", 23),
        ("0.00E+00", 26),
        (r#"0""a"""#, 20),
        (r#"0""ab"""#, 22),
        (r#"0""a""0"#, 22),
        ("0/8", 23),
        ("0/16", 25),
        ("0/100", 27),
        ("# ?/?", 26),
        ("0 0/16", 30),
        (r#"0::""a"""#, 23),
        ("0%::", 22),
        ("0E+0::", 26),
        ("0/8::", 26),
    ]
    .iter()
    .enumerate()
    {
        let s2 = make_sec2(*hit_len);
        let f_pos = format!(r#"=TEXT(A1,"[=0]{body};General;{s2}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 2, &f_pos),
            CellValue::Text("2.2251E-308".to_string()),
            "P86-T02 hit {body} L={hit_len}"
        );
    }
    // Confirm negative alias (`A2 = -2^-1022`, `A4 = -5.25`) emits minus when numeric_limit collapses to 2.
    for (r, body, hit_len) in [
        (0u32, r#"General""a"""#, 15usize),
        (1, "0", 16),
        (2, r#"""a"""#, 14),
        (3, r#""""""#, 12),
    ] {
        let s2 = make_sec2(hit_len);
        let f_sub = format!(r#"=TEXT(A2,"[=0]{body};General;{s2}")"#);
        let f_neg = format!(r#"=TEXT(A4,"[=0]{body};General;{s2}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, &f_sub),
            CellValue::Text("-2.2251E-308".to_string()),
            "P86-T02 neg subnormal {body}"
        );
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, &f_neg),
            CellValue::Text("-5.25".to_string()),
            "P86-T02 neg {body}"
        );
    }

    // P86-T03: Bare `:` before digit placeholder or exponent rejects with `#VALUE!`; trailing/quoted/escaped stay valid.
    for (i, fmt) in [
        "0:0",
        "0::0",
        "0:::0",
        ":0",
        "::0",
        "#:0",
        "?:0",
        ".:0",
        "0:.0",
        "0.:0",
        "0.0:0",
        "0/8:0",
        "0%:0",
        "0% :0",
        "0:$0",
        "0:a0",
        "0E+:0",
        "0E+0:0",
        "0:E+0",
        "0:0%",
        "0:0/8",
        "0/:0",
        "0:0.",
        "0%::0",
        r#"0""a"":0"#,
        r#"0:""a""0"#,
        r#"0"":"":0"#,
        r#"0:"":"":0"#,
        r#"""a""::0"#,
        "a:0",
        ":0a",
        "0:#",
        "0:?",
        "#.:0",
        ".:#",
    ]
    .iter()
    .enumerate()
    {
        let f = format!(r#"=TEXT(A5,"{fmt}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 5, &f),
            CellValue::Error(ExcelError::Value),
            "P86-T03 reject {fmt}"
        );
    }
    for (i, (fmt, exp)) in [
        ("0:", "13:"),
        ("0::", "13:"),
        ("0:.", "13:."),
        ("0:a", "13:a"),
        ("0:$", "13:$"),
        (r#"0::""a"""#, "13:a"),
        (r#"0""::""0"#, "1::3"),
        (r"0\:\:0", "1::3"),
        ("General:", "12.5:"),
        (":General", ":12.5"),
    ]
    .iter()
    .enumerate()
    {
        let f = format!(r#"=TEXT(A5,"{fmt}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 6, &f),
            CellValue::Text((*exp).to_string()),
            "P86-T03 valid {fmt}"
        );
    }
}

#[test]
fn pass87_remediation_parity() {
    let mut wb = Workbook::new();
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "=POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 1, 0, "=-POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 2, 0, "12.5");
    let _ = eval_cell(&mut wb, "Sheet1", 3, 0, "1234.56");
    let _ = eval_cell(&mut wb, "Sheet1", 4, 0, "0");
    let _ = eval_cell(&mut wb, "Sheet1", 5, 0, "-12.5");
    let _ = eval_cell(&mut wb, "Sheet1", 6, 0, "1234567.89");
    let _ = eval_cell(&mut wb, "Sheet1", 7, 0, r#"="abc87""#);

    // P87-T01: TextOnly `@` bare `:` collapse and bare `,` emission/collapse.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A8,"@::")"#, "abc87:"),
        (1, r#"=TEXT(A8,"@:::")"#, "abc87:"),
        (2, r#"=TEXT(A8,":::@")"#, ":abc87"),
        (3, r#"=TEXT(A8,"::@::")"#, ":abc87:"),
        (4, r#"=TEXT(A8,"@""""::")"#, "abc87:"),
        (5, r#"=TEXT(A8,"@::"":""")"#, "abc87::"),
        (6, r#"=TEXT(A8,"@"":""::")"#, "abc87::"),
        (7, r#"=TEXT(A8,"@,,")"#, "abc87,"),
        (8, r#"=TEXT(A8,",,@")"#, ",abc87"),
        (9, r#"=TEXT(A8,"@,,,")"#, "abc87,"),
        (10, r#"=TEXT(A8,"@::,")"#, "abc87:,"),
        (11, r#"=TEXT(A8,"@,::")"#, "abc87,:"),
        (12, r#"=TEXT(A8,"@,a,")"#, "abc87,a,"),
        (13, r#"=TEXT(A8,"@""a"",")"#, "abc87a,"),
        (14, r#"=TEXT(A8,"0;0;0;@::")"#, "abc87:"),
        (15, r#"=TEXT(A8,"0;0;0;@,,")"#, "abc87,"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P87-T01 row {r} {formula}"
        );
    }

    // P87-T02: Compiled bytecode alias for `total_int_ph`, `is_literal_comma`, and bare digits `1..9`.
    let make_sec2 = |len: usize| -> String {
        if len.is_multiple_of(2) {
            format!("\"\"{}\"\"", "c".repeat((len - 2) / 2))
        } else if len == 3 {
            r"\q".to_string()
        } else {
            format!(r#"\q""{}"""#, "c".repeat((len - 5) / 2))
        }
    };
    for (i, (body, hit_len)) in [
        ("0,00,00", 17usize),
        ("0,0,0,0", 17),
        ("0,00,000", 17),
        ("0,000,0", 17),
        (r#"0,0""a""00"#, 23),
        (r#"0,00""a""0"#, 23),
        (r#"0""a""0,00"#, 23),
        ("0,0_a00", 22),
        ("0,0*a00", 22),
        (r"0,0\a00", 22),
        ("0,0,0", 19),
        ("#,0,00", 19),
        ("?,0,00", 19),
        (",0", 19),
        (",,0", 19),
        (",,,0", 19),
        (",#", 19),
        (",?", 19),
        (",0/8", 26),
        (r#"0""a"","#, 23),
        (r#"0""a"",000"#, 25),
        (r#"0.0""a"","#, 26),
        ("0,a,", 22),
        ("0_a,", 22),
        ("0$,", 20),
        ("0%,", 22),
        ("0:,", 22),
        (r#"0,""a"",0"#, 25),
        ("0,a,0", 24),
        ("0,$,0", 22),
        ("0,$,", 20),
        ("0,$0", 19),
        ("1", 17),
        ("1,", 17),
        ("1,,", 17),
        ("1,2", 21),
        ("1,23", 24),
        ("1,234", 27),
        ("1,2,3", 24),
        ("1,234,567", 36),
        ("1,0", 22),
        ("0,1", 22),
        ("1,000", 22),
        ("0,100", 24),
        ("0,123", 28),
        ("1,2,0", 25),
        ("0,1,0", 24),
        ("1,234.0", 30),
        ("1.2", 21),
        ("1/2", 24),
        ("1/8", 24),
        ("1/16", 26),
        ("12/8", 27),
        (r#"1""a""/2"#, 28),
    ]
    .iter()
    .enumerate()
    {
        let s2 = make_sec2(*hit_len);
        let f_pos = format!(r#"=TEXT(A1,"[=0]{body};General;{s2}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 2, &f_pos),
            CellValue::Text("2.2251E-308".to_string()),
            "P87-T02 hit {body} L={hit_len}"
        );
    }

    // P87-T03 & P87-T04: Bare `:` before literal digits / fraction den, `:.0` DateTime, eager section validation.
    for (i, fmt) in [
        "0:1",
        "1:2",
        ":1",
        ":1:",
        "0/:8",
        "0/::8",
        "0/8:8",
        "0/8:a8",
        "0/:a8",
        "0::/8",
        r#"0/8""a"":8"#,
        r#"0/8"":"":8"#,
        r#"0"":"":1"#,
        r#"0"""":1"#,
        "0;0;0:1",
        "0;0;1:2",
        "0;0;0/:8",
        "0;0;0/8:8",
        ":.#",
        "::.?",
        ":.0000",
        "0:.0",
        "1:.0",
        r#"[=0]/;General;""q87"""#,
        r#"[=0]//;General;""q87"""#,
        r#"[=0]0/8/2;General;""q87"""#,
        r#"[=0]0/:;General;""q87"""#,
        "0;[=0]/;0",
        "0;0;/",
        "0;0;0/8/2",
        "0;0;0/:",
        "0E+0,0",
        "0E+00,0",
        "0E+0,00",
        "0E-0,0",
        "#E+0,0",
        "00E+0,0",
    ]
    .iter()
    .enumerate()
    {
        let f = format!(r#"=TEXT(A3,"{fmt}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 3, &f),
            CellValue::Error(ExcelError::Value),
            "P87-T03/T04 reject {fmt}"
        );
    }
    for (i, (fmt, exp)) in [
        (":.0", ":.0"),
        ("::.0", ":.0"),
        (":.00", ":.00"),
        ("a:.0", "a:.0"),
        (r#"0"":""1"#, "13:1"),
        (r#"0""::""1"#, "13::1"),
        (r"0\:1", "13:1"),
        (r#"0/8""::""8"#, "100/8::8"),
        (r#"0/"":""8"#, "100/:8"),
        ("0::/a", "13:/a"),
        ("0.0E+0,0", "1.3E+01"),
        ("0.0E+00,0", "1.3E+001"),
        ("0E+0,", "1E+1"),
        ("0E+,0", "1E,+1"),
    ]
    .iter()
    .enumerate()
    {
        let f = format!(r#"=TEXT(A3,"{fmt}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 4, &f),
            CellValue::Text((*exp).to_string()),
            "P87-T03/T04 valid {fmt}"
        );
    }
    // `:.000` at 0.5 seconds = `:.500`, negative `:.0` = `#VALUE!`.
    let _ = eval_cell(&mut wb, "Sheet1", 8, 0, "=0.5/86400");
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 20, 4, r#"=TEXT(A9,":.000")"#),
        CellValue::Text(":.500".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 21, 4, r#"=TEXT(A6,":.0")"#),
        CellValue::Error(ExcelError::Value)
    );

    // P87-T05 & P87-T06: Pure-dot, comma collapse/swallow, bare-digit rendering, literal fractions.
    for (i, (fmt, exp_12_5, exp_1234)) in [
        (".", "13.", "1235."),
        ("..", "13..", "1235.."),
        ("...", "13...", "1235..."),
        (".,", ".", "1."),
        (",.", ",13.", ",1235."),
        (".:", "13.:", "1235.:"),
        (",,", ",", ","),
        (",,,", ",", ","),
        (":,,:", ":,:", ":,:"),
        (",,0", ",13", ",1235"),
        (",0", ",13", ",1235"),
        ("0.0,0", "12.50", "1234.56"),
        ("0.0,,0", "12.50", "1234.56"),
        ("0.0,0,0", "12.500", "1234.560"),
        (r#"0.0,""a""0"#, "12.5a0", "1234.5a6"),
        (r#"0.0""a"",0"#, "12.5a,0", "1234.5a,6"),
        ("0,0.0,0", "12.50", "1,234.56"),
        ("0.,", "0.", "1."),
        ("0.,0", "12.5", "1234.6"),
        (".,0", "12.5", "1234.6"),
        ("0,.,0", "0.0", "1.2"),
        ("0,.,", "0.", "0."),
        ("1,", "1", "1"),
        ("1,,", "1", "1"),
        ("1.2", "113.2", "11235.2"),
        ("1.23", "113.23", "11235.23"),
        ("1,2", "12", "12"),
        ("1,234", "1234", "1234"),
        ("0,a,", "0a,", "1a,"),
        ("0_a,", "13 ,", "1235 ,"),
        ("0$,", "13$,", "1235$,"),
        ("0%,", "1250%,", "123456%,"),
        ("0:,", "13:,", "1235:,"),
        ("1/2", "1/2", "1/2"),
        ("1/8", "1/8", "1/8"),
        ("1/16", "1/16", "1/16"),
        ("12/8", "12/8", "12/8"),
        (r#"1""a""/2"#, "1a/2", "1a/2"),
    ]
    .iter()
    .enumerate()
    {
        let f1 = format!(r#"=TEXT(A3,"{fmt}")"#);
        let f2 = format!(r#"=TEXT(A4,"{fmt}")"#);
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 5, &f1),
            CellValue::Text((*exp_12_5).to_string()),
            "P87-T05/T06 12.5 {fmt}"
        );
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", i as u32, 6, &f2),
            CellValue::Text((*exp_1234).to_string()),
            "P87-T05/T06 1234.56 {fmt}"
        );
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 40, 5, r#"=TEXT(A7,"1/2")"#),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 41, 5, r#"=TEXT(A6,"1/2")"#),
        CellValue::Text("-1/2".to_string())
    );

    // P87-T07: Negative min-normal/subnormal condition selector with bare ASCII digits `1..9`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"[<=0]1;General;""wrtpsdf""")"#, "wrtpsdf"),
        (
            1,
            r#"=TEXT(A2,"[<=0]1;General;\w""jklmnp""")"#,
            "2.2251E-308",
        ),
        (2, r#"=TEXT(A2,"[<>0]1;General;_v""PGHJKL""")"#, "1"),
        (
            3,
            r#"=TEXT(A2,"[<=0]a1;General;\w""jklmnpq""")"#,
            "wjklmnpq",
        ),
        (4, r#"=TEXT(A2,"[<>0]a1;General;""VCXZLKJHG""")"#, "a1"),
        (5, r#"=TEXT(A2,"[<=0]1a;General;""wrtpsdf""")"#, "wrtpsdf"),
        (6, r#"=TEXT(A2,"[<>0]1a;General;""wrtpsdf""")"#, "1a"),
        (7, r#"=TEXT(A2,"[<=0]1::;General;""wrtpsdf""")"#, "wrtpsdf"),
        (8, r#"=TEXT(A2,"[<>0]1::;General;""wrtpsdf""")"#, "1:"),
        (9, r#"=TEXT(A6,"[<>0]1,;General;_v""PGHJKL""")"#, "1"),
        (10, r#"=TEXT(A6,"[<>0]1,,;General;_v""PGHJKL""")"#, "1"),
        (11, r#"=TEXT(A6,"[<>0]0,1;General;""VCXZLKJHGF""")"#, "-131"),
        (12, r#"=TEXT(A3,":.")"#, ":."),
        (13, r#"=TEXT(A4,":.")"#, ":."),
        (14, r#"=TEXT(A6,":.")"#, "-:."),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 7, formula),
            CellValue::Text(exp.to_string()),
            "P87-T07 row {r} {formula}"
        );
    }
}

#[test]
fn pass88_remediation_parity() {
    let mut wb = Workbook::new();
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "=POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 1, 0, "=-POWER(2,-1022)");
    let _ = eval_cell(&mut wb, "Sheet1", 2, 0, "0");
    let _ = eval_cell(&mut wb, "Sheet1", 3, 0, "12.5");
    let _ = eval_cell(&mut wb, "Sheet1", 4, 0, "1234.56");
    let _ = eval_cell(&mut wb, "Sheet1", 5, 0, "1234567.89");
    let _ = eval_cell(&mut wb, "Sheet1", 6, 0, "-5.25");
    let _ = eval_cell(&mut wb, "Sheet1", 7, 0, "-600");
    let _ = eval_cell(&mut wb, "Sheet1", 8, 0, "-0.1");
    let _ = eval_cell(&mut wb, "Sheet1", 9, 0, "-0.4");
    let _ = eval_cell(&mut wb, "Sheet1", 10, 0, "0.16");
    let _ = eval_cell(&mut wb, "Sheet1", 11, 0, "0.17");
    let _ = eval_cell(&mut wb, "Sheet1", 12, 0, "0.84");
    let _ = eval_cell(&mut wb, "Sheet1", 13, 0, "50000");
    let _ = eval_cell(&mut wb, "Sheet1", 14, 0, "10922.333");
    let _ = eval_cell(&mut wb, "Sheet1", 15, 0, "0.1");
    let _ = eval_cell(&mut wb, "Sheet1", 16, 0, "10000");

    // P88-T01: Leading comma runs before fraction numerator collapse.
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 1, r#"=TEXT(A5,",,0/4")"#),
        CellValue::Text(",4938/4".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 1, r#"=TEXT(A5,",,,0/8")"#),
        CellValue::Text(",9876/8".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 1, r#"=TEXT(A3,",,0/4")"#),
        CellValue::Text(",0/4".to_string())
    );

    // P88-T02: Bare-digit grouping before `.` and post-decimal comma swallow before bare digits.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A5,"2,3.4")"#, "231,235.4"),
        (1, r#"=TEXT(A5,"2,345.6")"#, "23451,235.6"),
        (2, r#"=TEXT(A5,"2,3.0")"#, "231,234.6"),
        (3, r#"=TEXT(A4,"2.3,4")"#, "213.34"),
        (4, r#"=TEXT(A5,"2.3,4")"#, "21235.34"),
        (5, r#"=TEXT(A4,"0.2,3")"#, "13.23"),
        (6, r#"=TEXT(A7,"0.2,3")"#, "-5.23"),
        (7, r#"=TEXT(A5,"0.2,3")"#, "1235.23"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P88-T02 row {r} {formula}"
        );
    }

    // P88-T03 & P88-T06: `:.0b`/`:.00b`/`:.0d` valid, `2b`/`2.3b`/`b2.3`/`2,b`/`b,2`/`2b,` reject.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A4,":.0b")"#, ":.043"),
        (1, r#"=TEXT(A4,":.00b")"#, ":.0043"),
        (2, r#"=TEXT(A4,":.000b")"#, ":.00043"),
        (3, r#"=TEXT(A4,":.0d")"#, ":.012"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(exp.to_string()),
            "P88-T03 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (0u32, r#"=TEXT(A4,"2b")"#),
        (1, r#"=TEXT(A4,"2.3b")"#),
        (2, r#"=TEXT(A4,"b2.3")"#),
        (3, r#"=TEXT(A4,"2,b")"#),
        (4, r#"=TEXT(A4,"b,2")"#),
        (5, r#"=TEXT(A4,"2b,")"#),
        (6, r#"=TEXT(A4,"2d")"#),
        (7, r#"=TEXT(A4,"[=0]0,2/16;0;0")"#),
        (8, r#"=TEXT(A4,"2/3,")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Error(ExcelError::Value),
            "P88-T04/T06 reject row {r} {formula}"
        );
    }

    // P88-T04 (`2/3,` on zero / min-normal) & P88-T05 (bare-digit comma zero sign suppression).
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A3,"[=0]2/3,;0;0")"#, "2/3"),
        (1, r#"=TEXT(A1,"2/3,")"#, "2/3"),
        (2, r#"=TEXT(A2,"2/3,")"#, "2/3"),
        (3, r#"=TEXT(A3,"2/3,")"#, "2/3"),
        (4, r#"=TEXT(A7,"2,")"#, "2"),
        (5, r#"=TEXT(A8,"2,")"#, "-2"),
        (6, r#"=TEXT(A7,"2,,")"#, "2"),
        (7, r#"=TEXT(A2,"2,3")"#, "23"),
        (8, r#"=TEXT(A7,"2,3")"#, "-23"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P88-T04/T05 row {r} {formula}"
        );
    }

    // P88-T07a & P88-T07b: Pure-literal fraction sign suppression & mixed `0 2/3` / `0 3/8`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"2/3")"#, "2/3"),
        (1, r#"=TEXT(A9,"2/3")"#, "2/3"),
        (2, r#"=TEXT(A10,"2/3")"#, "-2/3"),
        (3, r#"=TEXT(A4,"0 2/3")"#, "12 2/3"),
        (4, r#"=TEXT(A3,"0 2/3")"#, "0"),
        (5, r#"=TEXT(A11,"0 2/3")"#, "0"),
        (6, r#"=TEXT(A12,"0 2/3")"#, "0 2/3"),
        (7, r#"=TEXT(A13,"0 2/3")"#, "1"),
        (8, r#"=TEXT(A14,"0 2/3")"#, "50000"),
        (9, r#"=TEXT(A15,"0 3/8")"#, "10922 3/8"),
        (10, r##"=TEXT(A4,"# 2/3")"##, "12 2/3"),
        (11, r##"=TEXT(A12,"# 2/3")"##, " 2/3"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 6, formula),
            CellValue::Text(exp.to_string()),
            "P88-T07 row {r} {formula}"
        );
    }

    // P88-T08: Scientific grouping comma with `total_int_ph < 4` aligns to period 4.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A3,"0,0E+0")"#, "0,000E+0"),
        (1, r#"=TEXT(A5,"0,0E+0")"#, "1,235E+0"),
        (2, r#"=TEXT(A6,"0,0E+0")"#, "123E+4"),
        (3, r#"=TEXT(A5,"0,00E+0")"#, "1,235E+0"),
        (4, r#"=TEXT(A5,"0,0E+00")"#, "1,235E+00"),
        (5, r#"=TEXT(A5,"0,0.0E+0")"#, "1,234.6E+0"),
        (6, r#"=TEXT(A16,"0,0E+0")"#, "1,000E-4"),
        (7, r#"=TEXT(A17,"0,0E+0")"#, "01E+4"),
        (8, r##"=TEXT(A3,"#,0E+0")"##, "0,000E+0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 7, formula),
            CellValue::Text(exp.to_string()),
            "P88-T08 row {r} {formula}"
        );
    }
}

#[test]
fn pass89_remediation_parity() {
    let mut wb = Workbook::new();
    let _ = eval_cell(&mut wb, "Sheet1", 0, 0, "0");
    let _ = eval_cell(&mut wb, "Sheet1", 1, 0, "-0.5");
    let _ = eval_cell(&mut wb, "Sheet1", 2, 0, "-499.9");
    let _ = eval_cell(&mut wb, "Sheet1", 3, 0, "-500.1");
    let _ = eval_cell(&mut wb, "Sheet1", 4, 0, "12.5");
    let _ = eval_cell(&mut wb, "Sheet1", 5, 0, "1234.56");
    let _ = eval_cell(&mut wb, "Sheet1", 6, 0, "1.25");
    let _ = eval_cell(&mut wb, "Sheet1", 7, 0, "45678.1234");
    let _ = eval_cell(&mut wb, "Sheet1", 8, 0, "45678.375");
    let _ = eval_cell(&mut wb, "Sheet1", 9, 0, "=1E-249");
    let _ = eval_cell(&mut wb, "Sheet1", 10, 0, "=1E-248");
    let _ = eval_cell(&mut wb, "Sheet1", 11, 0, "=1E-250");
    let _ = eval_cell(&mut wb, "Sheet1", 12, 0, "655.3");
    let _ = eval_cell(&mut wb, "Sheet1", 13, 0, "655.4");
    let _ = eval_cell(&mut wb, "Sheet1", 14, 0, "0.5");
    let _ = eval_cell(&mut wb, "Sheet1", 15, 0, "-0.09");
    let _ = eval_cell(&mut wb, "Sheet1", 16, 0, "-0.11");
    let _ = eval_cell(&mut wb, "Sheet1", 17, 0, "0.11");
    let _ = eval_cell(&mut wb, "Sheet1", 18, 0, "0.89");
    let _ = eval_cell(&mut wb, "Sheet1", 19, 0, "50000");
    let _ = eval_cell(&mut wb, "Sheet1", 20, 0, "123456.7");
    let _ = eval_cell(&mut wb, "Sheet1", 21, 0, "0.91");

    // P89-T01: Bare-digit post-dot comma swallow & pre-literal bare-digit comma swallow.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"3,4.,5")"#, "-341.5"),
        (1, r#"=TEXT(A3,"3,4.,5")"#, "-34500.5"),
        (2, r#"=TEXT(A6,"3,4.,5")"#, "341,235.5"),
        (3, r#"=TEXT(A2,"3,""a""4,5")"#, "-3a45"),
        (4, r#"=TEXT(A4,"3,""a""4,5")"#, "-3a45"),
        (5, r#"=TEXT(A2,"3,""a""4,")"#, "3a4"),
        (6, r#"=TEXT(A4,"3,""a""4,")"#, "-3a4"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P89-T01 row {r} {formula}"
        );
    }

    // P89-T02: Leading `:.0{1,3}` sets `saw_sec` for `m`/`mm` and initializes `dt_clobbered_serial`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,":.0m")"#, ":.00"),
        (1, r#"=TEXT(A8,":.0m")"#, ":.857"),
        (2, r#"=TEXT(A8,":.00m")"#, ":.7657"),
        (3, r#"=TEXT(A8,":.000m")"#, ":.76057"),
        (4, r#"=TEXT(A1,":.0[h]")"#, ":.012"),
        (5, r#"=TEXT(A7,":.0[h]")"#, ":.012"),
        (6, r#"=TEXT(A9,":.0[h]")"#, ":.011"),
        (7, r#"=TEXT(A1,":.00[m]")"#, ":.00720"),
        (8, r#"=TEXT(A9,":.000[s]")"#, ":.00043180"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P89-T02 row {r} {formula}"
        );
    }

    // P89-T03: Pure-literal fraction post-literal comma, `%%`, and `u8`-wrapped scaling cutoff.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"3/5""x"",")"#, "3/5x,"),
        (1, r#"=TEXT(A5,"3/5""x"",")"#, "3/5x,"),
        (2, r#"=TEXT(A5,"3/5:,")"#, "3/5:,"),
        (3, r#"=TEXT(A10,"2/3,")"#, "2/3"),
        (4, r#"=TEXT(A12,"3/5,")"#, "3/5"),
        (5, r#"=TEXT(A5,"3/5,%%")"#, "3/5%%"),
        (6, r#"=TEXT(A13,"3/5,%%")"#, "3/5%%"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(exp.to_string()),
            "P89-T03 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (7u32, r#"=TEXT(A11,"2/3,")"#),
        (8, r#"=TEXT(A10,"3/5,")"#),
        (9, r#"=TEXT(A14,"3/5,%%")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Error(ExcelError::Value),
            "P89-T03 reject row {r} {formula}"
        );
    }

    // P89-T04 & P89-T05: `0,"x"3/16`, `0,a3/16`, `3/0`, `3/00`, `3/05`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0,""x""3/16")"#, "0"),
        (1, r#"=TEXT(A5,"0,""x""3/16")"#, "12x3/16"),
        (2, r#"=TEXT(A1,"0,a3/16")"#, "0"),
        (3, r#"=TEXT(A5,"0,a3/16")"#, "12a3/16"),
        (4, r#"=TEXT(A1,"3/0")"#, "3/1"),
        (5, r#"=TEXT(A15,"3/0")"#, "3/2"),
        (6, r#"=TEXT(A16,"3/0")"#, "3/1"),
        (7, r#"=TEXT(A17,"3/0")"#, "-3/9"),
        (8, r#"=TEXT(A1,"3/00")"#, "3/01"),
        (9, r#"=TEXT(A16,"3/00")"#, "-3/11"),
        (10, r#"=TEXT(A17,"3/00")"#, "-3/91"),
        (11, r#"=TEXT(A1,"3/05")"#, "3/0"),
        (12, r#"=TEXT(A16,"3/05")"#, "3/0"),
        (13, r#"=TEXT(A17,"3/05")"#, "-3/0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Text(exp.to_string()),
            "P89-T04/T05 row {r} {formula}"
        );
    }

    // P89-T06: `0,0 3/5`, `0, 3/5`, `#,##0 3/5`, `0 3,4/5` reject, `0. 3/5`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0,0 3/5")"#, "00"),
        (1, r#"=TEXT(A21,"0,0 3/5")"#, "123,456 3/5"),
        (2, r#"=TEXT(A20,"0, 3/5")"#, "50000"),
        (3, r##"=TEXT(A21,"#,##0 3/5")"##, "123,456 3/5"),
        (4, r#"=TEXT(A18,"0. 3/5")"#, "01. 3/5"),
        (5, r#"=TEXT(A19,"0. 3/5")"#, "04. 3/5"),
        (6, r#"=TEXT(A22,"0. 3/5")"#, "1"),
        (7, r#"=TEXT(A5,"0. 3/5")"#, "123. 3/5"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P89-T06 row {r} {formula}"
        );
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 8, 5, r#"=TEXT(A1,"0 3,4/5")"#),
        CellValue::Error(ExcelError::Value)
    );
    // Regression: directly adjacent bare-digit numerator after comma-grouped int must reject (`P73-T06`).
    for (r, formula) in [
        (9u32, r#"=TEXT(A1,"0,03/16")"#),
        (10, r#"=TEXT(A5,"0,03/16")"#),
        (11, r#"=TEXT(A5,"0,0.3/5")"#),
        (12, r#"=TEXT(A5,"0,0,3/16")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Error(ExcelError::Value),
            "P89-T06 reject row {r} {formula}"
        );
    }
    for (r, formula, exp) in [
        (13u32, r#"=TEXT(A5,"0,0""""3/16")"#, "123/16"),
        (14, r#"=TEXT(A5,"0,03 3/16")"#, "123 3/16"),
        (15, r#"=TEXT(A5,"0,0""x""3/16")"#, "12x3/16"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P89-T06 sep row {r} {formula}"
        );
    }
}

#[test]
fn pass90_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "0.5"),
        (2, "-0.5"),
        (3, "-0.001"),
        (4, "1.25"),
        (5, "12.5"),
        (6, "123456.7"),
        (7, "-0.00001"),
        (8, "45678.1234"),
        (9, "125"),
        (10, "1000"),
        (11, "-1000"),
        (12, "0.01"),
        (13, "-0.01"),
        (14, "0.333"),
        (15, "0.09"),
        (16, "0.009"),
        (17, "0.25"),
        (18, "=2^-1022"),
        (19, "=-(2^-1022)"),
        (20, "10"),
        (21, "-1.25"),
        (22, "9.99"),
        (23, "-125"),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P90-T01: Bare-digit interleaved quoted literals suppress '-' on zero-rounded values.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A4,"3,""a""4,""b""5")"#, "3a4b5"),
        (1, r#"=TEXT(A20,"3,""a""4,""b""5")"#, "3a4b5"),
        (2, r#"=TEXT(A3,"3,""a""4,""b""5")"#, "-3a4b5"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P90-T01 row {r} {formula}"
        );
    }

    // P90-T02: Leading bare `:` subsecond mixed with `General`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,":.0General")"#, ":.00.5"),
        (1, r#"=TEXT(A2,":.00General")"#, ":.000.5"),
        (2, r#"=TEXT(A9,":.000General")"#, ":.760760.4994914"),
        (3, r#"=TEXT(A1,"General:.0m")"#, "0.5:.00"),
        (4, r#"=TEXT(A1,"General:.0[h]")"#, "0.5:.012"),
        (5, r#"=TEXT(A9,"General:.0m")"#, "8.099994492:.857"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P90-T02 row {r} {formula}"
        );
    }

    // P90-T03, P90-T04 & P90-T08: pure-lit trailing `0`, leading-zero fixed den, DBNum3 den.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"3/5""a"",0")"#, "3/5a,0"),
        (1, r#"=TEXT(A3,"3/5""a"",0")"#, "-3/5a,0"),
        (2, r#"=TEXT(A1,"3/5a,0")"#, "3/5a,0"),
        (3, r#"=TEXT(A1,"3/5 ,0")"#, "3/5 ,0"),
        (4, r#"=TEXT(A1,"3/5""a"",1")"#, "3/5a,1"),
        (22, r#"=TEXT(655.3,"3/5""a"",0")"#, "3/50a,0"),
        (23, r#"=TEXT(65.53,"3/5""a"",0")"#, "3/500a,0"),
        (24, r#"=TEXT(0.6553,"3/5""a"",0")"#, "3/50000a,0"),
        (25, r#"=TEXT(100000,"3/5""a"",0")"#, "3/5a,0"),
        (5, r#"=TEXT(A1,"3/05")"#, "3/0"),
        (6, r#"=TEXT(A1,"3/010")"#, "3/01"),
        (7, r#"=TEXT(A1,"3/016")"#, "3/01"),
        (8, r#"=TEXT(A1,"3/0016")"#, "3/00"),
        (9, r#"=TEXT(A1,"3/00016")"#, "3/00"),
        (10, r#"=TEXT(A1,"3/0123")"#, "3/012"),
        (11, r#"=TEXT(A1,"3/00123")"#, "3/001"),
        (12, r#"=TEXT(A1,"3/01234")"#, "3/0123"),
        (13, r#"=TEXT(A1,"3/00005")"#, "3/0"),
        (14, r#"=TEXT(A3,"3/016")"#, "-3/01"),
        (15, r#"=TEXT(A1,"[DBNum3][$-411]3/5""x"",")"#, "3/５x,"),
        (16, r#"=TEXT(A3,"[DBNum3][$-411]3/5""x"",")"#, "-3/５x,"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(exp.to_string()),
            "P90-T03/T04/T08 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (17u32, r#"=TEXT(A1,"3/5,0")"#),
        (18, r#"=TEXT(A1,"3/5,,0")"#),
        (19, r#"=TEXT(A1,"3/5:,0")"#),
        (20, r#"=TEXT(A1,"3/5:0")"#),
        (21, r#"=TEXT(A1,"3/5,1")"#),
        (26, r#"=TEXT(A1,"3/5.0")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Error(ExcelError::Value),
            "P90-T03b reject row {r} {formula}"
        );
    }

    // P90-T05: Mixed bare-digit fraction edge cases.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"?. 3/5")"#, "0      "),
        (1, r#"=TEXT(A4,"?. 3/5")"#, "-0      "),
        (2, r#"=TEXT(A5,"?. 3/5")"#, "11. 3/5"),
        (3, r#"=TEXT(A2,"0 ""a"".3/5")"#, "0 a3.3/5"),
        (4, r#"=TEXT(A5,"0 ""a"".3/5")"#, "1 a1.3/5"),
        (5, r#"=TEXT(A3,"0,0 3/5,%%")"#, "-05%%"),
        (6, r#"=TEXT(A5,"0,0 3/5,%%")"#, "12 3/5%%"),
        (7, r#"=TEXT(A6,"0,0 3/5,%%")"#, "125%%"),
        (8, r#"=TEXT(A2,"0. 3,4/5")"#, "03. 34/5"),
        (9, r#"=TEXT(A2,"0. 3/00")"#, "01. 3/20"),
        (10, r#"=TEXT(A5,"0. 3/00")"#, "11. 3/40"),
        (11, r#"=TEXT(A2,"0. 3/000")"#, "01. 3/200"),
        (12, r#"=TEXT(A1,"0. 3,4/5")"#, "0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Text(exp.to_string()),
            "P90-T05 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (13u32, r##"=TEXT(A1,"#. 3/5")"##),
        (14, r##"=TEXT(A2,"#. 3/5")"##),
        (15, r#"=TEXT(A2,"?. 3/5")"#),
        (16, r#"=TEXT(A21,"0. 3/5,")"#),
        (17, r#"=TEXT(A22,"0. 3/5,")"#),
        (18, r#"=TEXT(A12,"0. 3/5,,")"#),
        (19, r#"=TEXT(A14,"0. 3/5,%")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Error(ExcelError::Value),
            "P90-T05 reject row {r} {formula}"
        );
    }
    match eval_cell(&mut wb, "Sheet1", 20, 4, r#"=TEXT(A2,"0. 3/5,")"#) {
        CellValue::Text(s) => assert_eq!(s.len(), 253, "0. 3/5, on 0.5 len"),
        other => panic!("expected 253-char text, got {other:?}"),
    }
    match eval_cell(&mut wb, "Sheet1", 21, 4, r#"=TEXT(A5,"0. 3/5,")"#) {
        CellValue::Text(s) => assert_eq!(s.len(), 254, "0. 3/5, on 1.25 len"),
        other => panic!("expected 254-char text, got {other:?}"),
    }
    match eval_cell(&mut wb, "Sheet1", 22, 4, r#"=TEXT(A13,"0. 3/5,%")"#) {
        CellValue::Text(s) => {
            assert_eq!(s.len(), 255, "0. 3/5,% on 0.01 len");
            assert!(s.ends_with('%'));
        }
        other => panic!("expected 255-char text ending %, got {other:?}"),
    }

    // P90-T06: Scientific bare-digit comma grouping & scaling.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0,3E+0")"#, "0,0003E+0"),
        (1, r#"=TEXT(A1,"3,0E+0")"#, "30,000E+0"),
        (2, r#"=TEXT(A1,"3,4.5E+0")"#, "340,000.5E+0"),
        (3, r#"=TEXT(A1,"3,4.,5E+0")"#, "340,000.5E+0"),
        (4, r#"=TEXT(A1,"1,2,3.4E+0")"#, "1230,000.4E+0"),
        (5, r#"=TEXT(A19,"3,4E+0")"#, "34E-308"),
        (6, r#"=TEXT(A19,"3,4E+0%")"#, "34E-308%"),
        (7, r#"=TEXT(A19,"3,4""x""E+0")"#, "34xE-308"),
        (8, r#"=TEXT(A19,"1,2,3E+0")"#, "123E-308"),
        (9, r#"=TEXT(A7,"0,30E+0")"#, "132E+4"),
        (10, r#"=TEXT(A8,"0,3E+0")"#, "-1,0003E-8"),
        (11, r#"=TEXT(A7,"1,2,3.4E+0")"#, "12312.4E+4"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P90-T06 row {r} {formula}"
        );
    }

    // P90-T07: Single-section `General` mixed with literals ignores literals on text inputs,
    // while 4th-section `General` preserves them.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT("hi90","General:")"#, "hi90"),
        (1, r#"=TEXT("hi90",":General")"#, "hi90"),
        (2, r#"=TEXT("hi90","General,")"#, "hi90"),
        (3, r#"=TEXT("hi90",",General")"#, "hi90"),
        (4, r#"=TEXT("hi90","General""x"",")"#, "hi90"),
        (5, r#"=TEXT("hi90","General:.0m")"#, "hi90"),
        (6, r#"=TEXT("hi90","0;0;0;General:")"#, "hi90:"),
        (7, r#"=TEXT("hi90","0;0;0;General""x"",")"#, "hi90x,"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 6, formula),
            CellValue::Text(exp.to_string()),
            "P90-T07 row {r} {formula}"
        );
    }

    // P90-T09: Double-line box-drawing fill repeat (`*═0` @16 -> 9 fills).
    let filled = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(0.0),
        "*═0",
        16,
        false,
    )
    .unwrap();
    assert_eq!(filled.text, "═════════0");
}

#[test]
fn pass91_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "-0.001"),
        (2, "-0.5"),
        (3, "-12.5"),
        (4, "-1234.5"),
        (5, "0.0001"),
        (6, "0.5"),
        (7, "1"),
        (8, "-1"),
        (9, "1.25"),
        (10, "12.5"),
        (11, "123456.7"),
        (12, "45678.1234"),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P91-T01: Bare-digit interleaved/spaced comma sign-suppression & dot-grouping.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"3""x"",4""y"",5")"#, "3x,4y,5"),
        (1, r#"=TEXT(A2,"2\a,3\b,4")"#, "2a,3b,4"),
        (2, r#"=TEXT(A2,"3\ ,4\ ,5")"#, "3 ,4 ,5"),
        (3, r#"=TEXT(A2,"3_,4_,5")"#, "3 4 5"),
        (4, r#"=TEXT(A2,"3""a"",4")"#, "3a,4"),
        (5, r#"=TEXT(A3,"3, 4, 5")"#, "-3 4 5"),
        (6, r#"=TEXT(A3,"4, 5, 6, 7")"#, "-4 5 6 7"),
        (7, r#"=TEXT(A3,"3,""a""4,""b"".5")"#, "-3a4b1.5"),
        (8, r#"=TEXT(A5,"3,""a""4,""b"".5")"#, "-3a4b1235.5"),
        (9, r#"=TEXT(A5,"3,4""a"".5")"#, "-34a1,235.5"),
        (10, r#"=TEXT(A11,"3,4,.5")"#, "34.5"),
        (11, r#"=TEXT(A11,"3,.4,5")"#, "3.45"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P91-T01 row {r} {formula}"
        );
    }

    // P91-T02: Multiple `:.0{1,3}` subsecond segments around `General`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,":.0General:.0")"#, ":.00.5:.0"),
        (1, r#"=TEXT(A1,":.00General:.00")"#, ":.000.5:.00"),
        (2, r#"=TEXT(A13,":.0General:.0")"#, ":.88.099994492:.8"),
        (3, r#"=TEXT("hi91",":.0General:.0")"#, "hi91"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P91-T02 row {r} {formula}"
        );
    }

    // P91-T03a..e & P91-T06: Pure-literal post-literal dot/placeholder/splice/comma/DBNum.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"3/5""a"".0")"#, "3/5a.0"),
        (1, r#"=TEXT(A6,"3/5""a"",0.0")"#, "3/50000a,0.0"),
        (2, r#"=TEXT(A1,"3/5""q"".#")"#, "3/5q."),
        (3, r#"=TEXT(A1,"3/5""q"".?")"#, "3/5q. "),
        (4, r#"=TEXT(A1,"3/5""p"",#0")"#, "3/5p,00"),
        (5, r#"=TEXT(A1,"3/5""p"",?0")"#, "3/5p, 0"),
        (25, r#"=TEXT(A1,"3/5""p"",0?")"#, "3/5p,00"),
        (6, r#"=TEXT(A1,"3/5""q"",#")"#, "3/5q,0"),
        (7, r#"=TEXT(A1,"3/5""q"",?")"#, "3/5q, "),
        (8, r#"=TEXT(A1,"3/5""q"",0,0")"#, "3/5q,00"),
        (9, r#"=TEXT(A1,"3/5""p""0,1")"#, "3/5p01"),
        (10, r#"=TEXT(A1,"3/5""a"",16")"#, "3/56a,16"),
        (11, r#"=TEXT(A1,"3/5""a"",123")"#, "3/523a,123"),
        (12, r#"=TEXT(A1,"3/5""a"",16,0")"#, "3/560a,160"),
        (13, r#"=TEXT(A1,"3/5""a"",0,")"#, "3/5a,0"),
        (14, r#"=TEXT(A1,"3/5""q"",0,%%")"#, "3/5q,0%%"),
        (15, r#"=TEXT(A1,"3/5""a"",0""b""0,")"#, "3/5a,0b0"),
        (16, r#"=TEXT(A1,"3/5%0,")"#, "3/5%0"),
        (17, r#"=TEXT(A1,"[DBNum1][$-411]3/5""a"",0")"#, "3/五a,〇"),
        (18, r#"=TEXT(A1,"[DBNum2][$-411]3/5""a"",0")"#, "3/伍a,〇"),
        (19, r#"=TEXT(A1,"[DBNum3][$-411]3/5""a"",0")"#, "3/５a,０"),
        (
            20,
            r#"=TEXT(A1,"[DBNum1][$-411]3/5""a"",16")"#,
            "3/五六a,16",
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(exp.to_string()),
            "P91-T03/T06 row {r} {formula}"
        );
    }
    for (r, formula) in [
        (21u32, r#"=TEXT(A1,"3/5.,0")"#),
        (22, r#"=TEXT(A1,"3/5.,1")"#),
        (23, r#"=TEXT(A7,"3/5""a"",0,")"#),
        (24, r#"=TEXT(A11,"3/0000016")"#),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Error(ExcelError::Value),
            "P91-T03d/T08 reject row {r} {formula}"
        );
    }
    assert!(
        hms_excel_core::format::parser::parse_format("3/0000016").is_err(),
        "P91-T08 parse reject 3/0000016"
    );
    assert!(
        hms_excel_core::format::parser::parse_format("3/0000000").is_ok(),
        "P91-T08 parse accept 3/0000000"
    );

    // P91-T04: Mixed bare-digit fraction trailing-comma rules.
    match eval_cell(&mut wb, "Sheet1", 0, 4, r##"=TEXT(A7,"#. 3/5,")"##) {
        CellValue::Text(s) => assert_eq!(s.len(), 253, "#. 3/5, on 0.5 len"),
        other => panic!("expected 253-char text, got {other:?}"),
    }
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 4, r##"=TEXT(A1,"#. 3/5,")"##),
        CellValue::Error(ExcelError::Value)
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 4, r#"=TEXT(A7,"0 ""z"".3/5,")"#),
        CellValue::Error(ExcelError::Value)
    );
    match eval_cell(&mut wb, "Sheet1", 3, 4, r#"=TEXT(A7,"0 ""a"".3/5,,")"#) {
        CellValue::Text(s) => assert_eq!(s.len(), 250, "0 \"a\".3/5,, on 0.5 len"),
        other => panic!("expected 250-char text, got {other:?}"),
    }

    // P91-T05: Scientific bare-digit fraction comma & quoted-literal exponent.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0,3.4,5E+0")"#, "0,0003.45E+0"),
        (1, r#"=TEXT(A12,"0,3.4,5E+0")"#, "123.45E+4"),
        (2, r#"=TEXT(A12,"3,4.5,6E+0")"#, "3412.56E+4"),
        (3, r#"=TEXT(A6,"3,""a""4E+0")"#, "3a4E+1"),
        (4, r#"=TEXT(A12,"3,""a""4E+0")"#, "3a4E+1"),
        (5, r#"=TEXT(A1,"3,""a""4E+0")"#, "3a4E+0"),
        (6, r#"=TEXT(A12,"3,""a""4,""b""5E+0")"#, "3a4b5E+1"),
        (7, r#"=TEXT(A12,"3""x""E+0")"#, "3xE+1"),
        (8, r#"=TEXT(A12,"3E+0")"#, "3E+1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 5, formula),
            CellValue::Text(exp.to_string()),
            "P91-T05 row {r} {formula}"
        );
    }

    // P91-T07: `General` precision fitting when mixed with colon subsecond at width 8.
    for (fmt, exp) in [
        (":.00General", ":.000.5"),
        (":.000General", ":.0000.5"),
        ("General:.00[m]", "0:.00720"),
    ] {
        let out = hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(12.5),
            fmt,
            8,
            false,
        )
        .unwrap();
        assert_eq!(out.text, exp, "P91-T07 {fmt}");
    }
}

#[test]
fn pass92_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "-0.001"),
        (2, "-0.5"),
        (3, "-1234.5"),
        (4, "1000"),
        (5, "0.0001"),
        (6, "0.5"),
        (7, "12.5"),
        (8, "1"),
        (9, "1000000"),
        (10, "45678.1234"),
        (11, r#"="hi92""#),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P92-T01a & T01b
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"""3"",4")"#, "3,4"),
        (1, r#"=TEXT(A3,"""3"",4")"#, "-3,4"),
        (2, r#"=TEXT(A2,"3""a"",""4""")"#, "3a,4"),
        (3, r#"=TEXT(A3,"3""a"",""4""")"#, "-3a,4"),
        (4, r#"=TEXT(A2,"3,.""a""4")"#, "3.a4"),
        (5, r#"=TEXT(A3,"3,.""a""4")"#, "-31.a4"),
        (6, r#"=TEXT(A4,"3,.""a""4")"#, "-31235.a4"),
        (7, r#"=TEXT(A5,"3,.""a""4")"#, "31000.a4"),
        (8, r#"=TEXT(A3,"3,""4""")"#, "34"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P92-T01 row {r} {formula}"
        );
    }

    // P92-T02a & T02b
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,":.0General%")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            1,
            r#"=TEXT(A12,"General:.0%")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            2,
            r#"=TEXT(A1,":.0General.0")"#,
            CellValue::Text(":.00.5.0".to_string()),
        ),
        (
            3,
            r#"=TEXT(A11,":.0General.0")"#,
            CellValue::Text(":.88.099994492.8".to_string()),
        ),
        (
            4,
            r#"=TEXT(A12,":.0General.0")"#,
            CellValue::Text("hi92".to_string()),
        ),
        (
            5,
            r#"=TEXT(A1,":.0General.0000")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            6,
            r#"=TEXT(A12,"General.")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            7,
            r#"=TEXT(A1,"General.")"#,
            CellValue::Error(ExcelError::Value),
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            exp,
            "P92-T02 row {r} {formula}"
        );
    }

    // P92-T03a..h & P92-T05
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,"0 3/5""a"".0")"#,
            CellValue::Text("0".to_string()),
        ),
        (
            1,
            r#"=TEXT(A6,"0 3/5""a"".0")"#,
            CellValue::Text("0 3/50000a.0".to_string()),
        ),
        (
            2,
            r#"=TEXT(A8,"0 3/5""a"".0")"#,
            CellValue::Text("12 3/5a.0".to_string()),
        ),
        (
            3,
            r#"=TEXT(A1,"3/5""q"".##")"#,
            CellValue::Text("3/5q.".to_string()),
        ),
        (
            4,
            r#"=TEXT(A1,"3/5""a"".#0#")"#,
            CellValue::Text("3/5a.0".to_string()),
        ),
        (
            5,
            r#"=TEXT(A1,"3/5""a"".?0?")"#,
            CellValue::Text("3/5a. 0 ".to_string()),
        ),
        (
            6,
            r#"=TEXT(A1,"3/5""a"".00#??")"#,
            CellValue::Text("3/5a.0000 ".to_string()),
        ),
        (
            7,
            r#"=TEXT(A1,"3/5""a"".00a0#")"#,
            CellValue::Text("3/5a.00a00".to_string()),
        ),
        (
            8,
            r#"=TEXT(A1,"3/5""p"",#?0")"#,
            CellValue::Text("3/5p,0000".to_string()),
        ),
        (
            9,
            r#"=TEXT(A1,"3/5""p"",0?0")"#,
            CellValue::Text("3/5p,0000".to_string()),
        ),
        (
            10,
            r#"=TEXT(A1,"3/5""p"",0""b""?,0")"#,
            CellValue::Text("3/5p,0b000".to_string()),
        ),
        (
            11,
            r#"=TEXT(A1,"3/5""p"",000???0")"#,
            CellValue::Text("3/5p,0000000000".to_string()),
        ),
        (
            12,
            r#"=TEXT(A1,"3/5""p"",0?0??0")"#,
            CellValue::Text("3/5p,000000000".to_string()),
        ),
        (
            13,
            r#"=TEXT(A1,"3/5""a"",16.0")"#,
            CellValue::Text("3/56a,16.0".to_string()),
        ),
        (
            14,
            r#"=TEXT(A1,"3/5""a"",16.#")"#,
            CellValue::Text("3/56a,16.".to_string()),
        ),
        (
            15,
            r#"=TEXT(A10,"3/5""a"",16.0")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            16,
            r#"=TEXT(A6,"3/5""a"",123456")"#,
            CellValue::Text("3/50000a,123456".to_string()),
        ),
        (
            17,
            r#"=TEXT(A8,"3/5""a"",123456")"#,
            CellValue::Text("3/5a,123456".to_string()),
        ),
        (
            18,
            r#"=TEXT(A1,"3/5""a"".,0")"#,
            CellValue::Text("3/5a.0".to_string()),
        ),
        (
            19,
            r#"=TEXT(A1,"3/5""a"".,#")"#,
            CellValue::Text("3/5a.".to_string()),
        ),
        (
            20,
            r#"=TEXT(A1,"3/5""a"".,?")"#,
            CellValue::Text("3/5a. ".to_string()),
        ),
        (
            21,
            r#"=TEXT(A1,"3/5""a"".,1")"#,
            CellValue::Text("3/5a.1".to_string()),
        ),
        (
            22,
            r#"=TEXT(A10,"3/5""a"".,1")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            23,
            r#"=TEXT(A1,"3/5""a"".,a")"#,
            CellValue::Text("3/5a.a".to_string()),
        ),
        (
            24,
            r#"=TEXT(A6,"3/5""a"".,a")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            25,
            r#"=TEXT(A6,"3/5""a"".")"#,
            CellValue::Text("3/50000a.".to_string()),
        ),
        (
            26,
            r#"=TEXT(A10,"3/5""a"".")"#,
            CellValue::Text("3/5a.".to_string()),
        ),
        (
            27,
            r#"=TEXT(A1,"3/99999")"#,
            CellValue::Text("3/9".to_string()),
        ),
        (
            28,
            r#"=TEXT(A6,"3/99999")"#,
            CellValue::Text("3/99999".to_string()),
        ),
        (
            29,
            r#"=TEXT(A8,"3/99999")"#,
            CellValue::Text("3/9".to_string()),
        ),
        (
            30,
            r#"=TEXT(A1,"3/65535")"#,
            CellValue::Text("3/6".to_string()),
        ),
        (
            31,
            r#"=TEXT(A6,"3/65535")"#,
            CellValue::Text("3/6".to_string()),
        ),
        (
            32,
            r#"=TEXT(A7,"3/5""a"",0.0,")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            33,
            r#"=TEXT(A7,"3/5""a"".0,")"#,
            CellValue::Error(ExcelError::Value),
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            exp,
            "P92-T03/T05 row {r} {formula}"
        );
    }
    for bad in ["3/5.a", "3/5.a0", "3/5.,a", "3/5,.a"] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P92-T03g parse reject {bad}"
        );
    }

    // P92-T04: Scientific bare-digit quoted literal before comma + `E+0`
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"3""x"",E+0")"#, "3x,E+0"),
        (1, r#"=TEXT(A9,"3""x"",E+0")"#, "3x,E+1"),
        (2, r#"=TEXT(A9,"3""x"",,E+0")"#, "3x,E+1"),
        (3, r#"=TEXT(A9,"3,E+0")"#, "3E+1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Text(exp.to_string()),
            "P92-T04 row {r} {formula}"
        );
    }

    // P92-T06: `General` + colon subsecond width fitting
    for (v, fmt, w, exp) in [
        (12.5, ":.0General:.0", 6, ":.00:.0"),
        (12.5, ":.0General:.0", 8, ":.00.5:.0"),
        (45678.1234, ":.0General:.0", 12, ":.88.09999:.8"),
        (45678.1234, ":.0General:.0", 16, ":.88.099994492:.8"),
        (12.5, ":.00General:.00", 8, ":.000:.00"),
        (12.5, ":.00General:.00", 10, ":.000.5:.00"),
        (45678.1234, ":.00General:.00", 16, ":.7676.499994:.76"),
        (12.5, ":.0mGeneral:.0", 8, ":.000:.0"),
        (0.5, ":.0mGeneral:.0", 8, ":.001:.0"),
        (12.5, ":.0[h]General:.0", 8, ":.0120:.0"),
        (45678.1234, ":.000General", 6, "######"),
        (12.5, ":.0General:.0:.0", 8, ":.00:.0:.0"),
    ] {
        let out =
            hms_excel_core::format::format_cell_display_value(&CellValue::Number(v), fmt, w, false)
                .unwrap();
        assert_eq!(out.text, exp, "P92-T06 {fmt} v={v} w={w}");
    }
}

#[test]
fn pass93_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "-0.001"),
        (2, "-0.5"),
        (3, "-1234.5"),
        (4, "0.0001"),
        (5, "0.5"),
        (6, "12.5"),
        (7, "1000000"),
        (8, "45678.1234"),
        (9, r#"="hi93""#),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P93-T01a & T01b
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A2,"""3"",""4""")"#, "-3,4"),
        (1, r#"=TEXT(A2,"""3"",""4"",""5""")"#, "-3,4,5"),
        (2, r#"=TEXT(A2,"""3""_,""4""")"#, "-3 4"),
        (3, r#"=TEXT(A2,"""0"",4")"#, "0,4"),
        (4, r#"=TEXT(A2,"3""a"",")"#, "3a,"),
        (5, r#"=TEXT(A2,"3""a"",,")"#, "3a,"),
        (6, r#"=TEXT(A4,"3,._x4")"#, "-31235. 4"),
        (7, r#"=TEXT(A4,"3,.*x4")"#, "-31235.4"),
        (8, r#"=TEXT(A4,"3,4.,""a""5")"#, "-341,235.a5"),
        (9, r#"=TEXT(A4,"3,""a""4.,""b""5")"#, "-3a41235.b5"),
        (10, r#"=TEXT(A3,"0,.""a""0")"#, "-0.a5"),
        (11, r#"=TEXT(A3,"3,.""a""0")"#, "-3.a5"),
        (12, r#"=TEXT(A3,"3,.""a""?")"#, "-3.a5"),
        (13, r#"=TEXT(A4,"3,4,.5""a""")"#, "-341.5a"),
        (14, r#"=TEXT(A3,"3,4,.5""a""")"#, "34.5a"),
        (15, r#"=TEXT(A4,"3,4,.5""a""6")"#, "-341,235.5a6"),
        (16, r#"=TEXT(A2,"""3""_,4")"#, "3 4"),
        (17, r#"=TEXT(A2,"3_,""4""")"#, "3 4"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P93-T01 row {r} {formula}"
        );
    }

    // P93-T02a & T02b
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,"1:.0General")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            1,
            r#"=TEXT(A10,"1:.0General")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            2,
            r#"=TEXT(A1,":.0General.0.0")"#,
            CellValue::Text(":.00.5.0.0".to_string()),
        ),
        (
            3,
            r#"=TEXT(A1,"General:.0.0")"#,
            CellValue::Text("0.5:.0.0".to_string()),
        ),
        (
            4,
            r#"=TEXT(A5,"General:.0.0")"#,
            CellValue::Text("6.9:.6.6".to_string()),
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            exp,
            "P93-T02 row {r} {formula}"
        );
    }

    // P93-T03a..h
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A5,"0 3/5""a"".,0")"#,
            CellValue::Text("0 3/50000a.0".to_string()),
        ),
        (
            1,
            r#"=TEXT(A5,"0 3/5""a"".,,0")"#,
            CellValue::Text("0 3/50000a.0".to_string()),
        ),
        (
            2,
            r#"=TEXT(A1,"0 3/5""a"".?")"#,
            CellValue::Text("0   ".to_string()),
        ),
        (
            3,
            r#"=TEXT(A1,"? 3/5""a"".##")"#,
            CellValue::Text("0      ".to_string()),
        ),
        (
            4,
            r#"=TEXT(A5,"? 3/5""a"".##")"#,
            CellValue::Text("  3/5a0000.".to_string()),
        ),
        (
            5,
            r#"=TEXT(A1,"3/5""a"".##00#")"#,
            CellValue::Text("3/5a.00".to_string()),
        ),
        (
            6,
            r#"=TEXT(A1,"3/5""a"".###00#")"#,
            CellValue::Text("3/5a.000".to_string()),
        ),
        (
            7,
            r#"=TEXT(A1,"3/5""a"".??00?")"#,
            CellValue::Text("3/5a.  00 ".to_string()),
        ),
        (
            8,
            r#"=TEXT(A1,"3/5""p"",0??0.0#?0")"#,
            CellValue::Text("3/5p,00 00.0000".to_string()),
        ),
        (
            9,
            r#"=TEXT(A1,"3/5""p"",0?0.0#?0")"#,
            CellValue::Text("3/5p,0000.00 0".to_string()),
        ),
        (
            10,
            r#"=TEXT(A1,"3/5""a"".,,0")"#,
            CellValue::Text("3/5a.0".to_string()),
        ),
        (
            11,
            r#"=TEXT(A1,"3/5""a"",16.,,0")"#,
            CellValue::Text("3/56a,16.0".to_string()),
        ),
        (
            12,
            r#"=TEXT(A1,"3/5""a"".,12")"#,
            CellValue::Text("3/5a.12".to_string()),
        ),
        (
            13,
            r#"=TEXT(A1,"3/5""a"".16")"#,
            CellValue::Text("3/5a.16".to_string()),
        ),
        (
            14,
            r#"=TEXT(A5,"3/5""a"".,a0")"#,
            CellValue::Text("3/50000a.a0".to_string()),
        ),
        (
            15,
            r#"=TEXT(A1,"3/5:.a")"#,
            CellValue::Text("3/5:.a".to_string()),
        ),
        (
            16,
            r#"=TEXT(A5,"3/5:.""a""")"#,
            CellValue::Text("3/5:.a".to_string()),
        ),
        (
            17,
            r#"=TEXT(A1,"0 3/5""a"".#a?")"#,
            CellValue::Text("0  ".to_string()),
        ),
        (
            18,
            r#"=TEXT(A8,"0 3/5""a"".#a?")"#,
            CellValue::Text("1000000  ".to_string()),
        ),
        (
            19,
            r#"=TEXT(A1,"0 3/5""ab"".?a?")"#,
            CellValue::Text("0      ".to_string()),
        ),
        (
            20,
            r#"=TEXT(A1,"0 3/5""a"".0#?##")"#,
            CellValue::Text("0  ".to_string()),
        ),
        (
            21,
            r#"=TEXT(A1,"0 3/5""a"".a#a?")"#,
            CellValue::Text("0  ".to_string()),
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            exp,
            "P93-T03 row {r} {formula}"
        );
    }
    for bad in [r#"3/5."a""#, r#"3/5."a"0"#, r#"3/5,."a""#, r#"3/5.:"a""#] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P93-T03h reject {bad}"
        );
    }

    // P93-T04a & T04b
    for (r, formula, exp) in [
        (
            0u32,
            r#"=TEXT(A1,"""3"",E+0")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            1,
            r#"=TEXT(A1,"""3""""x"",E+0")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            2,
            r#"=TEXT(A1,"""3"",""4"",E+0")"#,
            CellValue::Error(ExcelError::Value),
        ),
        (
            3,
            r#"=TEXT(A1,"3 ,E+0")"#,
            CellValue::Text("3 ,E+0".to_string()),
        ),
        (
            4,
            r#"=TEXT(A1,"3 ,,E+0")"#,
            CellValue::Text("3 ,E+0".to_string()),
        ),
        (
            5,
            r#"=TEXT(A1,"3 ,""x"",E+0")"#,
            CellValue::Text("3 ,x,E+0".to_string()),
        ),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            exp,
            "P93-T04 row {r} {formula}"
        );
    }

    // P93-T05: No partial `:.7##.760` corruption & exact token widths
    for (v, fmt, w, exp) in [
        (45678.1234, ":.0General.000", 9, ":.7760.760"),
        (45678.1234, ":.0General:.000", 9, "#########"),
        (45678.1234, ":.0General.0", 12, ":.88.099994.8"),
        (45678.1234, ":.0General.0", 14, ":.88.09999449.8"),
        (12.5, ":.0yyyyGeneral:.0", 10, ":.019000:.0"),
        (45678.1234, ":.0yyyyGeneral:.0", 14, ":.820258.1:.8"),
        (12.5, ":.0mmmGeneral:.0", 10, ":.0Jan0:.0"),
        (12.5, ":.0sGeneral:.0", 9, ":.000.5:.0"),
        (12.5, "[$-409]:.0General.0", 9, ":.00.5.0"),
    ] {
        let out =
            hms_excel_core::format::format_cell_display_value(&CellValue::Number(v), fmt, w, false)
                .unwrap();
        assert_eq!(out.text, exp, "P93-T05 {fmt} v={v} w={w}");
    }
}

#[test]
fn pass94_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "-0.001"),
        (2, "-0.49"),
        (3, "0.2"),
        (4, "0.5"),
        (5, "12.5"),
        (6, "-12.5"),
        (7, "45678.1234"),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P94-T01: Pure-literal SkipWidth(_) + unquoted bare digit 1..=9 suppresses `-` on zero
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A3,"_,3")"#, " 3"),
        (1, r#"=TEXT(A2,"3_,")"#, "3 "),
        (2, r#"=TEXT(A2,"3_,a")"#, "3 a"),
        (3, r#"=TEXT(A2,"3_a4")"#, "3 4"),
        (4, r#"=TEXT(A2,"3_ 4")"#, "3 4"),
        (5, r#"=TEXT(A2,"""a""_,""b""")"#, "-a b"),
        (6, r#"=TEXT(A2,"""3""_,""4""")"#, "-3 4"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P94-T01 row {r} {formula}"
        );
    }

    // P94-T02a..d: Mixed-fraction tail `.1?`, pre/post-dot `?`/`#`/`0`, `?` whole/num, UTF-16 widths
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A4,"0 3/5""a"".1?")"#, "0    "),
        (1, r#"=TEXT(A5,"0 3/5""a"".1?")"#, "1    "),
        (2, r#"=TEXT(A6,"0 3/5""a"".1?")"#, "13    "),
        (3, r#"=TEXT(A4,"0 3/5""a""?.#")"#, "0 3/5a .0"),
        (4, r#"=TEXT(A1,"0 3/5""a""?.#")"#, "0    "),
        (5, r#"=TEXT(A4,"0 3/5""a""0.?0")"#, "0 3/5a0.00"),
        (6, r#"=TEXT(A4,"0 3/5""a""0.?")"#, "0 3/5a0.0"),
        (7, r##"=TEXT(A4,"0 3/5""a""#.?")"##, "0 3/5a0.0"),
        (8, r#"=TEXT(A4,"0 3/5""a""0.0?")"#, "0 3/5a0.0 "),
        (9, r#"=TEXT(A4,"0 3/5""a""0.#?")"#, "0 3/5a0.0 "),
        (10, r#"=TEXT(A4,"0 3/5""a"".0.?")"#, "0 3/5a.0.0"),
        (11, r#"=TEXT(A4,"? 3/10""a"".?")"#, "  3/1 a.0"),
        (12, r#"=TEXT(A4,"0 ?/10""a"".?")"#, "0 1/1 a.0"),
        (13, r#"=TEXT(A1,"0 3/5""𠁈"".?")"#, "0    "),
        (14, r#"=TEXT(A1,"0 3/5""a""._𠁈?")"#, "0     "),
        (15, r#"=TEXT(A4,"0 3/5""a""..?")"#, "0 3/5a.. "),
        (16, r#"=TEXT(A4,"0 3/5""a"".12?")"#, "0 3/5a.12 "),
        (17, r#"=TEXT(A4,"0 3/5""a"".99?")"#, "0 3/58a.99 "),
        (18, r#"=TEXT(A4,"0 3/5""a"".a12?")"#, "0 3/52a.a12 "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P94-T02 row {r} {formula}"
        );
    }

    // P94-T03a..d: `:General.` / `General:.`, `1:.General`, `:.0General1`, `:.0General/`
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 0, 3, r#"=TEXT(A1,":General.")"#),
        CellValue::Text(":0.".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 1, 3, r#"=TEXT(A1,"General:.")"#),
        CellValue::Text("0:.".to_string())
    );
    assert_eq!(
        eval_cell(&mut wb, "Sheet1", 2, 3, r#"=TEXT(A1,":.0General/")"#),
        CellValue::Text(":.00.5/".to_string())
    );
    for bad in [
        "1:.General",
        ":.0General1",
        ":.0General 1",
        ":.0General,1",
        r#":.0General"a"1"#,
    ] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P94-T03 reject {bad}"
        );
    }

    // P94-T04a..b: Locale-aware `[$-0411]mmm` and `bbbb`/`e` inside `:.0General` width calc
    for (v, fmt, w, exp) in [
        (45678.1234, ":.0General[$-0411]mmm", 11, ":.88.099991"),
        (45678.1234, ":.0General[$-0411]mmm", 12, ":.88.0999941"),
        (45678.1234, ":.0General bbbb", 16, ":.88.0999945 2568"),
        (45678.1234, ":.0General e", 16, ":.88.0999945 2025"),
    ] {
        let out =
            hms_excel_core::format::format_cell_display_value(&CellValue::Number(v), fmt, w, false)
                .unwrap();
        assert_eq!(out.text, exp, "P94-T04 {fmt} v={v} w={w}");
    }

    // P94-T05: Scientific `0E+0.0` preserves literal `.` inside exponent span
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0E+0.0")"#, "0E+0.0"),
        (1, r#"=TEXT(A7,"0E+0.0")"#, "-1E+1.0"),
        (2, r#"=TEXT(A6,"0E+0.0")"#, "1E+1.0"),
        (3, r#"=TEXT(A8,"0E+0.0")"#, "5E+4.0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 4, formula),
            CellValue::Text(exp.to_string()),
            "P94-T05 row {r} {formula}"
        );
    }
}

#[test]
fn pass95_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "0.2"),
        (2, "0.99"),
        (3, "9.999"),
        (4, "12.5"),
        (5, "50"),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P95-T01: 4th-section text-only rejects bare ASCII digits 1..=9
    for bad in ["3_a4;5_b6;7_c8;9_d1", "a;b;c;9", "a;b;c;3,4", "a;b;c;3_x"] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P95-T01 reject {bad}"
        );
    }

    // P95-T02a..d: Leading-zero tail at 0.99, multi-dot literal digits, multi-dot `?`, pre-dot runs
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A3,"0 3/5""a"".01?")"#, "0 3/500a.010"),
        (1, r#"=TEXT(A2,"0 3/5""a"".12.34?")"#, "0 3/50a.12.34 "),
        (2, r#"=TEXT(A2,"0 3/5""a"".0..0?")"#, "0 3/5a.0..0 "),
        (3, r#"=TEXT(A2,"0 3/5""a"".?0.?")"#, "0 3/5a. 0. "),
        (4, r#"=TEXT(A2,"0 3/5""a""?.?.?")"#, "0 3/5a .0. "),
        (5, r#"=TEXT(A2,"0 3/5""a"".0..?")"#, "0 3/5a.0..0"),
        (6, r#"=TEXT(A1,"0 3/5""a""00?.#")"#, "0   "),
        (7, r#"=TEXT(A2,"0 3/5""a""00?.#")"#, "0 3/5a000.0"),
        (8, r#"=TEXT(A1,"0 3/5""a""?#?.#")"#, "0      "),
        (9, r#"=TEXT(A2,"0 3/5""a""?#?.#")"#, "0 3/5a 00.0"),
        (10, r#"=TEXT(A2,"0 3/5""a""0#?.#")"#, "0 3/5a000.0"),
        (11, r#"=TEXT(A2,"0 3/5""a""00.?#")"#, "0 3/5a00.00"),
        (12, r#"=TEXT(A2,"0 3/5""a""00.0?")"#, "0 3/5a00.00"),
        (13, r#"=TEXT(A2,"0 3/5""a""00.#?")"#, "0 3/5a00.00"),
        (14, r#"=TEXT(A2,"0 3/5""a""00??.#")"#, "0 3/5a0000."),
        (15, r#"=TEXT(A2,"0 3/5""a""?.?.?.?")"#, "0 3/5a .0. .0"),
        (16, r#"=TEXT(A2,"0 3/5""a"".1""b""2?")"#, "0      "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P95-T02 row {r} {formula}"
        );
    }

    // P95-T03a/b: Bare digits in colon+General reject; format_general_mixed preserves Slash
    for bad in [
        "General:1.",
        "1:General/",
        "1:General",
        "General:1",
        ":1General.",
    ] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P95-T03a reject {bad}"
        );
    }
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"General:/")"#, "0:/"),
        (1, r#"=TEXT(A1,":General/")"#, ":0/"),
        (2, r#"=TEXT(A1,"General:a/")"#, "0:a/"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P95-T03b row {r} {formula}"
        );
    }

    // P95-T04a..d: Multi-E+, 0E+,, digitless mantissa, 0E+0.,0, 3E+0.0 carry, 0.0.0E+0
    for bad in ["0E+0.0E+0", "0E+.0E+0", "0E+0E-0", "0E+,", r#""a",E+0"#] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P95-T04 reject {bad}"
        );
    }
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0E+0.,0")"#, "0E+0.0"),
        (1, r#"=TEXT(A4,"3E+0.0")"#, "3E+2.0"),
        (2, r#"=TEXT(A6,"3E+0.0")"#, "3E+3.0"),
        (3, r#"=TEXT(A5,"0.0.0E+0")"#, "1.2.5E+1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 3, formula),
            CellValue::Text(exp.to_string()),
            "P95-T04 row {r} {formula}"
        );
    }
}

#[test]
fn pass96_remediation_parity() {
    let mut wb = Workbook::new();
    for (r, val) in [
        (0u32, "0"),
        (1, "0.05"),
        (2, "0.2"),
        (3, "0.5"),
        (4, "0.99"),
        (5, "12.5"),
    ] {
        eval_cell(&mut wb, "Sheet1", r, 0, val);
    }

    // P96-T01a/b/c/d: post-slash separators, bad comma/dot rejects, lit-digit tails
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0 2/5 .001?")"#, "0  "),
        (1, r#"=TEXT(A3,"0 2/5 .001?")"#, "0 2/5 .0010"),
        (2, r#"=TEXT(A3,"0 2/5_k.01?")"#, "0 2/5 .010"),
        (3, r#"=TEXT(A3,"0 2/5*k.01?")"#, "0 2/5.010"),
        (4, r#"=TEXT(A2,"0 3/5""a"".01""b""2?")"#, "0    "),
        (5, r#"=TEXT(A4,"0 3/5""a"".01""b""2?")"#, "0 3/5a.01b20"),
        (6, r#"=TEXT(A2,"0 3/5""a"".01.23.4?")"#, "0       "),
        (7, r#"=TEXT(A4,"0 3/5""a"".01.23.4?")"#, "1       "),
        (8, r#"=TEXT(A5,"0 2/5""z"".1""q""0?")"#, "0 2/500z.1q00"),
        (9, r#"=TEXT(A2,"0 3/5""a"".12,34?")"#, "0 3/50a.1234 "),
        (10, r#"=TEXT(A3,"0 3/5""a"".1,2?")"#, "0 3/5a.12 "),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P96-T01 row {r} {formula}"
        );
    }
    for bad in [
        r#"0 2/5,.1"q"0?"#,
        r#"0 2/5..1"q"0?"#,
        "0E+0/1",
        "0.0E+,",
        r#"0E+"a","#,
        "0E+",
        "0E-",
        "0.0E+",
        "0.0E-",
        "1E+",
        "0E+0;0.0E+,",
    ] {
        assert!(
            hms_excel_core::format::parser::parse_format(bad).is_err(),
            "P96 reject {bad}"
        );
    }

    // P96-T02a/b/c/e: scientific pre-exp dot, multi-dot comma, dot-only mantissa, trailing ,,
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(A1,"0E+.,0")"#, "0E+0.0"),
        (1, r#"=TEXT(A1,"0E+.,a0")"#, "0E+0.a0"),
        (2, r#"=TEXT(A1,"0E+.a,0")"#, "0E+0.a,0"),
        (3, r#"=TEXT(A1,"0.0.,0E+0")"#, "0.0.0E+0"),
        (4, r#"=TEXT(A1,"0.0.,,0E+0")"#, "0.0.0E+0"),
        (5, r#"=TEXT(A6,"0.0""a"".,0E+0")"#, "1.2a.5E+1"),
        (6, r#"=TEXT(A1,".E+0")"#, ".E+0"),
        (7, r#"=TEXT(A6,".E+0")"#, ".E+1"),
        (8, r#"=TEXT(A1,"0E+0.a,,0")"#, "0E+0.a,0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P96-T02 row {r} {formula}"
        );
    }

    // P96-T04: hidden denominator tail preserves FillRepeat at val=0 (lone 0xD83D is 8px vs paired 13px)
    let fill_out = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(0.0),
        r#"0 3/5"a"*🚀00?.#"#,
        12,
        false,
    )
    .unwrap();
    let expected_fill_u16: Vec<u16> = {
        let mut v = vec![b'0' as u16, b' ' as u16];
        v.extend(std::iter::repeat_n(0xD83Du16, 8));
        v.extend([b' ' as u16, b' ' as u16]);
        v
    };
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&fill_out.text),
        expected_fill_u16,
        "P96-T04 unexpected fill_out: {:?}",
        fill_out.text
    );

    // P96-T01c/d residual: post-dot literal with embedded space + multi-dot leading-zero sum >= 10
    for (r, formula, exp) in [
        (10u32, r#"=TEXT(0.2,"0 3/5""a"".01 2?")"#, "0    "),
        (11, r#"=TEXT(0.05,"0 3/5""a"".001 9?")"#, "0    "),
        (12, r#"=TEXT(0.2,"0 3/5""a"".001 9?")"#, "0 3/5a.001 90"),
        (13, r#"=TEXT(0.2,"0 3/5""a"".01.2?")"#, "0 3/5a.01.20"),
        (14, r#"=TEXT(0.2,"0 3/5""a"".01.23.4?")"#, "0       "),
        (15, r#"=TEXT(0.0001,"3/5""a"".16,0")"#, "3/5a.160"),
        (16, r#"=TEXT(0.0001,"3/5""a"".16""x""0")"#, "3/50000a.16x0"),
        (17, r#"=TEXT(0.0001,"3/5""a"".16.0")"#, "3/5a.16.0"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P96-T01 residual row {r} {formula}"
        );
    }

    // P96-T05: format_general_mixed rounds dynamically to narrow col_width_chars, overflows to '#',
    // and keeps FillRepeat/non-BMP UTF-16 lengths exact.
    for (val, fmt, w, exp) in [
        (12.5, "General:/", 4, "13:/"),
        (12.5, r#"General:"1""#, 4, "13:1"),
        (12.5, r#""1":General"#, 4, "1:13"),
        (12.5, "General[$-0411]:/", 4, "13:/"),
        (-12.5, "General:/", 4, "####"),
    ] {
        let out = hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(val),
            fmt,
            w,
            false,
        )
        .unwrap();
        assert_eq!(out.text, exp, "P96-T05 {val} {fmt} w={w}");
    }
    let out_rocket = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(12.5),
        "General:*🚀/",
        8,
        false,
    )
    .unwrap();
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_rocket.text),
        "12.5:🚀/".encode_utf16().collect::<Vec<u16>>(),
        "P96-T05 General:*🚀/ w=8"
    );
    let out_extb = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(12.5),
        "General:_\u{20048}/",
        12,
        false,
    )
    .unwrap();
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_extb.text),
        vec![
            b'1' as u16,
            b'2' as u16,
            b'.' as u16,
            b'5' as u16,
            b':' as u16,
            b' ' as u16,
            0xDC48u16,
            b'/' as u16,
        ],
        "P96-T05 General:_𠁈/"
    );
}

#[test]
fn pass97_remediation_parity() {
    let mut wb = Workbook::new();

    // P97-T01: Canonical post-token `[Color]` / `[ColorN]` accepted (`xl/styles.xml` parity).
    for (fmt, val, exp_text) in [
        ("0[Red]", 12.5, "13"),
        ("0.0[Blue]", 12.5, "12.5"),
        ("0[Green];-0[Red]", 12.5, "13"),
        ("0[Color3]", 12.5, "13"),
        ("0[Color3]0", 12.5, "13"),
        (r#"0"a"[Red]"#, 12.5, "13a"),
        ("#[Red]", 12.5, "13"),
        ("0[Red]0", 12.5, "13"),
    ] {
        let out = hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(val),
            fmt,
            12,
            false,
        )
        .unwrap();
        assert_eq!(out.text, exp_text, "P97-T01 {fmt}");
    }
    assert!(hms_excel_core::format::parser::parse_format("[Red][Blue]0").is_err());
    assert!(hms_excel_core::format::parser::parse_format("0[Red][Blue]").is_err());

    // P97-T02a/b/c/d/e/f: mixed-fraction post-dot parsing, `,.0` / `.,` non-zero error, trailing `?`,
    // `,`-chained base-10 tail (`23`), trailing `DigitZero` (`20`), `.1,0"b"2?` (`2`), `,1.2,0` (`3`).
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(0,"0 3/5""a"".01..2?")"#, "0     "),
        (1, r#"=TEXT(0.05,"0 3/5""a"".01..2?")"#, "0 3/50a.01..20"),
        (2, r#"=TEXT(0,"0 3/5""a"",.1.2,0")"#, "0"),
        (3, r#"=TEXT(0.2,"0 3/5""a"",.1.2,0")"#, "0 3/5a,.1.20"),
        (4, r#"=TEXT(0,"3/5""a"".16,.0")"#, "3/5a.16.0"),
        (5, r#"=TEXT(0.05,"3/5""a"".16,.0")"#, "#VALUE!"),
        (6, r#"=TEXT(0,"0 3/5""a"".16,.0")"#, "0"),
        (7, r#"=TEXT(0.05,"0 3/5""a"".16,.0")"#, "#VALUE!"),
        (8, r#"=TEXT(0,"3/5""a"".001.23.4.5?")"#, "3/5a.001.23.4.50"),
        (9, r#"=TEXT(0,"3/5""a"".01,2.3?")"#, "3/5a.012.30"),
        (10, r#"=TEXT(0,"3/5""a"".01..2?")"#, "3/5a.01..20"),
        (11, r#"=TEXT(0,"3/5""a"".01.9?")"#, "3/5a.01.90"),
        (12, r#"=TEXT(0,"3/5""a"".09.1?")"#, "3/5a.09.10"),
        (13, r#"=TEXT(0.05,"0 3/5""a"".01 2,3?")"#, "0 3/53a.01 230"),
        (
            14,
            r#"=TEXT(0.05,"0 3/5""a"".001""b""20")"#,
            "0 3/50a.001b20",
        ),
        (15, r#"=TEXT(0.5,"0 3/5""a"".1,0""b""2?")"#, "0 3/5a.10b20"),
        (16, r#"=TEXT(0.2,"0 3/5""a"",1.2,0")"#, "0 3/5a,1.20"),
        (17, r#"=TEXT(0.2,"0 3/5""a"",,1.2,0")"#, "0 3/5a,1.20"),
        (18, r#"=TEXT(0,"0 3/5""a"".,")"#, "0a."),
        (19, r#"=TEXT(12.5,"0 3/5""a"".,")"#, "#VALUE!"),
    ] {
        let got = eval_cell(&mut wb, "Sheet1", r, 0, formula);
        if exp == "#VALUE!" {
            assert_eq!(
                got,
                CellValue::Error(ExcelError::Value),
                "P97-T02 row {r} {formula}"
            );
        } else {
            assert_eq!(
                got,
                CellValue::Text(exp.to_string()),
                "P97-T02 row {r} {formula}"
            );
        }
    }

    // P97-T03: scientific `,.E+0` leading comma & `0E+.,`
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(0,",.E+0")"#, ",.E+0"),
        (1, r#"=TEXT(12.5,",.E+0")"#, ",.E+1"),
        (2, r#"=TEXT(12.5,"0E+.,")"#, "1E+1."),
        (3, r#"=TEXT(12.5,"0.0E+.,")"#, "1.3E+1."),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P97-T03 row {r} {formula}"
        );
    }

    // P97-T04: hidden-tail FillRepeat overflow & pre-/post-fill space placement
    for (fmt, w, exp) in [
        (r#"0 3/5"a".*x0"#, 1, "0"),
        (r#"0 3/5"a".*x0"#, 2, "##"),
        (r#"0 3/5"a".*x0"#, 8, "########"),
        (r#"0 3/5"a".*x#"#, 2, "##"),
        (r#"0 3/5"a".*x?"#, 4, "0  x "),
        (r#"0 3/5"a".*x?"#, 8, "0  xxxxx "),
    ] {
        let out = hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(0.0),
            fmt,
            w,
            false,
        )
        .unwrap();
        assert_eq!(out.text, exp, "P97-T04 {fmt} w={w}");
    }
    let out_dot_rocket = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(0.0),
        r#"0 3/5"a".*🚀00?.#"#,
        12,
        false,
    )
    .unwrap();
    let exp_dot_rocket: Vec<u16> = {
        let mut v = vec![b'0' as u16, b' ' as u16, b' ' as u16];
        v.extend(std::iter::repeat_n(0xD83Du16, 8));
        v.push(b' ' as u16);
        v
    };
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_dot_rocket.text),
        exp_dot_rocket,
        "P97-T04 .*🚀00?.# w=12"
    );

    // P97-T05a/b: General mixed sign suppression & scientific at w>=8 + rounding with `*` fill
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(-f64::MIN_POSITIVE),
            "General:/",
            4,
            false,
        )
        .unwrap()
        .text,
        "0:/"
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(-f64::MIN_POSITIVE),
            "General:/",
            8,
            false,
        )
        .unwrap()
        .text,
        "-2E-308:/"
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(-f64::MIN_POSITIVE),
            "General:/",
            3,
            false,
        )
        .unwrap()
        .text,
        "###"
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(-12.5),
            "General:/",
            3,
            false,
        )
        .unwrap()
        .text,
        "0:/"
    );
    let out_fill_gen8 = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(12.5),
        "General:_\u{20048}*🚀/",
        8,
        false,
    )
    .unwrap();
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_fill_gen8.text),
        vec![
            b'1' as u16,
            b'3' as u16,
            b':' as u16,
            b' ' as u16,
            0xDC48u16,
            0xD83Du16,
            0xDE80u16,
            b'/' as u16,
        ],
        "P97-T05b General:_𠁈*🚀/ w=8"
    );
    let out_fill_gen = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(12.5),
        "General:_\u{20048}*🚀/",
        7,
        false,
    )
    .unwrap();
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_fill_gen.text),
        vec![
            b'1' as u16,
            b'3' as u16,
            b':' as u16,
            b' ' as u16,
            0xDC48u16,
            0xDE80u16,
            b'/' as u16,
        ],
        "P97-T05b General:_𠁈*🚀/ w=7"
    );

    // P97-T06: empty condition brackets default to 0
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(12.5,"[>=]")"#, "12.5"),
        (1, r#"=TEXT(0,"[=]")"#, "0"),
        (2, r#"=TEXT(-5,"[<>]")"#, "-5"),
        (3, r#"=TEXT(12.5,"[<>]")"#, "12.5"),
        (4, r#"=TEXT(0,"[<>]0;1")"#, "1"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 2, formula),
            CellValue::Text(exp.to_string()),
            "P97-T06 row {r} {formula}"
        );
    }
}

#[test]
fn pass98_remediation_parity() {
    let mut wb = Workbook::new();

    // P98-T01a/b: condition-only empty sections preserve minus, `0[>=]` / `[>=abc]0` fallback to abs,
    // `[=]0;1` at `-0.001` emits `"1"`, non-numeric condition operand parses as `0.0`.
    for (r, formula, exp) in [
        (0u32, r#"=TEXT(-12.5,"[<]")"#, "-12.5"),
        (1, r#"=TEXT(-12.5,"[<-1]")"#, "-12.5"),
        (2, r#"=TEXT(-12.5,"[<-0]")"#, "-12.5"),
        (3, r#"=TEXT(-0.5,"[=-.5]")"#, "-0.5"),
        (4, r#"=TEXT(-12.5,"0[>=]")"#, "12.5"),
        (5, r#"=TEXT(-0.001,"[=]0;1")"#, "1"),
        (6, r#"=TEXT(-1.0,"[=]0;1")"#, "-1"),
        (11, r#"=TEXT(-0.01,"[=0]0.0;0.00")"#, "-0.01"),
        (12, r#"=TEXT(-0.001,"[=0]0.0;0.00")"#, "0.00"),
        (13, r#"=TEXT(-0.4,"[=]0;1")"#, "1"),
        (14, r#"=TEXT(-0.5,"[=]0;1")"#, "-1"),
        (15, r#"=TEXT(-0.04,"[=0]0.0;1.0")"#, "1.0"),
        (16, r#"=TEXT(-0.05,"[=0]0.0;1.0")"#, "-1.1"),
        (7, r#"=TEXT(12.5,"[>=abc]0")"#, "13"),
        (8, r#"=TEXT(-12.5,"[>=abc]0")"#, "12.5"),
        (9, r#"=TEXT(12.5,"[<>1.2.3]0")"#, "13"),
        (10, r#"=TEXT(-12.5,"[<>1.2.3]0")"#, "-13"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 0, formula),
            CellValue::Text(exp.to_string()),
            "P98-T01 row {r} {formula}"
        );
    }

    // P98-T01c: workbook cell display must render `'#'*w` (`""` at `w=0`) on failed condition-only
    // formats instead of falling back to `format_number(*n)`.
    use hms_excel_core::commands::{CommandHistory, SetRangeCommand, SetStyleCommand};
    use hms_excel_core::grid::{CellCoord, StylePatch};
    let mut h = CommandHistory::new();
    wb.sheet_mut("Sheet1")
        .unwrap()
        .set_col_width(0, Some((8 * 7 + 5) as f64))
        .unwrap();
    let _ = h.execute(
        Box::new(SetRangeCommand::single(
            "Sheet1",
            CellCoord { row: 20, col: 0 },
            "12.5",
        )),
        &mut wb,
    );
    let _ = h.execute(
        Box::new(SetStyleCommand::range(
            "Sheet1",
            CellCoord { row: 20, col: 0 },
            CellCoord { row: 20, col: 0 },
            StylePatch {
                num_format: Some(Some("[=]".to_string())),
                ..Default::default()
            },
        )),
        &mut wb,
    );
    assert_eq!(wb.get_cell_display("Sheet1", 20, 0).unwrap(), "########");

    // P98-T02: `[Color]` after/before `[$-LCID]` accepted
    for (fmt, val, exp) in [
        ("[$-0409]0[Red]", 12.5, "13"),
        ("[$-0409][Red]0", 12.5, "13"),
        ("[$-0411]0[Green]", 12.5, "13"),
        ("0[$-0411][Green]", 12.5, "13"),
    ] {
        let out = hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(val),
            fmt,
            12,
            false,
        )
        .unwrap();
        assert_eq!(out.text, exp, "P98-T02 {fmt}");
    }

    // P98-T03a: `u8`-wrapped comma scaling `10^253 / 10^250 / 10^247`
    let s1 = eval_cell(&mut wb, "Sheet1", 0, 1, r#"=TEXT(1E-12,"0 3/5""a"".,")"#);
    assert!(matches!(&s1, CellValue::Text(t) if t.len() == 244 && t.ends_with("a.")));
    let s2 = eval_cell(&mut wb, "Sheet1", 1, 1, r#"=TEXT(1E-12,"0 3/5""a"".,,")"#);
    assert!(matches!(&s2, CellValue::Text(t) if t.len() == 241 && t.ends_with("a.")));
    let s3 = eval_cell(&mut wb, "Sheet1", 2, 1, r#"=TEXT(1E-12,"0 3/5""a"".,,,")"#);
    assert!(matches!(&s3, CellValue::Text(t) if t.len() == 238 && t.ends_with("a.")));
    let s4 = eval_cell(&mut wb, "Sheet1", 7, 1, r#"=TEXT(-0.5,"0 3/5""a"".0,,")"#);
    assert!(matches!(&s4, CellValue::Text(t) if t.len() == 251 && t.starts_with('-')));
    let s5 = eval_cell(&mut wb, "Sheet1", 8, 1, r#"=TEXT(1,"0 3/5""a"".0,,")"#);
    assert!(matches!(&s5, CellValue::Text(t) if t.len() == 251 && t.starts_with('1')));

    // P98-T03b: pre-dot comma-grouped digits (`2+3=5`, `2+3+4=9`, `23+4=27`)
    for (r, formula, exp) in [
        (3u32, r#"=TEXT(0.05,"0 3/5""a"",1,2.3,0")"#, "0 3/55a,12.30"),
        (4, r#"=TEXT(0.05,"0 3/5""a"",,1,2.3,0")"#, "0 3/55a,12.30"),
        (5, r#"=TEXT(0.05,"0 3/5""a""1,2.3,4,0")"#, "0 3/59a12.340"),
        (6, r#"=TEXT(0.05,"0 3/5""a""1,2,3.4,0")"#, "0 3/527a123.40"),
    ] {
        assert_eq!(
            eval_cell(&mut wb, "Sheet1", r, 1, formula),
            CellValue::Text(exp.to_string()),
            "P98-T03b row {r} {formula}"
        );
    }

    // P98-T04: hidden-tail `0 2/5*x.0?`, `0 3/5"a".*x0?`, `0 3/5"a".*𠁈?`
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(0.0),
            "0 2/5*x.0?",
            3,
            false,
        )
        .unwrap()
        .text,
        "0x "
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(0.0),
            r#"0 3/5"a".*x0?"#,
            2,
            false,
        )
        .unwrap()
        .text,
        "0 "
    );
    assert_eq!(
        hms_excel_core::format::format_cell_display_value(
            &CellValue::Number(0.0),
            r#"0 3/5"a".*x0?"#,
            3,
            false,
        )
        .unwrap()
        .text,
        "###"
    );
    let out_extb_q = hms_excel_core::format::format_cell_display_value(
        &CellValue::Number(0.0),
        r#"0 3/5"a".*𠁈?"#,
        7,
        false,
    )
    .unwrap();
    assert_eq!(
        hms_excel_core::formula::excel_formula_xll_calc::excel_str_to_utf16(&out_extb_q.text),
        vec![
            b'0' as u16,
            b' ' as u16,
            b' ' as u16,
            0xD840u16,
            0xD840u16,
            0xD840u16,
            b' ' as u16,
            b' ' as u16,
        ],
        "P98-T04 0 3/5\"a\".*𠁈? w=7"
    );

    // P98-T05a: `General:/` at `w=3` overflows on `-0.5`, `-0.51`, `-0.99` (uses `abs_n`)
    for v in [-0.5, -0.51, -0.99] {
        assert_eq!(
            hms_excel_core::format::format_cell_display_value(
                &CellValue::Number(v),
                "General:/",
                3,
                false,
            )
            .unwrap()
            .text,
            "###",
            "P98-T05a v={v}"
        );
    }
}
