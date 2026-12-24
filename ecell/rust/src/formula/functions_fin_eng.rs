use std::ops::ControlFlow;

use crate::format::{date_to_serial, excel_days_in_month, serial_to_date};
use crate::grid::{CellValue, ExcelError};

use super::ast::Expr;
use super::eval::{
    coerce_to_bool, coerce_to_number_in_epoch, coerce_to_text, eval_expr, eval_to_array_grid,
    EvalContext, EvalValue,
};
use super::functions::{f64_to_i64_finite, normalize_zero};
use super::functions_db_info::excel_is_leap_year;

pub fn is_fin_eng_function(name: &str) -> bool {
    matches!(
        name,
        // Lookup (1 remaining)
        "RTD"
            // Financial (55)
            | "ACCRINT"
            | "ACCRINTM"
            | "AMORDEGRC"
            | "AMORLINC"
            | "COUPDAYBS"
            | "COUPDAYS"
            | "COUPDAYSNC"
            | "COUPNCD"
            | "COUPNUM"
            | "COUPPCD"
            | "CUMIPMT"
            | "CUMPRINC"
            | "DB"
            | "DDB"
            | "DISC"
            | "DOLLARDE"
            | "DOLLARFR"
            | "DURATION"
            | "EFFECT"
            | "FV"
            | "FVSCHEDULE"
            | "INTRATE"
            | "IPMT"
            | "IRR"
            | "ISPMT"
            | "MDURATION"
            | "MIRR"
            | "NOMINAL"
            | "NPER"
            | "NPV"
            | "ODDFPRICE"
            | "ODDFYIELD"
            | "ODDLPRICE"
            | "ODDLYIELD"
            | "PDURATION"
            | "PMT"
            | "PPMT"
            | "PRICE"
            | "PRICEDISC"
            | "PRICEMAT"
            | "PV"
            | "RATE"
            | "RECEIVED"
            | "RRI"
            | "SLN"
            | "STOCKHISTORY"
            | "SYD"
            | "TBILLEQ"
            | "TBILLPRICE"
            | "TBILLYIELD"
            | "VDB"
            | "XIRR"
            | "XNPV"
            | "YIELD"
            | "YIELDDISC"
            | "YIELDMAT"
            // Engineering (54)
            | "BESSELI"
            | "BESSELJ"
            | "BESSELK"
            | "BESSELY"
            | "BIN2DEC"
            | "BIN2HEX"
            | "BIN2OCT"
            | "BITAND"
            | "BITLSHIFT"
            | "BITOR"
            | "BITRSHIFT"
            | "BITXOR"
            | "COMPLEX"
            | "CONVERT"
            | "DEC2BIN"
            | "DEC2HEX"
            | "DEC2OCT"
            | "DELTA"
            | "ERF"
            | "ERF.PRECISE"
            | "ERFC"
            | "ERFC.PRECISE"
            | "GESTEP"
            | "HEX2BIN"
            | "HEX2DEC"
            | "HEX2OCT"
            | "IMABS"
            | "IMAGINARY"
            | "IMARGUMENT"
            | "IMCONJUGATE"
            | "IMCOS"
            | "IMCOSH"
            | "IMCOT"
            | "IMCSC"
            | "IMCSCH"
            | "IMDIV"
            | "IMEXP"
            | "IMLN"
            | "IMLOG10"
            | "IMLOG2"
            | "IMPOWER"
            | "IMPRODUCT"
            | "IMREAL"
            | "IMSEC"
            | "IMSECH"
            | "IMSIN"
            | "IMSINH"
            | "IMSQRT"
            | "IMSUB"
            | "IMSUM"
            | "IMTAN"
            | "OCT2BIN"
            | "OCT2DEC"
            | "OCT2HEX"
    )
}

pub fn dispatch_fin_eng_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    let scalar = match name {
        "RTD" => {
            if args.len() < 3 {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Error(ExcelError::Na)
            }
        }
        "STOCKHISTORY" => {
            if args.len() < 2 {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Error(ExcelError::Na)
            }
        }

        // --- TVM & Cash Flows ---
        "PV" => wrap(fn_pv(args, ctx)),
        "FV" => wrap(fn_fv(args, ctx)),
        "PMT" => wrap(fn_pmt(args, ctx)),
        "IPMT" => wrap(fn_ipmt(args, ctx)),
        "PPMT" => wrap(fn_ppmt(args, ctx)),
        "NPER" => wrap(fn_nper(args, ctx)),
        "RATE" => wrap(fn_rate(args, ctx)),
        "CUMIPMT" => wrap(fn_cum_ipmt_princ(args, ctx, true)),
        "CUMPRINC" => wrap(fn_cum_ipmt_princ(args, ctx, false)),
        "ISPMT" => wrap(fn_ispmt(args, ctx)),
        "NPV" => wrap(fn_npv(args, ctx)),
        "XNPV" => wrap(fn_xnpv(args, ctx)),
        "IRR" => wrap(fn_irr(args, ctx)),
        "XIRR" => wrap(fn_xirr(args, ctx)),
        "MIRR" => wrap(fn_mirr(args, ctx)),
        "EFFECT" => wrap(fn_effect(args, ctx)),
        "NOMINAL" => wrap(fn_nominal(args, ctx)),
        "FVSCHEDULE" => wrap(fn_fvschedule(args, ctx)),
        "PDURATION" => wrap(fn_pduration(args, ctx)),
        "RRI" => wrap(fn_rri(args, ctx)),

        // --- Depreciation & Dollar ---
        "SLN" => wrap(fn_sln(args, ctx)),
        "SYD" => wrap(fn_syd(args, ctx)),
        "DB" => wrap(fn_db(args, ctx)),
        "DDB" => wrap(fn_ddb(args, ctx)),
        "VDB" => wrap(fn_vdb(args, ctx)),
        "AMORLINC" => wrap(fn_amor(args, ctx, false)),
        "AMORDEGRC" => wrap(fn_amor(args, ctx, true)),
        "DOLLARDE" => wrap(fn_dollarde(args, ctx)),
        "DOLLARFR" => wrap(fn_dollarfr(args, ctx)),

        // --- Coupons, Bills, Bonds ---
        "COUPPCD" => wrap(fn_coup_date(args, ctx, CoupDateOp::Pcd)),
        "COUPNCD" => wrap(fn_coup_date(args, ctx, CoupDateOp::Ncd)),
        "COUPNUM" => wrap(fn_coup_date(args, ctx, CoupDateOp::Num)),
        "COUPDAYBS" => wrap(fn_coup_date(args, ctx, CoupDateOp::DayBs)),
        "COUPDAYS" => wrap(fn_coup_date(args, ctx, CoupDateOp::Days)),
        "COUPDAYSNC" => wrap(fn_coup_date(args, ctx, CoupDateOp::DaysNc)),
        "ACCRINT" => wrap(fn_accrint(args, ctx)),
        "ACCRINTM" => wrap(fn_accrintm(args, ctx)),
        "DISC" => wrap(fn_disc(args, ctx)),
        "INTRATE" => wrap(fn_intrate(args, ctx)),
        "RECEIVED" => wrap(fn_received(args, ctx)),
        "PRICEDISC" => wrap(fn_pricedisc(args, ctx)),
        "YIELDDISC" => wrap(fn_yielddisc(args, ctx)),
        "PRICEMAT" => wrap(fn_pricemat(args, ctx)),
        "YIELDMAT" => wrap(fn_yieldmat(args, ctx)),
        "PRICE" => wrap(fn_price(args, ctx)),
        "YIELD" => wrap(fn_yield(args, ctx)),
        "DURATION" => wrap(fn_duration(args, ctx, false)),
        "MDURATION" => wrap(fn_duration(args, ctx, true)),
        "TBILLEQ" => wrap(fn_tbill(args, ctx, TbillOp::Eq)),
        "TBILLPRICE" => wrap(fn_tbill(args, ctx, TbillOp::Price)),
        "TBILLYIELD" => wrap(fn_tbill(args, ctx, TbillOp::Yield)),
        "ODDFPRICE" => wrap(fn_oddfprice(args, ctx)),
        "ODDFYIELD" => wrap(fn_oddfyield(args, ctx)),
        "ODDLPRICE" => wrap(fn_oddlprice(args, ctx)),
        "ODDLYIELD" => wrap(fn_oddlyield(args, ctx)),

        // --- Engineering: Radix ---
        "BIN2DEC" => wrap(fn_radix_to_dec(args, ctx, 2, 10)),
        "OCT2DEC" => wrap(fn_radix_to_dec(args, ctx, 8, 10)),
        "HEX2DEC" => wrap(fn_radix_to_dec(args, ctx, 16, 10)),
        "DEC2BIN" => fn_dec_to_radix(args, ctx, 2),
        "DEC2OCT" => fn_dec_to_radix(args, ctx, 8),
        "DEC2HEX" => fn_dec_to_radix(args, ctx, 16),
        "BIN2OCT" => fn_radix_to_radix(args, ctx, 2, 8),
        "BIN2HEX" => fn_radix_to_radix(args, ctx, 2, 16),
        "OCT2BIN" => fn_radix_to_radix(args, ctx, 8, 2),
        "OCT2HEX" => fn_radix_to_radix(args, ctx, 8, 16),
        "HEX2BIN" => fn_radix_to_radix(args, ctx, 16, 2),
        "HEX2OCT" => fn_radix_to_radix(args, ctx, 16, 8),

        // --- Engineering: Bitwise, Thresholds, ERF, Bessel ---
        "BITAND" => wrap(fn_bitop(args, ctx, BitOp::And)),
        "BITOR" => wrap(fn_bitop(args, ctx, BitOp::Or)),
        "BITXOR" => wrap(fn_bitop(args, ctx, BitOp::Xor)),
        "BITLSHIFT" => wrap(fn_bitshift(args, ctx, true)),
        "BITRSHIFT" => wrap(fn_bitshift(args, ctx, false)),
        "DELTA" => wrap(fn_delta(args, ctx)),
        "GESTEP" => wrap(fn_gestep(args, ctx)),
        "ERF" => wrap(fn_erf(args, ctx, false)),
        "ERF.PRECISE" => wrap(fn_erf(args, ctx, true)),
        "ERFC" | "ERFC.PRECISE" => wrap(fn_erfc(args, ctx)),
        "BESSELI" => wrap(fn_bessel(args, ctx, BesselKind::I)),
        "BESSELJ" => wrap(fn_bessel(args, ctx, BesselKind::J)),
        "BESSELK" => wrap(fn_bessel(args, ctx, BesselKind::K)),
        "BESSELY" => wrap(fn_bessel(args, ctx, BesselKind::Y)),
        "CONVERT" => wrap(fn_convert(args, ctx)),

        // --- Engineering: Complex ---
        "COMPLEX" => fn_complex(args, ctx),
        "IMREAL" => wrap(fn_complex_scalar(args, ctx, |re, _| Ok(re))),
        "IMAGINARY" => wrap(fn_complex_scalar(args, ctx, |_, im| Ok(im))),
        "IMABS" => wrap(fn_complex_scalar(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imabs_f64(re, im).map_err(map_calc_err_fin)
        })),
        "IMARGUMENT" => wrap(fn_complex_scalar(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_atan2_f64(re, im).map_err(map_calc_err_fin)
        })),
        "IMCONJUGATE" => fn_complex_unary(args, ctx, |re: f64, im: f64| Ok((re, -im))),
        "IMSUM" => fn_imsum(args, ctx),
        "IMSUB" => fn_imsub(args, ctx),
        "IMPRODUCT" => fn_improduct(args, ctx),
        "IMDIV" => fn_imdiv(args, ctx),
        "IMPOWER" => fn_impower(args, ctx),
        "IMSQRT" => fn_complex_unary(args, ctx, c_sqrt),
        "IMEXP" => fn_complex_unary(args, ctx, |re: f64, im: f64| {
            super::excel_formula_xll_calc::excel_imexp_f64(re, im).map_err(map_calc_err_fin)
        }),
        "IMLN" => fn_complex_unary(args, ctx, c_ln),
        "IMLOG10" => fn_complex_unary(args, ctx, |re, im| {
            // P28-T04: Exact `EXCEL.EXE` `IMLOG10` (`0x01430bed..0x01430caf`, `ev_05e93bcf6e661`):
            // calls `IMLN` (`0x0142a729`) then multiplies both components via `0x5bf80b`
            // (`excel_x87_mul_pc64`) by `.rdata [0x03056360]` (`ev_7e07822755cbc`, `0x3fdb_cb7b_1526_e50e`).
            const EXCEL_LOG10_E: f64 = f64::from_bits(0x3fdb_cb7b_1526_e50e);
            let (lr, li) = c_ln(re, im)?;
            let rr = super::excel_formula_xll_calc::excel_x87_mul_pc64(lr, EXCEL_LOG10_E);
            let ri = super::excel_formula_xll_calc::excel_x87_mul_pc64(li, EXCEL_LOG10_E);
            if !rr.is_finite() || !ri.is_finite() {
                return Err(ExcelError::Num);
            }
            Ok((rr, ri))
        }),
        "IMLOG2" => fn_complex_unary(args, ctx, |re, im| {
            // P28-T04: Exact `EXCEL.EXE` `IMLOG2` (`0x01430d0b..0x01430dc0`, `ev_5428748780ead`):
            // calls `IMLN` (`0x0142a729`) then multiplies both components via `0x5bf80b`
            // (`excel_x87_mul_pc64`) by `.rdata [0x02e7dbe0]` (`ev_e1bedf5665827`, `0x3ff7_1547_652b_82ff`,
            // +1 ULP vs IEEE `LOG2_E`).
            const EXCEL_LOG2_E: f64 = f64::from_bits(0x3ff7_1547_652b_82ff);
            let (lr, li) = c_ln(re, im)?;
            let rr = super::excel_formula_xll_calc::excel_x87_mul_pc64(lr, EXCEL_LOG2_E);
            let ri = super::excel_formula_xll_calc::excel_x87_mul_pc64(li, EXCEL_LOG2_E);
            if !rr.is_finite() || !ri.is_finite() {
                return Err(ExcelError::Num);
            }
            Ok((rr, ri))
        }),
        "IMSIN" => fn_complex_unary(args, ctx, c_sin),
        "IMCOS" => fn_complex_unary(args, ctx, c_cos),
        "IMTAN" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imtan_cot_f64(re, im, false)
                .map_err(map_calc_err_fin)
        }),
        "IMCOT" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imtan_cot_f64(re, im, true)
                .map_err(map_calc_err_fin)
        }),
        "IMSEC" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imcsc_sec_f64(re, im, false)
                .map_err(map_calc_err_fin)
        }),
        "IMCSC" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imcsc_sec_f64(re, im, true)
                .map_err(map_calc_err_fin)
        }),
        "IMSINH" => fn_complex_unary(args, ctx, c_sinh),
        "IMCOSH" => fn_complex_unary(args, ctx, c_cosh),
        "IMSECH" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imcsch_sech_f64(re, im, false)
                .map_err(map_calc_err_fin)
        }),
        "IMCSCH" => fn_complex_unary(args, ctx, |re, im| {
            super::excel_formula_xll_calc::excel_imcsch_sech_f64(re, im, true)
                .map_err(map_calc_err_fin)
        }),

        _ => return None,
    };
    Some(EvalValue::Scalar(scalar))
}

#[inline]
fn wrap(res: Result<f64, ExcelError>) -> CellValue {
    match res {
        Ok(v) if v.is_finite() => CellValue::Number(normalize_zero(v)),
        Ok(_) => CellValue::Error(ExcelError::Num),
        Err(e) => CellValue::Error(e),
    }
}

#[inline]
fn num_req(args: &[Option<Expr>], idx: usize, ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if idx >= args.len() {
        return Err(ExcelError::Value);
    }
    let Some(expr) = args[idx].as_ref() else {
        return Ok(0.0);
    };
    coerce_to_number_in_epoch(&super::eval::eval_to_scalar(expr, ctx), ctx.date_1904())
}

#[inline]
fn num_opt_empty_zero(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
    default: f64,
) -> Result<f64, ExcelError> {
    if idx >= args.len() {
        return Ok(default);
    }
    match args[idx].as_ref() {
        Some(e) => coerce_to_number_in_epoch(&super::eval::eval_to_scalar(e, ctx), ctx.date_1904()),
        None => Ok(0.0),
    }
}

fn num_opt(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
    default: f64,
) -> Result<f64, ExcelError> {
    match args.get(idx).and_then(|o| o.as_ref()) {
        Some(e) => coerce_to_number_in_epoch(&super::eval::eval_to_scalar(e, ctx), ctx.date_1904()),
        None => Ok(default),
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ParseDateArg` (`0x00d1bba8`) + `ATP_ArgCoerce`
/// (`0x00eb19c4`, `0x00eb1a94`,
/// `ev_2104b94c74328299f34d3e0f4aa30fdbfe5caa13031399a1b08350c761ba8809`,
/// `ev_2f3dbaef704830a0854dfe0eba7763c35d2306ee1dcf969cce55ab93036bc0e2`):
/// omitted-comma required arguments (`xltypeMissing`, `0x00eb1ad9`) return `#N/A`, and in 1904
/// calendar mode adds `+1462` (`0x5b6`) to non-text date serials before passing to ATP date helpers
/// (`0x00bf2510` / `0x00c370f2` / `0x00baa342` / `0x00f3ae13` / `0x01435702`).
#[inline]
fn atp_date_req(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<i64, ExcelError> {
    if idx >= args.len() {
        return Err(ExcelError::Value);
    }
    if ctx.is_arg_omitted(args[idx].as_ref()) {
        return Err(ExcelError::Na);
    }
    super::functions_db_info::eval_atp_date_serial_arg(args[idx].as_ref(), ctx)
}

#[inline]
fn atp_num_req(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<f64, ExcelError> {
    if idx >= args.len() {
        return Err(ExcelError::Value);
    }
    let val = super::eval::eval_atp_req_scalar(args[idx].as_ref(), ctx)?;
    if matches!(val, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    coerce_to_number_in_epoch(&val, ctx.date_1904())
}

#[inline]
fn atp_num_opt(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
    default: f64,
) -> Result<f64, ExcelError> {
    let arg_opt = args.get(idx).and_then(|o| o.as_ref());
    if ctx.is_arg_omitted(arg_opt) {
        return Ok(default);
    }
    match arg_opt {
        Some(e) => {
            let ev = eval_expr(e, ctx);
            if matches!(ev, EvalValue::Missing) {
                return Ok(default);
            }
            let val = super::eval::eval_value_to_scalar(ev, ctx);
            if matches!(val, CellValue::Bool(_)) {
                return Err(ExcelError::Value);
            }
            coerce_to_number_in_epoch(&val, ctx.date_1904())
        }
        None => Ok(default),
    }
}

#[inline]
fn basis_opt(args: &[Option<Expr>], idx: usize, ctx: &EvalContext<'_>) -> Result<i64, ExcelError> {
    let raw = atp_num_opt(args, idx, ctx, 0.0)?;
    if !raw.is_finite() || raw < 0.0 || raw >= 5.0 {
        return Err(ExcelError::Num);
    }
    Ok(raw.trunc() as i64)
}

#[inline]
fn freq_req(args: &[Option<Expr>], idx: usize, ctx: &EvalContext<'_>) -> Result<i64, ExcelError> {
    let f = f64_to_i64_finite(atp_num_req(args, idx, ctx)?)?;
    if !matches!(f, 1 | 2 | 4) {
        return Err(ExcelError::Num);
    }
    Ok(f)
}

trait TupleFn {
    fn call_c(self, re: f64, im: f64) -> Result<(f64, f64), ExcelError>;
}
impl<F: FnOnce(f64, f64) -> Result<(f64, f64), ExcelError>> TupleFn for F {
    fn call_c(self, re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
        self(re, im)
    }
}

// ============================================================================
// Financial: TVM, Cash Flows, Depreciation
// ============================================================================

#[inline]
fn tvm_pay_type(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<f64, ExcelError> {
    let t = num_opt(args, idx, ctx, 0.0)?;
    if !t.is_finite() {
        return Err(ExcelError::Num);
    }
    Ok(t)
}

fn fn_pv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let rate = num_req(args, 0, ctx)?;
    let nper = num_req(args, 1, ctx)?;
    let pmt = num_req(args, 2, ctx)?;
    let fv = num_opt(args, 3, ctx, 0.0)?;
    let ptype = tvm_pay_type(args, 4, ctx)?;
    super::excel_formula_xll_calc::excel_pv(rate, nper, pmt, fv, ptype).map_err(map_calc_err_fin)
}

fn fn_fv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let rate = num_req(args, 0, ctx)?;
    let nper = num_req(args, 1, ctx)?;
    let pmt = num_req(args, 2, ctx)?;
    let pv = num_opt(args, 3, ctx, 0.0)?;
    let ptype = tvm_pay_type(args, 4, ctx)?;
    super::excel_formula_xll_calc::excel_fv(rate, nper, pmt, pv, ptype).map_err(map_calc_err_fin)
}

fn map_calc_err_fin(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
    match e {
        super::excel_formula_xll_calc::CalcError::Null => ExcelError::Null,
        super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
        super::excel_formula_xll_calc::CalcError::Value => ExcelError::Value,
        super::excel_formula_xll_calc::CalcError::Ref => ExcelError::Ref,
        super::excel_formula_xll_calc::CalcError::Name => ExcelError::Name,
        super::excel_formula_xll_calc::CalcError::Num => ExcelError::Num,
        super::excel_formula_xll_calc::CalcError::Na => ExcelError::Na,
        super::excel_formula_xll_calc::CalcError::Spill => ExcelError::Spill,
        super::excel_formula_xll_calc::CalcError::Calc => ExcelError::Calc,
        super::excel_formula_xll_calc::CalcError::GettingData => ExcelError::Na,
    }
}

fn pmt_calc(rate: f64, nper: f64, pv: f64, fv: f64, ptype: f64) -> Result<f64, ExcelError> {
    super::excel_formula_xll_calc::excel_pmt(rate, nper, pv, fv, ptype).map_err(map_calc_err_fin)
}

fn fn_pmt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    pmt_calc(
        num_req(args, 0, ctx)?,
        num_req(args, 1, ctx)?,
        num_req(args, 2, ctx)?,
        num_opt(args, 3, ctx, 0.0)?,
        tvm_pay_type(args, 4, ctx)?,
    )
}

fn fn_ipmt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    super::excel_formula_xll_calc::excel_ipmt(
        num_req(args, 0, ctx)?,
        num_req(args, 1, ctx)?,
        num_req(args, 2, ctx)?,
        num_req(args, 3, ctx)?,
        num_opt(args, 4, ctx, 0.0)?,
        tvm_pay_type(args, 5, ctx)?,
    )
    .map_err(map_calc_err_fin)
}

fn fn_ppmt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    super::excel_formula_xll_calc::excel_ppmt(
        num_req(args, 0, ctx)?,
        num_req(args, 1, ctx)?,
        num_req(args, 2, ctx)?,
        num_req(args, 3, ctx)?,
        num_opt(args, 4, ctx, 0.0)?,
        tvm_pay_type(args, 5, ctx)?,
    )
    .map_err(map_calc_err_fin)
}

fn fn_nper(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let rate = num_req(args, 0, ctx)?;
    let pmt = num_req(args, 1, ctx)?;
    let pv = num_req(args, 2, ctx)?;
    let fv = num_opt(args, 3, ctx, 0.0)?;
    let ptype = tvm_pay_type(args, 4, ctx)?;
    super::excel_formula_xll_calc::excel_nper(rate, pmt, pv, fv, ptype).map_err(map_calc_err_fin)
}

fn fn_rate(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    let nper = num_req(args, 0, ctx)?;
    let pmt = num_req(args, 1, ctx)?;
    let pv = num_req(args, 2, ctx)?;
    let fv = num_opt(args, 3, ctx, 0.0)?;
    let ptype = tvm_pay_type(args, 4, ctx)?;
    let guess = if args.len() >= 6 && args[5].is_none() {
        0.0
    } else {
        num_opt(args, 5, ctx, 0.1)?
    };
    super::excel_formula_xll_calc::excel_rate(nper, pmt, pv, fv, ptype, guess)
        .map_err(map_calc_err_fin)
}

fn fn_cum_ipmt_princ(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    interest: bool,
) -> Result<f64, ExcelError> {
    if args.len() != 6 {
        return Err(ExcelError::Value);
    }
    let rate = atp_num_req(args, 0, ctx)?;
    let nper = atp_num_req(args, 1, ctx)?;
    let pv = atp_num_req(args, 2, ctx)?;
    let start = atp_num_req(args, 3, ctx)?;
    let end = atp_num_req(args, 4, ctx)?;
    let raw_ptype = atp_num_req(args, 5, ctx)?;
    if raw_ptype != 0.0 && raw_ptype != 1.0 {
        return Err(ExcelError::Num);
    }
    let ptype = raw_ptype as i32;
    super::excel_formula_xll_calc::excel_cum_ipmt_princ_f64(
        rate, nper, pv, start, end, ptype, interest,
    )
    .map_err(map_calc_err_fin)
}

fn fn_ispmt(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 4 {
        return Err(ExcelError::Value);
    }
    let rate = num_req(args, 0, ctx)?;
    let per = num_req(args, 1, ctx)?;
    let nper = num_req(args, 2, ctx)?;
    let pv = num_req(args, 3, ctx)?;
    super::excel_formula_xll_calc::excel_ispmt_f64(rate, per, nper, pv).map_err(map_calc_err_fin)
}

fn collect_cashflows(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    allow_ref_array: bool,
) -> Result<Vec<f64>, ExcelError> {
    // P56-T01 (`EXCEL.EXE 20468` `0x02cc8794`, `0x02cd1b2c`, `0x0148af5d`):
    // Pre-evaluate all value arguments left-to-right; direct scalar errors (and scalar coercion
    // errors) propagate BEFORE dereferencing missing single-sheet `Ref` operands
    // (`=NPV(0.113,NoSuch56!B16:B19,1/0)` -> `#DIV/0!`, while `=NPV(0.113,NoSuch56!B16:B19,A1)` -> `#REF!`).
    let mut evaled: Vec<Option<EvalValue>> = Vec::with_capacity(args.len());
    for arg in args {
        match arg {
            None => evaled.push(None),
            Some(expr) => {
                let ev = eval_expr(expr, ctx);
                if let EvalValue::Scalar(ref v) = ev {
                    let _ = coerce_to_number_in_epoch(v, ctx.date_1904())?;
                }
                evaled.push(Some(ev));
            }
        }
    }
    let mut vals = Vec::new();
    for ev_opt in evaled {
        let Some(ev) = ev_opt else {
            vals.push(0.0);
            continue;
        };
        match ev {
            EvalValue::Missing => vals.push(0.0),
            EvalValue::Scalar(v) => vals.push(coerce_to_number_in_epoch(&v, ctx.date_1904())?),
            EvalValue::Array(rows) => {
                for row in rows {
                    for c in row {
                        match c {
                            CellValue::Number(n) => vals.push(n),
                            CellValue::Error(e) => return Err(e),
                            _ => {}
                        }
                    }
                }
            }
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        return Err(ExcelError::Ref);
                    }
                    for &s_idx in &area.sheet_indices {
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |_, rec| match ctx.wb.resolve_value(&rec.value) {
                                CellValue::Number(n) => {
                                    vals.push(n);
                                    ControlFlow::Continue(())
                                }
                                CellValue::Error(e) => ControlFlow::Break(e),
                                _ => ControlFlow::Continue(()),
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return Err(e);
                        }
                    }
                }
            }
            EvalValue::RefArray { items, .. } if allow_ref_array => {
                // P36-T07: Excel 16 `NPV(rate, RefArray)` reads the top-left cell of each
                // `RefValue` element, keeping numbers, propagating errors, and skipping
                // text (including numeric text), bools, and blanks.
                for item in items {
                    let rv = item?;
                    if rv.areas.is_empty() || rv.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                        return Err(ExcelError::Ref);
                    }
                    let a = &rv.areas[0];
                    match ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col) {
                        CellValue::Number(n) => vals.push(n),
                        CellValue::Error(e) => return Err(e),
                        CellValue::Text(_) | CellValue::Bool(_) | CellValue::Empty => {}
                    }
                }
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => return Err(ExcelError::Value),
        }
    }
    Ok(vals)
}

fn fn_npv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 2 {
        return Err(ExcelError::Value);
    }
    let rate = num_req(args, 0, ctx)?;
    let flows = collect_cashflows(&args[1..], ctx, true)?;
    super::excel_formula_xll_calc::excel_npv(rate, &flows).map_err(map_calc_err_fin)
}

pub(super) fn eval_atp_array_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    if ctx.is_arg_omitted(arg) {
        return Err(ExcelError::Na);
    }
    let expr = arg.ok_or(ExcelError::Na)?;
    let ev = eval_expr(expr, ctx);
    // P49-T05, P51-T04 & P52-T04 (`EXCEL.EXE 20468` `0x01435ac5` -> `0x00eb61eb`,
    // `ev_21ed56002fbcf47c57d76242313bbe560393a67c24ff0072d90d9f3c81da910e`,
    // `ev_f277aac1693e4841b5455c8eb414e7f289ad0b128901b98e02703c4ba56f15ea`):
    // Stage-1 ATP range/array arg unpacker (`CoerceMulti` / `CoerceMultiRef`):
    // - `Missing` (`0x80`) -> `#N/A`; `Error` (`0x10`) -> propagate; `Nil`/`Empty` (`0x100`) -> `[0.0]`
    // - Scalar OR single-cell `1x1` `Ref` (`0x00eb62d1`): `Text` -> numeric/date coercion in active
    //   1900/1904 epoch else `#VALUE!`, `Bool` -> `#VALUE!`, `Empty` -> `[0.0]`, `Error` -> propagate
    //   BEFORE Stage-2 `rate <= 0.0` / `guess <= -1.0` / `len < 2` checks.
    // - Multi-cell `Ref` / `Array` literal cell contents are deferred to Stage 2.
    let date_1904 = ctx.date_1904();
    let coerce_stage1_cell = |cv: CellValue| -> Result<Vec<Vec<CellValue>>, ExcelError> {
        match cv {
            CellValue::Error(e) => Err(e),
            CellValue::Number(n) => Ok(vec![vec![CellValue::Number(n)]]),
            CellValue::Empty => Ok(vec![vec![CellValue::Number(0.0)]]),
            CellValue::Bool(_) => Err(ExcelError::Value),
            CellValue::Text(_) => {
                let n = super::eval::coerce_to_number_in_epoch(&cv, date_1904)?;
                Ok(vec![vec![CellValue::Number(n)]])
            }
        }
    };
    match ev {
        EvalValue::Missing => Err(ExcelError::Na),
        EvalValue::Scalar(cv) => coerce_stage1_cell(cv),
        EvalValue::Ref(ref r) => {
            if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                return Err(ExcelError::Ref);
            }
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                return Err(ExcelError::Value);
            }
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                let cv = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                return coerce_stage1_cell(cv);
            }
            eval_to_array_grid(ev, ctx)
        }
        other => eval_to_array_grid(other, ctx),
    }
}

fn parse_xnpv_flows(
    g_val: Vec<Vec<CellValue>>,
    g_dt: Vec<Vec<CellValue>>,
) -> Result<(Vec<f64>, Vec<i64>), ExcelError> {
    let fv: Vec<CellValue> = g_val.into_iter().flatten().collect();
    let fd: Vec<CellValue> = g_dt.into_iter().flatten().collect();
    if fv.len() != fd.len() || fv.is_empty() {
        return Err(ExcelError::Num);
    }
    let mut flows = Vec::with_capacity(fv.len());
    let mut dates = Vec::with_capacity(fd.len());
    // Exact EXCEL.EXE XNPV (0x00d26840..0x00d26cb4):
    // - Index 0 (0x00d26887 / 0x00d268e8 -> 0x00d26c32): non-number date[0] or cf[0] -> #VALUE!
    //   (errors propagate), and floor(date[0]) must be in 1..=2_958_465 (0x00d268b5 -> #NUM!).
    // - Index >= 1 (0x00d26967 / 0x00d26975 -> 0x00d26b6d / 0x00d26b78): non-number cf[i] or date[i]
    //   propagates errors from either cell, else returns #NUM! (`0x24`).
    for (idx, (v, d)) in fv.into_iter().zip(fd).enumerate() {
        if idx == 0 {
            let dt_f = match d {
                CellValue::Number(n) => n,
                CellValue::Error(e) => return Err(e),
                _ => return Err(ExcelError::Value),
            };
            let dt = f64_to_i64_finite(dt_f.floor())?;
            if !(1..=2_958_465).contains(&dt) {
                return Err(ExcelError::Num);
            }
            let cf = match v {
                CellValue::Number(n) => n,
                CellValue::Error(e) => return Err(e),
                _ => return Err(ExcelError::Value),
            };
            flows.push(cf);
            dates.push(dt);
        } else {
            let cf = match v {
                CellValue::Number(n) => n,
                CellValue::Error(e) => return Err(e),
                _ => {
                    if let CellValue::Error(e) = d {
                        return Err(e);
                    }
                    return Err(ExcelError::Num);
                }
            };
            let dt_f = match d {
                CellValue::Number(n) => n,
                CellValue::Error(e) => return Err(e),
                _ => return Err(ExcelError::Num),
            };
            let dt = f64_to_i64_finite(dt_f.floor())?;
            if !(1..=2_958_465).contains(&dt) {
                return Err(ExcelError::Num);
            }
            flows.push(cf);
            dates.push(dt);
        }
    }
    Ok((flows, dates))
}

fn parse_xirr_flows(
    g_val: Vec<Vec<CellValue>>,
    g_dt: Vec<Vec<CellValue>>,
    date_1904: bool,
) -> Result<(Vec<f64>, Vec<i64>), ExcelError> {
    let fv: Vec<CellValue> = g_val.into_iter().flatten().collect();
    let fd: Vec<CellValue> = g_dt.into_iter().flatten().collect();
    if fv.len() != fd.len() || fv.is_empty() {
        return Err(ExcelError::Num);
    }
    // P50-T04 & P51-T04 (`EXCEL.EXE 20468` `0x00be517a` (`0x00be5251..0x00be5265`),
    // `ev_8c65c496f7539573a9f68160d3d5304087b2342aac90e4c8b2879660af726fbb`):
    // `XIRR` requires at least 2 cashflows/dates, returning `#N/A` on 1-element inputs
    // AFTER `guess <= -1.0` and `values.len() == dates.len()` checks.
    if fv.len() < 2 {
        return Err(ExcelError::Na);
    }
    let mut flows = Vec::with_capacity(fv.len());
    let mut dates = Vec::with_capacity(fd.len());
    // Exact EXCEL.EXE XIRR loop (0x00be6669..0x00be6791):
    // - date[i] parsed via ParseDateArg (`0x00d1bba8`)
    // - cf[i] parsed via atp_arg_coerce (`0x00c0e973`: Empty -> 0.0, Number -> n, numeric text -> n,
    //   Bool / non-numeric text -> #VALUE!, Error -> propagate).
    for (v, d) in fv.into_iter().zip(fd) {
        let dt = super::functions_db_info::coerce_to_atp_date_serial(&d, date_1904)?;
        let cf = match v {
            CellValue::Number(n) => n,
            CellValue::Empty => 0.0,
            CellValue::Error(e) => return Err(e),
            CellValue::Text(s) => super::excel_formula_xll_calc::excel_coerce_text_to_number(&s)
                .ok_or(ExcelError::Value)?,
            CellValue::Bool(_) => return Err(ExcelError::Value),
        };
        flows.push(cf);
        dates.push(dt);
    }
    Ok((flows, dates))
}

fn eval_atp_array_arg_defer_missing(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Result<Vec<Vec<CellValue>>, ExcelError>, ExcelError> {
    if ctx.is_arg_omitted(arg) {
        return Err(ExcelError::Na);
    }
    let expr = arg.ok_or(ExcelError::Na)?;
    let ev = eval_expr(expr, ctx);
    if let EvalValue::Ref(ref r) = ev {
        if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
            return Ok(Err(ExcelError::Ref));
        }
    }
    let date_1904 = ctx.date_1904();
    let coerce_stage1_cell = |cv: CellValue| -> Result<Vec<Vec<CellValue>>, ExcelError> {
        match cv {
            CellValue::Error(e) => Err(e),
            CellValue::Number(n) => Ok(vec![vec![CellValue::Number(n)]]),
            CellValue::Empty => Ok(vec![vec![CellValue::Number(0.0)]]),
            CellValue::Bool(_) => Err(ExcelError::Value),
            CellValue::Text(_) => {
                let n = super::eval::coerce_to_number_in_epoch(&cv, date_1904)?;
                Ok(vec![vec![CellValue::Number(n)]])
            }
        }
    };
    match ev {
        EvalValue::Missing => Err(ExcelError::Na),
        EvalValue::Scalar(cv) => coerce_stage1_cell(cv).map(Ok),
        EvalValue::Ref(ref r) => {
            if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                return Err(ExcelError::Value);
            }
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                let cv = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                return coerce_stage1_cell(cv).map(Ok);
            }
            eval_to_array_grid(ev, ctx).map(Ok)
        }
        other => eval_to_array_grid(other, ctx).map(Ok),
    }
}

fn fn_xnpv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    // P50-T04 & P56-T01 (`EXCEL.EXE 20468` `0x02ccdcb0`, `0x02cd22e0`, `0x0143d849` -> `0x00d26840`,
    // `ev_d249498bb2e8edd84d79af3d3e7579e9d645c1790304fcb11282050da9898ca5`,
    // `ev_37c7a79120cb842110b9e51861f5c49318138c9c3e4edd933279e1bd6090c023`):
    // Stage 1: unpack `rate`, `values`, `dates` (missing -> `#N/A`, direct scalar / 1x1 ref error
    // -> propagate, 3D/multi-area -> `#VALUE!`, defer missing single-sheet `Ref` `#REF!`).
    // Stage 2: check `rate <= 0.0` -> `#NUM!` BEFORE dereferencing missing single-sheet `Ref`s or
    // inspecting multi-cell `values`/`dates` contents (`=XNPV(-1,NoSuch56!B16:B19,J2:J5)` -> `#NUM!`,
    // `=XNPV(-1,NoSuch56!B16:B19,NA())` -> `#N/A`, `=XNPV(0.1,NoSuch56!B16:B19,J2:J5)` -> `#REF!`).
    let rate = atp_num_req(args, 0, ctx)?;
    let g_val_res = eval_atp_array_arg_defer_missing(args[1].as_ref(), ctx)?;
    let g_dt_res = eval_atp_array_arg_defer_missing(args[2].as_ref(), ctx)?;
    if rate <= 0.0 {
        return Err(ExcelError::Num);
    }
    let g_val = g_val_res?;
    let g_dt = g_dt_res?;
    let (flows, dates) = parse_xnpv_flows(g_val, g_dt)?;
    let d0 = dates[0];
    let one_p_r = super::excel_formula_xll_calc::excel_add_f64_x87(1.0, rate);
    let mut sum = 0.0;
    for (cf, d) in flows.into_iter().zip(dates) {
        if d < d0 {
            return Err(ExcelError::Num);
        }
        let exp = super::excel_formula_xll_calc::excel_div_f64((d - d0) as f64, 365.0)
            .map_err(map_calc_err_fin)?;
        let denom =
            super::excel_formula_xll_calc::excel_power(one_p_r, exp).map_err(map_calc_err_fin)?;
        let term =
            super::excel_formula_xll_calc::excel_div_f64(cf, denom).map_err(map_calc_err_fin)?;
        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, term);
    }
    Ok(sum)
}

fn fn_irr(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.is_empty() || args.len() > 2 {
        return Err(ExcelError::Value);
    }
    // P53-T03 (`EXCEL.EXE 20468` `0x00d46072`, `0x00d462a3`, `0x00d46560`, `0x00d47300`,
    // `ev_b62a401d63889db94620e87f57a70e9ab15edd7132c5c87bbe998f532fa7f147`,
    // `ev_b6452dab8f91b7ea7a89b2fbf8f805f1c486f019ff75de5007d12df84cb40993`,
    // `ev_8e3a9497a95d9cfa6cf0577fa445dd65df8f7e6df69a08b58b2ec2f2839181b5`,
    // `ev_6639bb1900fa7a8bc9b6fe71bc8ad5dbde546553b15f9a30cdefeaf5dcf229e9`):
    // 1. Omitted `values` -> `#VALUE!`; direct scalar error on `values` (`=IRR(1/0, A4)`) propagates
    //    immediately before `guess`.
    // 2. Coerce `guess` (`0x00d46341` inside `0x00d462a3`) BEFORE scanning `values` `Ref`/`Array` cells
    //    (so `=IRR(A3, #N/A)` propagates `#N/A`; literal omitted `,` defaults to `0.0`).
    // 3. Scan `values`: error cells inside `Ref` or `Array` map to `#VALUE!` (`0x00d4665b`
    //    -> `0x00d47307` inside `0x00d47300`), while non-numeric scalars/cells are skipped.
    // 4. `excel_irr` checks `guess <= -1.0 -> #VALUE!` BEFORE `flows.len() < 2 -> #NUM!`.
    if ctx.is_arg_omitted(args[0].as_ref()) {
        return Err(ExcelError::Value);
    }
    let val_expr = args[0].as_ref().ok_or(ExcelError::Value)?;
    let val_ev = eval_expr(val_expr, ctx);
    match &val_ev {
        EvalValue::Missing => return Err(ExcelError::Value),
        EvalValue::Scalar(CellValue::Error(e)) => return Err(*e),
        // P54-T02 & P55-T01 (`EXCEL.EXE 20468` `0x00d46072`, `rgfn 0x02cc9200`,
        // `rgfn_desc 0x02cd1b48`,
        // `ev_dd9fd4536ea067d1aa8c17af5ae1de9b82c4ce4a1e97eb0d9736903b106cbb00`,
        // `ev_7e97c19aafa5f99b238068979ec02c0fab3461206b64b2ad0b4e8da45147534a`,
        // `ev_02434b816d9dee39e18fc4c3be339087b760f42508cc6dfbfe583864c83b9d67`):
        // `IRR` rejects 3D references with `#VALUE!` before evaluating `guess`, while a missing
        // single-sheet `Ref` (`0x48`) defers dereferencing until AFTER `guess` (`0x01`) is coerced.
        EvalValue::Ref(r) if r.areas.iter().any(|a| a.sheet_indices.len() > 1) => {
            return Err(ExcelError::Value);
        }
        _ => {}
    }
    let guess = if args.len() < 2 {
        0.1
    } else if ctx.is_arg_omitted(args[1].as_ref()) {
        0.0
    } else {
        match args[1].as_ref() {
            None => 0.0,
            Some(g_expr) => {
                let gev = eval_expr(g_expr, ctx);
                if matches!(gev, EvalValue::Missing) {
                    0.0
                } else {
                    let gsc = super::eval::eval_value_to_scalar(gev, ctx);
                    coerce_to_number_in_epoch(&gsc, ctx.date_1904())?
                }
            }
        }
    };
    let mut flows = Vec::new();
    match val_ev {
        EvalValue::Scalar(CellValue::Number(n)) => flows.push(n),
        EvalValue::Scalar(_) => {}
        EvalValue::Array(rows) => {
            for row in rows {
                for c in row {
                    match c {
                        CellValue::Number(n) => flows.push(n),
                        CellValue::Error(_) => return Err(ExcelError::Value),
                        _ => {}
                    }
                }
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                for a in &r.areas {
                    if a.sheet_indices.is_empty() {
                        if let Some(ref mk) = a.missing_sheet_key {
                            ctx.wb.mark_missing_sheet_materialized(mk);
                        }
                    }
                }
                return Err(ExcelError::Value);
            }
            for area in r.areas {
                for &s_idx in &area.sheet_indices {
                    let ws = ctx.wb.sheet_by_index(s_idx);
                    let flow = ws.visit_range_non_empty(
                        area.min_row,
                        area.max_row,
                        area.min_col,
                        area.max_col,
                        |_, rec| match ctx.wb.resolve_value(&rec.value) {
                            CellValue::Number(n) => {
                                flows.push(n);
                                ControlFlow::Continue(())
                            }
                            CellValue::Error(_) => ControlFlow::Break(ExcelError::Value),
                            _ => ControlFlow::Continue(()),
                        },
                    );
                    if let ControlFlow::Break(e) = flow {
                        return Err(e);
                    }
                }
            }
        }
        EvalValue::Missing | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            return Err(ExcelError::Value);
        }
    }
    super::excel_formula_xll_calc::excel_irr(&flows, guess).map_err(map_calc_err_fin)
}

fn fn_xirr(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 2 || args.len() > 3 {
        return Err(ExcelError::Value);
    }
    // P40-T12, P51-T04 & P57-T01 (`EXCEL.EXE 20468` `0x00d2a64d` -> `0x00be517a`,
    // `ev_7d69a89aada68ac41bbe0e2fa60e8b7b3eab5b9ac9413754cd4e771b54ec013b`,
    // `ev_8c65c496f7539573a9f68160d3d5304087b2342aac90e4c8b2879660af726fbb`):
    // 1. Parse optional `guess` (`args[2]`) FIRST via ATP numeric coercion (`0x00d2a674`).
    // 2. Pre-evaluate `values` (`args[0]`) & `dates` (`args[1]`): propagate direct scalar errors
    //    (e.g. `=XIRR(NoSuch!B1:B4, NA(), -1.5)` -> `#N/A`), while deferring missing single-sheet
    //    `Ref` dereference until AFTER `guess <= -1.0 -> #NUM!` validation (`0x00be5215`).
    let guess = atp_num_opt(args, 2, ctx, 0.1)?;
    let g_val_opt = eval_atp_array_arg_defer_missing(args[0].as_ref(), ctx)?;
    let g_dt_opt = eval_atp_array_arg_defer_missing(args[1].as_ref(), ctx)?;
    let guess = if guess == 0.0 { 1e-5 } else { guess };
    if guess <= -1.0 {
        return Err(ExcelError::Num);
    }
    let g_val = g_val_opt?;
    let g_dt = g_dt_opt?;
    let (flows, dates) = parse_xirr_flows(g_val, g_dt, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_xirr(&flows, &dates, guess).map_err(map_calc_err_fin)
}

fn fn_mirr(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    // P54-T03 & P55-T01 (`EXCEL.EXE 20468` `0x0148acae`, `rgfn 0x02cc91cc`,
    // `rgfn_desc 0x02cd1b48`,
    // `ev_130140891c064c3db84a07409d705041435776a20a990911a347824fab1f723e`,
    // `ev_ca9f4b07e5507eb08b3312cb906716ccf71c631f46bf579eca1ca8b56337d225`,
    // `ev_02434b816d9dee39e18fc4c3be339087b760f42508cc6dfbfe583864c83b9d67`):
    // 1. Omitted/`Missing` `values` -> `#VALUE!`; direct scalar error on `values` propagates
    //    immediately; `Ref` (`0x48`, including missing-sheet & 3D) is deferred until AFTER
    //    `finance_rate` (`0x01`) and `reinvest_rate` (`0x02`) are coerced.
    // 2. Non-numeric scalar `values` (text/bool/empty) are skipped (0 flows -> `#DIV/0!`).
    // 3. Missing-sheet `Ref` -> `#REF!`, multi-area & 3D `Ref` walk all areas/sheets via
    //    `SumAccum` op 6 (`0x005e8400`/`0x005e8d18`), cell errors propagate before
    //    `fin_rate == -1` / `reinv_rate == -1`.
    if ctx.is_arg_omitted(args[0].as_ref()) {
        return Err(ExcelError::Value);
    }
    let val_expr = args[0].as_ref().ok_or(ExcelError::Value)?;
    let val_ev = eval_expr(val_expr, ctx);
    match &val_ev {
        EvalValue::Missing => return Err(ExcelError::Value),
        EvalValue::Scalar(CellValue::Error(e)) => return Err(*e),
        _ => {}
    }
    let fin_rate = num_req(args, 1, ctx)?;
    let reinv_rate = num_req(args, 2, ctx)?;
    let mut flows = Vec::new();
    match val_ev {
        EvalValue::Scalar(CellValue::Number(n)) => flows.push(n),
        EvalValue::Scalar(CellValue::Bool(_) | CellValue::Text(_) | CellValue::Empty) => {}
        EvalValue::Scalar(CellValue::Error(e)) => return Err(e),
        EvalValue::Array(rows) => {
            for row in rows {
                for c in row {
                    match c {
                        CellValue::Number(n) => flows.push(n),
                        CellValue::Error(e) => return Err(e),
                        _ => {}
                    }
                }
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                return Err(ExcelError::Ref);
            }
            for area in r.areas {
                for &s_idx in &area.sheet_indices {
                    let ws = ctx.wb.sheet_by_index(s_idx);
                    let flow = ws.visit_range_non_empty(
                        area.min_row,
                        area.max_row,
                        area.min_col,
                        area.max_col,
                        |_, rec| match ctx.wb.resolve_value(&rec.value) {
                            CellValue::Number(n) => {
                                flows.push(n);
                                ControlFlow::Continue(())
                            }
                            CellValue::Error(e) => ControlFlow::Break(e),
                            _ => ControlFlow::Continue(()),
                        },
                    );
                    if let ControlFlow::Break(e) = flow {
                        return Err(e);
                    }
                }
            }
        }
        EvalValue::Missing | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            return Err(ExcelError::Value);
        }
    }
    super::excel_formula_xll_calc::excel_mirr_f64(&flows, fin_rate, reinv_rate)
        .map_err(map_calc_err_fin)
}

fn fn_effect(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let r = atp_num_req(args, 0, ctx)?;
    let n = f64_to_i64_finite(atp_num_req(args, 1, ctx)?)?;
    if r <= 0.0 || n < 1 {
        return Err(ExcelError::Num);
    }
    // Exact EXCEL.EXE 20468 `0x0143aef1..=0x0143af8f` (`ev_fab93a766402f579c00051e63084464ca0f9cb4659853e6c0c09a132114f5b23`):
    // evaluates `(1 + r / n)^n - 1` on the stateful ATP ALU, checking `[esi + 8]` at `0x0143af4d` & `0x0143af74`.
    let nf = n as f64;
    let mut err = None;
    let q = super::excel_formula_xll_calc::excel_atp_div_err(r, nf, &mut err);
    let base = super::excel_formula_xll_calc::excel_atp_add_err(q, 1.0, &mut err);
    let pw = super::excel_formula_xll_calc::excel_atp_pow_err(base, nf, &mut err)
        .map_err(|_| ExcelError::Num)?;
    let eff = super::excel_formula_xll_calc::excel_atp_sub_err(pw, 1.0, &mut err);
    if err.is_some() {
        Err(ExcelError::Num)
    } else {
        Ok(eff)
    }
}

fn fn_nominal(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let r = atp_num_req(args, 0, ctx)?;
    let n = f64_to_i64_finite(atp_num_req(args, 1, ctx)?)?;
    if r <= 0.0 || n < 1 {
        return Err(ExcelError::Num);
    }
    // Exact EXCEL.EXE 20468 `0x0143ae60..=0x0143aed2` (`ev_fab93a766402f579c00051e63084464ca0f9cb4659853e6c0c09a132114f5b23`):
    // evaluates `((1 + r)^(1 / n) - 1) * n` on the stateful ATP ALU, checking `[esi + 8]` at `0x0143ae85` & `0x0143aeb7`.
    let nf = n as f64;
    let mut err = None;
    let base = super::excel_formula_xll_calc::excel_atp_add_err(r, 1.0, &mut err);
    let inv_n = super::excel_formula_xll_calc::excel_atp_div_err(1.0, nf, &mut err);
    let pw = super::excel_formula_xll_calc::excel_atp_pow_err(base, inv_n, &mut err)
        .map_err(|_| ExcelError::Num)?;
    let diff = super::excel_formula_xll_calc::excel_atp_sub_err(pw, 1.0, &mut err);
    let res = super::excel_formula_xll_calc::excel_atp_mul_err(diff, nf, &mut err);
    if err.is_some() {
        Err(ExcelError::Num)
    } else {
        Ok(res)
    }
}

fn fn_fvschedule(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    // P45-T04 & P53-T04 (`EXCEL.EXE 20468` `0x0143ab20 -> 0x01435ac5 -> 0x00eb61eb`,
    // `rgfn 0x02cce614`, `ev_41987ded2c8538a2559747dc548b8db173b157fe6e23258633148a06847e3e2a`,
    // `ev_1de67fe874c9a8f258b559ffd3abc92b9d7f27746f60c9e3c997a774c5550905`):
    // Routes `schedule` (`args[1]`) through ATP Stage-1 `CoerceMulti` (`eval_atp_array_arg`),
    // coercing scalar / `1x1` `Ref` numeric text and `Empty -> [0.0]` (which executes the
    // subnormal-flushing `1.0 * principal` multiply), while multi-cell `Ref` / `Array` skips
    // `Empty` and rejects `Text`/`Bool` with `#VALUE!`.
    let mut principal = atp_num_req(args, 0, ctx)?;
    let grid = eval_atp_array_arg(args[1].as_ref(), ctx)?;
    for row in grid {
        for cell in row {
            match cell {
                CellValue::Empty => {}
                CellValue::Number(r) => {
                    // P44-T03: Exact `EXCEL.EXE 20468` `FVSCHEDULE` (`0x0143ab20`, `0x0143ac93`,
                    // `0x0143acbd`, `0x005bd0db`, `0x005bd080`,
                    // `ev_41987ded2c8538a2559747dc548b8db173b157fe6e23258633148a06847e3e2a`,
                    // `ev_2ac88e258bd3d1536f3f39e37481cf361d6a32d504abd6f02866b5e9a9d7089e`):
                    // evaluates `factor = AtpAlu::add(r, 1.0)` and `principal = AtpAlu::mul(factor, principal)`,
                    // never checking `[alu + 8]` at loop exit (so `> DBL_MAX` overflow stores `0.0`, not `#NUM!`).
                    let factor = super::excel_formula_xll_calc::excel_atp_add_f64(r, 1.0);
                    principal = super::excel_formula_xll_calc::excel_atp_mul_f64(factor, principal);
                }
                CellValue::Error(e) => return Err(e),
                _ => return Err(ExcelError::Value),
            }
        }
    }
    Ok(principal)
}

fn fn_pduration(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    let r = num_req(args, 0, ctx)?;
    let pv = num_req(args, 1, ctx)?;
    let fv = num_req(args, 2, ctx)?;
    if r <= 0.0 || pv <= 0.0 || fv <= 0.0 {
        return Err(ExcelError::Num);
    }
    let ln_fv = super::excel_formula_xll_calc::excel_ln_f64(fv).map_err(map_calc_err_fin)?;
    let ln_pv = super::excel_formula_xll_calc::excel_ln_f64(pv).map_err(map_calc_err_fin)?;
    let num = super::excel_formula_xll_calc::excel_sub_f64_x87(ln_fv, ln_pv);
    let one_p_r = super::excel_formula_xll_calc::excel_add_f64_x87(1.0, r);
    let den = super::excel_formula_xll_calc::excel_ln_f64(one_p_r).map_err(map_calc_err_fin)?;
    super::excel_formula_xll_calc::excel_div_f64(num, den).map_err(map_calc_err_fin)
}

fn fn_rri(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    let nper = num_req(args, 0, ctx)?;
    let pv = num_req(args, 1, ctx)?;
    let fv = num_req(args, 2, ctx)?;
    super::excel_formula_xll_calc::excel_rri_f64(nper, pv, fv).map_err(map_calc_err_fin)
}

fn fn_sln(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    let cost = num_req(args, 0, ctx)?;
    let salvage = num_req(args, 1, ctx)?;
    let life = num_req(args, 2, ctx)?;
    super::excel_formula_xll_calc::excel_sln_f64(cost, salvage, life).map_err(map_calc_err_fin)
}

fn fn_syd(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 4 {
        return Err(ExcelError::Value);
    }
    let cost = num_req(args, 0, ctx)?;
    let salvage = num_req(args, 1, ctx)?;
    let life = num_req(args, 2, ctx)?;
    let per = num_req(args, 3, ctx)?;
    super::excel_formula_xll_calc::excel_syd_f64(cost, salvage, life, per).map_err(map_calc_err_fin)
}

fn fn_db(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let cost = num_req(args, 0, ctx)?;
    let salvage = num_req(args, 1, ctx)?;
    let life = num_req(args, 2, ctx)?;
    let period = num_req(args, 3, ctx)?;
    let month = num_opt_empty_zero(args, 4, ctx, 12.0)?;
    super::excel_formula_xll_calc::excel_db_f64(cost, salvage, life, period, month)
        .map_err(map_calc_err_fin)
}

fn fn_ddb(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let cost = num_req(args, 0, ctx)?;
    let salvage = num_req(args, 1, ctx)?;
    let life = num_req(args, 2, ctx)?;
    let period = num_req(args, 3, ctx)?;
    let factor = num_opt_empty_zero(args, 4, ctx, 2.0)?;
    super::excel_formula_xll_calc::excel_ddb_f64(cost, salvage, life, period, factor)
        .map_err(map_calc_err_fin)
}

fn fn_vdb(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 5 || args.len() > 7 {
        return Err(ExcelError::Value);
    }
    let cost = num_req(args, 0, ctx)?;
    let salvage = num_req(args, 1, ctx)?;
    let life = num_req(args, 2, ctx)?;
    let start = num_req(args, 3, ctx)?;
    let end = num_req(args, 4, ctx)?;
    let factor = num_opt_empty_zero(args, 5, ctx, 2.0)?;
    let no_switch = match args.get(6).and_then(|o| o.as_ref()) {
        Some(e) => coerce_to_bool(&super::eval::eval_to_scalar(e, ctx))?,
        None => false,
    };
    super::excel_formula_xll_calc::excel_vdb_f64(cost, salvage, life, start, end, factor, no_switch)
        .map_err(map_calc_err_fin)
}

#[inline]
fn is_gregorian_leap(y: i32) -> bool {
    (y % 4 == 0) && ((y % 100 != 0) || (y % 400 == 0))
}

/// Exact Safe Rust port of `EXCEL.EXE` `AMOR_DAYS_BETWEEN` (`0x014378be` -> `0x014354b9`) and
/// `AMOR_DAYS_IN_YEAR` (`0x01435686` -> `0x01437347`), decoding `ParseDateArg` (`0x00d1bba8`)
/// serials under the workbook's active `date_1904` calendar flag (`0x006e1dc2`).
fn amor_days_and_year(
    date_purch: i64,
    first_per: i64,
    basis: i64,
    date_1904: bool,
) -> Result<(f64, f64), ExcelError> {
    let days_in_year = match basis {
        0 | 4 => 360.0,
        3 => 365.0,
        1 => {
            let (y1, _, _) = serial_to_date(date_purch, date_1904)?;
            if is_gregorian_leap(y1) {
                366.0
            } else {
                365.0
            }
        }
        _ => return Err(ExcelError::Num),
    };
    let days_p0 = match basis {
        0 => days_basis_mode(date_purch, first_per, 0, 2, date_1904)?,
        4 => days_basis_mode(date_purch, first_per, 4, 0, date_1904)?,
        1 | 3 => {
            let (y1, m1, d1) = serial_to_date(date_purch, date_1904)?;
            let (y2, m2, d2) = serial_to_date(first_per, date_1904)?;
            let s1 = if is_gregorian_leap(y1) && m1 == 2 && d1 >= 28 {
                date_to_serial(y1 as i64, 2, 28, date_1904)?
            } else {
                date_purch
            };
            let s2 = if is_gregorian_leap(y2) && m2 == 2 && d2 >= 28 {
                date_to_serial(y2 as i64, 2, 28, date_1904)?
            } else {
                first_per
            };
            (s2 - s1) as f64
        }
        _ => return Err(ExcelError::Num),
    };
    Ok((days_p0, days_in_year))
}

fn fn_amor(args: &[Option<Expr>], ctx: &EvalContext<'_>, deg: bool) -> Result<f64, ExcelError> {
    if args.len() < 6 || args.len() > 7 {
        return Err(ExcelError::Value);
    }
    let cost = atp_num_req(args, 0, ctx)?;
    let date_purch = atp_date_req(args, 1, ctx)?;
    let first_per = atp_date_req(args, 2, ctx)?;
    let salvage = atp_num_req(args, 3, ctx)?;
    let period = atp_num_req(args, 4, ctx)?;
    let rate = atp_num_req(args, 5, ctx)?;
    let basis = basis_opt(args, 6, ctx)?;
    if cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || !period.is_finite()
        || period < 0.0
        || rate <= 0.0
        || date_purch > first_per
        || basis == 2
    {
        return Err(ExcelError::Num);
    }
    let (days_p0, days_in_year) =
        amor_days_and_year(date_purch, first_per, basis, ctx.date_1904())?;
    if !deg {
        return super::excel_formula_xll_calc::excel_amorlinc_f64_raw(
            cost,
            salvage,
            period,
            rate,
            days_p0,
            days_in_year,
        )
        .map_err(map_calc_err_fin);
    }
    super::excel_formula_xll_calc::excel_amordegrc_f64_raw(
        cost,
        salvage,
        period,
        rate,
        days_p0,
        days_in_year,
    )
    .map_err(map_calc_err_fin)
}

fn fn_dollarde(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let dollar = atp_num_req(args, 0, ctx)?;
    let frac = atp_num_req(args, 1, ctx)?;
    super::excel_formula_xll_calc::excel_dollarde_f64(dollar, frac).map_err(map_calc_err_fin)
}

fn fn_dollarfr(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let dollar = atp_num_req(args, 0, ctx)?;
    let frac = atp_num_req(args, 1, ctx)?;
    super::excel_formula_xll_calc::excel_dollarfr_f64(dollar, frac).map_err(map_calc_err_fin)
}

// ============================================================================
// Financial: Coupons, Bills, Bonds
// ============================================================================

fn add_months_eom(
    serial: i64,
    months_delta: i32,
    pin_eom: bool,
    date_1904: bool,
) -> Result<i64, ExcelError> {
    let (y, m, d) = serial_to_date(serial, date_1904)?;
    let total_m = (y as i64) * 12 + (m as i64 - 1) + (months_delta as i64);
    let ny = total_m.div_euclid(12);
    let nm = (total_m.rem_euclid(12) + 1) as u32;
    let max_d = excel_days_in_month(ny as i32, nm, date_1904);
    let nd = if pin_eom { max_d } else { d.min(max_d) };
    date_to_serial(ny, nm as i64, nd as i64, date_1904)
}

fn coupon_schedule(
    settlement: i64,
    maturity: i64,
    freq: i64,
    date_1904: bool,
) -> Result<(i64, i64, i64), ExcelError> {
    if settlement >= maturity {
        return Err(ExcelError::Num);
    }
    let (my, mm, md) = serial_to_date(maturity, date_1904)?;
    let pin_eom = md == excel_days_in_month(my, mm, date_1904);
    let step_months = (12 / freq) as i32;
    let mut k = 0i32;
    let mut ncd = maturity;
    loop {
        k += 1;
        let prev = add_months_eom(maturity, -k * step_months, pin_eom, date_1904)?;
        if prev <= settlement {
            return Ok((prev, ncd, k as i64));
        }
        ncd = prev;
    }
}

fn days_basis_mode(
    s1: i64,
    s2: i64,
    basis: i64,
    mode: u8,
    date_1904: bool,
) -> Result<f64, ExcelError> {
    if s1 == s2 {
        return Ok(0.0);
    }
    match basis {
        0 => {
            // Exact `EXCEL.EXE` `Us30360` (`0x00d3c3a8` -> `0x00d3c44b..0x00d3c5a5`):
            // 1. If `d2 == Feb EOM` and (`d1 == Feb EOM` || `mode == 3`), set `d2 = 30`.
            // 2. If `d2 == 31` and (`d1 >= 30` || `mode == 3`), set `d2 = 30`.
            // 3. If `d1 == 31` or `d1 == Feb EOM`, set `d1 = 30`.
            let (y1, m1, mut d1) = serial_to_date(s1, date_1904)?;
            let (y2, m2, mut d2) = serial_to_date(s2, date_1904)?;
            let d1_feb_eom = m1 == 2 && d1 == excel_days_in_month(y1, 2, date_1904);
            let d2_feb_eom = m2 == 2 && d2 == excel_days_in_month(y2, 2, date_1904);
            if d2_feb_eom && (d1_feb_eom || mode == 3) {
                d2 = 30;
            }
            if d2 == 31 && (d1 >= 30 || mode == 3) {
                d2 = 30;
            }
            if d1 == 31 || d1_feb_eom {
                d1 = 30;
            }
            Ok(((y2 - y1) * 360 + (m2 as i32 - m1 as i32) * 30 + (d2 as i32 - d1 as i32)) as f64)
        }
        1..=3 => Ok((s2 - s1) as f64),
        4 => {
            let (y1, m1, mut d1) = serial_to_date(s1, date_1904)?;
            let (y2, m2, mut d2) = serial_to_date(s2, date_1904)?;
            if d1 == 31 {
                d1 = 30;
            }
            if d2 == 31 {
                d2 = 30;
            }
            Ok(((y2 - y1) * 360 + (m2 as i32 - m1 as i32) * 30 + (d2 as i32 - d1 as i32)) as f64)
        }
        _ => Err(ExcelError::Num),
    }
}

fn days_basis(s1: i64, s2: i64, basis: i64, date_1904: bool) -> Result<f64, ExcelError> {
    days_basis_mode(s1, s2, basis, 0, date_1904)
}

/// Exact Safe Rust port of `EXCEL.EXE` `0x01435702` (`YieldYearsHelper`), called by
/// `YIELD` (`0x014379be`) and `ODDFYIELD` (`0x0143696b`) for initial-guess year fraction.
fn yield_years_frac(s1: i64, s2: i64, basis: i64, date_1904: bool) -> Result<f64, ExcelError> {
    if s1 >= s2 {
        return Err(ExcelError::Num);
    }
    let (y1, m1, d1) = serial_to_date(s1, date_1904)?;
    let (y2, m2, d2) = serial_to_date(s2, date_1904)?;
    // Exact `EXCEL.EXE 0x01435702 -> 0x00c370f2` (`ev_ca33de5930101`): passes `d1` UNCLAMPED
    // to `DateSerial`, rolling `2029-02-29` over to `2029-03-01` across all 5 bases (`0..=4`).
    let (whole, anchor) = if m2 > m1 || (m2 == m1 && d2 >= d1) {
        let w = (y2 - y1) as f64;
        if m1 == m2 && d1 == d2 {
            return Ok(w);
        }
        (
            w,
            date_to_serial(y2 as i64, m1 as i64, d1 as i64, date_1904)?,
        )
    } else {
        let w = ((y2 - y1) - 1) as f64;
        let ay = y2 - 1;
        (
            w,
            date_to_serial(ay as i64, m1 as i64, d1 as i64, date_1904)?,
        )
    };
    let rem = days_basis_mode(anchor, s2, basis, 0, date_1904)?;
    let denom = match basis {
        0 | 2 | 4 => 360.0,
        3 => 365.0,
        1 => {
            if excel_is_leap_year(y2, date_1904) {
                366.0
            } else {
                365.0
            }
        }
        _ => return Err(ExcelError::Num),
    };
    Ok(super::excel_formula_xll_calc::excel_x87_add_pc64(
        super::excel_formula_xll_calc::excel_x87_div_pc64(rem, denom),
        whole,
    ))
}

fn coup_days_len(pcd: i64, ncd: i64, freq: i64, basis: i64) -> Result<f64, ExcelError> {
    match basis {
        0 | 2 | 4 => Ok(360.0 / (freq as f64)),
        1 => Ok((ncd - pcd) as f64),
        3 => Ok(365.0 / (freq as f64)),
        _ => Err(ExcelError::Num),
    }
}

fn basis1_year_days(s1: i64, s2: i64, date_1904: bool) -> Result<f64, ExcelError> {
    let (eff_lo, eff_hi) = if s1 <= s2 { (s1, s2) } else { (s2, s1) };
    let (y1, m1, d1) = serial_to_date(eff_lo, date_1904)?;
    let (y2, m2, d2) = serial_to_date(eff_hi, date_1904)?;
    let is_greg_leap = |y: i32| (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
    if y1 == y2 {
        Ok(if is_greg_leap(y1) { 366.0 } else { 365.0 })
    } else if y2 == y1 + 1 && (m2 < m1 || (m2 == m1 && d2 <= d1)) {
        let feb29_in_y1 = is_greg_leap(y1) && (m1 < 2 || (m1 == 2 && d1 <= 29));
        let feb29_in_y2 = is_greg_leap(y2) && (m2 > 2 || (m2 == 2 && d2 == 29));
        Ok(if feb29_in_y1 || feb29_in_y2 {
            366.0
        } else {
            365.0
        })
    } else {
        let mut total = 0.0;
        for y in y1..=y2 {
            total += if is_greg_leap(y) { 366.0 } else { 365.0 };
        }
        Ok(total / ((y2 - y1 + 1) as f64))
    }
}

fn days_and_base(s1: i64, s2: i64, basis: i64, date_1904: bool) -> Result<(f64, f64), ExcelError> {
    match basis {
        0 => Ok((days_basis(s1, s2, 0, date_1904)?, 360.0)),
        1 => Ok(((s2 - s1) as f64, basis1_year_days(s1, s2, date_1904)?)),
        2 => Ok(((s2 - s1) as f64, 360.0)),
        3 => Ok(((s2 - s1) as f64, 365.0)),
        4 => Ok((days_basis(s1, s2, 4, date_1904)?, 360.0)),
        _ => Err(ExcelError::Num),
    }
}

#[derive(Clone, Copy)]
enum CoupDateOp {
    Pcd,
    Ncd,
    Num,
    DayBs,
    Days,
    DaysNc,
}

fn fn_coup_date(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    op: CoupDateOp,
) -> Result<f64, ExcelError> {
    if args.len() < 3 || args.len() > 4 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let freq = freq_req(args, 2, ctx)?;
    let basis = basis_opt(args, 3, ctx)?;
    let date_1904 = ctx.date_1904();
    if matches!(op, CoupDateOp::Days) {
        if set >= mat {
            return Err(ExcelError::Num);
        }
        // Exact EXCEL.EXE CoupCalc op=5 (0x01434831): pre-step mat backward with pin_eom=false.
        let step_m = (12 / freq) as i32;
        let mut cur = mat;
        loop {
            let prev = add_months_eom(cur, -step_m, false, date_1904)?;
            if prev > set {
                cur = prev;
            } else {
                break;
            }
        }
        let (pcd_d, ncd_d, _) = coupon_schedule(set, cur, freq, date_1904)?;
        return coup_days_len(pcd_d, ncd_d, freq, basis);
    }
    let (pcd, ncd, num) = coupon_schedule(set, mat, freq, date_1904)?;
    let adj_1904 = if date_1904 { 1462 } else { 0 };
    Ok(match op {
        CoupDateOp::Pcd => (pcd - adj_1904) as f64,
        CoupDateOp::Ncd => (ncd - adj_1904) as f64,
        CoupDateOp::Num => num as f64,
        CoupDateOp::DayBs => days_basis_mode(pcd, set, basis, 1, date_1904)?,
        CoupDateOp::Days => coup_days_len(pcd, ncd, freq, basis)?,
        CoupDateOp::DaysNc => match basis {
            // P37-T10: Excel 16 `COUPDAYSNC` basis 0 (US 30/360) computes `E - A`, whereas
            // basis 4 (European 30E/360) computes `days_30e_360(set, ncd)` directly.
            0 => coup_days_len(pcd, ncd, freq, 0)? - days_basis_mode(pcd, set, 0, 1, date_1904)?,
            4 => days_basis_mode(set, ncd, 4, 0, date_1904)?,
            _ => (ncd - set) as f64,
        },
    })
}

fn fn_accrint(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 6 || args.len() > 8 {
        return Err(ExcelError::Value);
    }
    let issue = atp_date_req(args, 0, ctx)?;
    let first_int = atp_date_req(args, 1, ctx)?;
    let set = atp_date_req(args, 2, ctx)?;
    let rate = atp_num_req(args, 3, ctx)?;
    let par = atp_num_opt(args, 4, ctx, 1000.0)?;
    let freq = freq_req(args, 5, ctx)?;
    let basis = basis_opt(args, 6, ctx)?;
    let calc_method = match args.get(7).and_then(|o| o.as_ref()) {
        Some(e) => coerce_to_bool(&super::eval::eval_to_scalar(e, ctx))?,
        None => true,
    };
    if rate <= 0.0 || par <= 0.0 || issue >= set {
        return Err(ExcelError::Num);
    }
    let d1904 = ctx.date_1904();
    let step_m = (12 / freq) as i32;
    let (fy, fm, fd) = serial_to_date(first_int, d1904)?;
    let pin_eom = fd == excel_days_in_month(fy, fm, d1904);

    // Exact EXCEL.EXE Accrint_0x014383e0: locate q_prev containing settle (if calc_method)
    // or anchored at first_int, compute den0 via CoupCalc(op=5, mat=first_int)
    // (`0x01438859..0x01438868`), and accumulate backward until q_prev <= issue.
    let first_prev = add_months_eom(first_int, -step_m, pin_eom, d1904)?;
    let mut q_prev = if set > first_int && calc_method {
        let mut qe = first_int;
        let mut qp = first_prev;
        let mut k = 0i32;
        while qe < set {
            qp = qe;
            k += 1;
            qe = add_months_eom(first_int, k * step_m, pin_eom, d1904)?;
        }
        qp
    } else {
        first_prev
    };

    let (d_start, mode0) = if issue > q_prev {
        (issue, 0u8)
    } else {
        (q_prev, 1u8)
    };
    let num0 = days_basis_mode(d_start, set, basis, mode0, d1904)?;
    let den0 = coup_days_len(first_prev, first_int, freq, basis)?;
    if den0 <= 0.0 {
        return Err(ExcelError::Num);
    }
    let mut sum = num0 / den0;

    while q_prev > issue {
        let prev2 = add_months_eom(q_prev, -step_m, pin_eom, d1904)?;
        if issue > prev2 {
            let num = days_basis_mode(issue, q_prev, basis, 2, d1904)?;
            let den = coup_days_len(prev2, q_prev, freq, basis)?;
            if den <= 0.0 {
                return Err(ExcelError::Num);
            }
            sum += num / den;
        } else {
            sum += 1.0;
        }
        q_prev = prev2;
    }

    Ok(super::excel_formula_xll_calc::excel_atp_mul_f64(
        super::excel_formula_xll_calc::excel_atp_mul_f64(
            par,
            super::excel_formula_xll_calc::excel_atp_div_f64(rate, freq as f64),
        ),
        sum,
    ))
}

fn fn_accrintm(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let issue = atp_date_req(args, 0, ctx)?;
    let set = atp_date_req(args, 1, ctx)?;
    let rate = atp_num_req(args, 2, ctx)?;
    let par = atp_num_opt(args, 3, ctx, 1000.0)?;
    let basis = basis_opt(args, 4, ctx)?;
    if rate <= 0.0 || par <= 0.0 || issue >= set {
        return Err(ExcelError::Num);
    }
    let (a_days, b_days) = days_and_base(issue, set, basis, ctx.date_1904())?;
    Ok(super::excel_formula_xll_calc::excel_atp_mul_f64(
        super::excel_formula_xll_calc::excel_atp_mul_f64(par, rate),
        super::excel_formula_xll_calc::excel_atp_div_f64(a_days, b_days),
    ))
}

fn fn_disc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let pr = atp_num_req(args, 2, ctx)?;
    let red = atp_num_req(args, 3, ctx)?;
    let basis = basis_opt(args, 4, ctx)?;
    if set >= mat || pr <= 0.0 || red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (dsm, b_days) = days_and_base(set, mat, basis, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_disc_f64(b_days, dsm, pr, red).map_err(map_calc_err_fin)
}

fn fn_intrate(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let inv = atp_num_req(args, 2, ctx)?;
    let red = atp_num_req(args, 3, ctx)?;
    let basis = basis_opt(args, 4, ctx)?;
    if set >= mat || inv <= 0.0 || red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (dsm, b_days) = days_and_base(set, mat, basis, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_intrate_yielddisc_f64(b_days, dsm, inv, red)
        .map_err(map_calc_err_fin)
}

fn fn_received(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let inv = atp_num_req(args, 2, ctx)?;
    let disc = atp_num_req(args, 3, ctx)?;
    let basis = basis_opt(args, 4, ctx)?;
    if set >= mat || inv <= 0.0 || disc <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (dsm, b_days) = days_and_base(set, mat, basis, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_received_f64(b_days, dsm, inv, disc)
        .map_err(map_calc_err_fin)
}

fn fn_pricedisc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let disc = atp_num_req(args, 2, ctx)?;
    let red = atp_num_req(args, 3, ctx)?;
    let basis = basis_opt(args, 4, ctx)?;
    if set >= mat || disc <= 0.0 || red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (dsm, b_days) = days_and_base(set, mat, basis, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_pricedisc_f64(disc, red, dsm, b_days)
        .map_err(map_calc_err_fin)
}

fn fn_yielddisc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 4 || args.len() > 5 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let pr = atp_num_req(args, 2, ctx)?;
    let red = atp_num_req(args, 3, ctx)?;
    let basis = basis_opt(args, 4, ctx)?;
    if set >= mat || pr <= 0.0 || red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (dsm, b_days) = days_and_base(set, mat, basis, ctx.date_1904())?;
    super::excel_formula_xll_calc::excel_intrate_yielddisc_f64(b_days, dsm, pr, red)
        .map_err(map_calc_err_fin)
}

fn fn_pricemat(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 5 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let issue = atp_date_req(args, 2, ctx)?;
    let rate = atp_num_req(args, 3, ctx)?;
    let yld = atp_num_req(args, 4, ctx)?;
    let basis = basis_opt(args, 5, ctx)?;
    if set >= mat || issue > set || rate < 0.0 || yld < 0.0 {
        return Err(ExcelError::Num);
    }
    let d1904 = ctx.date_1904();
    let (a_days, b_days) = days_and_base(issue, set, basis, d1904)?;
    let dim_days = days_basis_mode(issue, mat, basis, 0, d1904)?;
    use super::excel_formula_xll_calc::{
        excel_atp_add_f64 as aadd, excel_atp_div_f64 as adiv, excel_atp_mul_f64 as amul,
        excel_atp_sub_f64 as asub,
    };
    let dsm_days = asub(dim_days, a_days);
    let num = aadd(amul(amul(adiv(dim_days, b_days), rate), 100.0), 100.0);
    let den = aadd(amul(adiv(dsm_days, b_days), yld), 1.0);
    let acc = amul(amul(adiv(a_days, b_days), rate), 100.0);
    Ok(asub(adiv(num, den), acc))
}

fn fn_yieldmat(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 5 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let issue = atp_date_req(args, 2, ctx)?;
    let rate = atp_num_req(args, 3, ctx)?;
    let pr = atp_num_req(args, 4, ctx)?;
    let basis = basis_opt(args, 5, ctx)?;
    if set >= mat || issue > set || rate < 0.0 || pr <= 0.0 {
        return Err(ExcelError::Num);
    }
    let d1904 = ctx.date_1904();
    let (a_days, b_days) = days_and_base(issue, set, basis, d1904)?;
    let dim_days = days_basis_mode(issue, mat, basis, 0, d1904)?;
    super::excel_formula_xll_calc::excel_yieldmat_f64(a_days, dim_days, b_days, rate, pr)
        .map_err(map_calc_err_fin)
}

#[derive(Clone, Copy)]
struct BondParams {
    set: i64,
    mat: i64,
    rate: f64,
    red: f64,
    freq: i64,
    basis: i64,
    date_1904: bool,
}

fn bond_price_calc(p: BondParams, yld: f64) -> Result<f64, ExcelError> {
    let (pcd, ncd, n) = coupon_schedule(p.set, p.mat, p.freq, p.date_1904)?;
    let e = coup_days_len(pcd, ncd, p.freq, p.basis)?;
    let a = days_basis_mode(pcd, p.set, p.basis, 1, p.date_1904)?;
    let ff = p.freq as f64;
    let base = super::excel_formula_xll_calc::excel_atp_add_f64(
        super::excel_formula_xll_calc::excel_atp_div_f64(yld, ff),
        1.0,
    );
    if base <= 0.0 {
        return Err(ExcelError::Num);
    }
    super::excel_formula_xll_calc::excel_price_core_f64(n as f64, e, a, p.rate, yld, p.red, ff)
        .map_err(map_calc_err_fin)
}

fn fn_price(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 6 || args.len() > 7 {
        return Err(ExcelError::Value);
    }
    let params = BondParams {
        set: atp_date_req(args, 0, ctx)?,
        mat: atp_date_req(args, 1, ctx)?,
        rate: atp_num_req(args, 2, ctx)?,
        red: atp_num_req(args, 4, ctx)?,
        freq: freq_req(args, 5, ctx)?,
        basis: basis_opt(args, 6, ctx)?,
        date_1904: ctx.date_1904(),
    };
    let yld = atp_num_req(args, 3, ctx)?;
    if params.rate < 0.0 || yld < 0.0 || params.red <= 0.0 {
        return Err(ExcelError::Num);
    }
    bond_price_calc(params, yld)
}

fn fn_yield(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 6 || args.len() > 7 {
        return Err(ExcelError::Value);
    }
    let params = BondParams {
        set: atp_date_req(args, 0, ctx)?,
        mat: atp_date_req(args, 1, ctx)?,
        rate: atp_num_req(args, 2, ctx)?,
        red: atp_num_req(args, 4, ctx)?,
        freq: freq_req(args, 5, ctx)?,
        basis: basis_opt(args, 6, ctx)?,
        date_1904: ctx.date_1904(),
    };
    let pr = atp_num_req(args, 3, ctx)?;
    if params.rate < 0.0 || pr <= 0.0 || params.red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (pcd, ncd, n) = coupon_schedule(params.set, params.mat, params.freq, params.date_1904)?;
    // P27-FIN-02: Exact `EXCEL.EXE` `Yield_Leaf` (`0x014379be` -> `0x01437ab3..0x01437af2`, `ev_55cf4ad67634b`):
    // when `n <= 1`, `e` uses `days_basis_mode(pcd, mat, basis, 3)` for bases 2 & 3, and `dsr`
    // uses `days_basis_mode(set, mat, basis, 2)` for ALL bases 0..=4 (not `e - a`).
    let e = if n <= 1 && (params.basis == 2 || params.basis == 3) {
        days_basis_mode(pcd, params.mat, params.basis, 3, params.date_1904)?
    } else {
        coup_days_len(pcd, ncd, params.freq, params.basis)?
    };
    let a = days_basis_mode(pcd, params.set, params.basis, 1, params.date_1904)?;
    let dsr = if n <= 1 {
        days_basis_mode(params.set, params.mat, params.basis, 2, params.date_1904)?
    } else {
        match params.basis {
            0 | 4 => e - a,
            _ => (ncd - params.set) as f64,
        }
    };
    let yf = yield_years_frac(params.set, params.mat, params.basis, params.date_1904)?;
    if let Ok(y_exact) = super::excel_formula_xll_calc::excel_yield_core_f64(
        super::excel_formula_xll_calc::ExcelYieldInputs {
            n_cpn: n as f64,
            e_days: e,
            a_days: a,
            dsr,
            yf,
            rate: params.rate,
            pr,
            redemption: params.red,
            freq: params.freq as f64,
        },
    ) {
        return Ok(y_exact);
    }
    let f = |y: f64| bond_price_calc(params, y).unwrap_or(f64::NAN) - pr;
    let mut y = params.rate.max(0.05);
    for _ in 0..80 {
        let val = f(y);
        if val.abs() < 1e-10 {
            return Ok(y);
        }
        let h = 1e-6;
        let df = (f(y + h) - f(y - h)) / (2.0 * h);
        if !df.is_finite() || df.abs() < 1e-15 {
            break;
        }
        let next = y - val / df;
        if !next.is_finite() {
            break;
        }
        if (next - y).abs() < 1e-11 {
            return Ok(next);
        }
        y = next.max(-0.99 * params.freq as f64);
    }

    let ff = params.freq as f64;
    let samples = [
        -0.95 * ff,
        -0.5 * ff,
        -0.1,
        0.0,
        0.05,
        0.15,
        0.5,
        1.5,
        5.0,
        20.0,
    ];
    for w in samples.windows(2) {
        let mut a = w[0];
        let mut b = w[1];
        let mut fa = f(a);
        let fb = f(b);
        if fa.is_finite() && fb.is_finite() && fa * fb <= 0.0 {
            for _ in 0..100 {
                let m = 0.5 * (a + b);
                let fm = f(m);
                if !fm.is_finite() {
                    break;
                }
                if fm.abs() < 1e-11 || (b - a) < 1e-12 {
                    return Ok(m);
                }
                if fa * fm <= 0.0 {
                    b = m;
                } else {
                    a = m;
                    fa = fm;
                }
            }
        }
    }
    Err(ExcelError::Num)
}

fn fn_duration(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    modified: bool,
) -> Result<f64, ExcelError> {
    if args.len() < 5 || args.len() > 6 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let coup = atp_num_req(args, 2, ctx)?;
    let yld = atp_num_req(args, 3, ctx)?;
    let freq = freq_req(args, 4, ctx)?;
    let basis = basis_opt(args, 5, ctx)?;
    if coup < 0.0 || yld < 0.0 {
        return Err(ExcelError::Num);
    }
    let d1904 = ctx.date_1904();
    let (pcd, ncd, n) = coupon_schedule(set, mat, freq, d1904)?;
    let e = coup_days_len(pcd, ncd, freq, basis)?;
    let a = days_basis_mode(pcd, set, basis, 1, d1904)?;
    super::excel_formula_xll_calc::excel_duration_core_f64(
        n as f64,
        e,
        a,
        coup,
        yld,
        freq as f64,
        modified,
    )
    .map_err(map_calc_err_fin)
}

#[derive(Clone, Copy)]
enum TbillOp {
    Eq,
    Price,
    Yield,
}

fn fn_tbill(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: TbillOp) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let val = atp_num_req(args, 2, ctx)?;
    let d1904 = ctx.date_1904();
    let (sy, sm, sd) = serial_to_date(set, d1904)?;
    // P36-T12: Exact EXCEL.EXE `0x0143c4b8..0x0143c559` (`ev_a87b51366fd0e`):
    // `SerialToYmd` (`0x00bf2510`) -> `year += 1` (`0x005bf934`) -> unclamped `DateSerial`
    // (`0x00c370f2`), so `2024-02-29 + 1yr` rolls over to `2025-03-01` (366 days valid).
    let one_yr_later = date_to_serial((sy + 1) as i64, sm as i64, sd as i64, d1904)?;
    let dsm = (mat - set) as f64;
    if set >= mat || one_yr_later < mat || val <= 0.0 {
        return Err(ExcelError::Num);
    }
    match op {
        TbillOp::Price => {
            super::excel_formula_xll_calc::excel_tbill_price_f64(dsm, val).map_err(map_calc_err_fin)
        }
        TbillOp::Yield => Ok(super::excel_formula_xll_calc::excel_tbill_yield_f64(
            dsm, val,
        )),
        TbillOp::Eq => {
            super::excel_formula_xll_calc::excel_tbilleq_f64(dsm, val).map_err(map_calc_err_fin)
        }
    }
}

/// Validates that stepping backward from `mat` by `-12/freq` months (`pin_eom = is_eom(mat)`)
/// hits `first_coup` exactly, returning the number of coupon intervals `n_after` between them.
fn oddf_verify_schedule(
    first_coup: i64,
    mat: i64,
    freq: i64,
    date_1904: bool,
) -> Result<i64, ExcelError> {
    if first_coup >= mat {
        return Err(ExcelError::Num);
    }
    let (my, mm, md) = serial_to_date(mat, date_1904)?;
    let pin_eom = md == excel_days_in_month(my, mm, date_1904);
    let step = (12 / freq) as i32;
    let mut k = 0i32;
    loop {
        k += 1;
        let d = add_months_eom(mat, -k * step, pin_eom, date_1904)?;
        if d == first_coup {
            return Ok(k as i64);
        }
        if d < first_coup {
            return Err(ExcelError::Num);
        }
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `CoupCalc(op=1)` (`0x01434831` `ev_65bf753928e73`, `0x01434a8f..0x01434c3d`):
/// walks FORWARD from `settlement` in `+12/freq` month steps using `pin_eom = is_eom(maturity)`.
/// When `maturity` is end-of-month and `settlement` is not end-of-month, the `+0` month snap
/// advances `cur` to the end of `settlement`'s month and adds `1` to `N_q`.
fn coup_calc_op1_forward(
    settlement: i64,
    maturity: i64,
    freq: i64,
    date_1904: bool,
) -> Result<i64, ExcelError> {
    if settlement == maturity {
        return Ok(0);
    }
    let (my, mm, md) = serial_to_date(maturity, date_1904)?;
    let pin_eom = md == excel_days_in_month(my, mm, date_1904);
    let step_months = (12 / freq) as i32;
    let mut count = 0i64;
    let mut cur = add_months_eom(settlement, 0, pin_eom, date_1904)?;
    if settlement < cur {
        count += 1;
    }
    loop {
        cur = add_months_eom(cur, step_months, pin_eom, date_1904)?;
        if cur >= maturity {
            return Ok(count);
        }
        count += 1;
    }
}

/// Exact Safe Rust port of `Excel_OddfPrice_Leaf` (`0x01435e00`) returning `(price, dprice_dy)`.
fn odd_first_price_and_deriv(
    p: BondParams,
    issue: i64,
    first_coup: i64,
    yld: f64,
) -> Result<(f64, f64), ExcelError> {
    if !(issue <= p.set && p.set < first_coup && first_coup < p.mat)
        || p.rate < 0.0
        || yld < 0.0
        || p.red <= 0.0
    {
        return Err(ExcelError::Num);
    }
    let n_after = oddf_verify_schedule(first_coup, p.mat, p.freq, p.date_1904)?;
    let (pcd_f, ncd_f, _) = coupon_schedule(p.set, first_coup, p.freq, p.date_1904)?;
    let e_days = coup_days_len(pcd_f, ncd_f, p.freq, p.basis)?;
    let (_, _, n_cpn) = coupon_schedule(p.set, p.mat, p.freq, p.date_1904)?;
    let dfc = days_basis_mode(issue, first_coup, p.basis, 2, p.date_1904)?;
    let ff = p.freq as f64;
    use super::excel_formula_xll_calc::{
        excel_atp_add_err as xadd, excel_atp_div_err as xdiv, excel_atp_mul_err as xmul,
        excel_atp_pow_err as xpow, excel_atp_sub_err as xsub,
    };
    let mut err = None;
    let y_over_f = xdiv(yld, ff, &mut err);
    let base_x = xadd(y_over_f, 1.0, &mut err);
    if base_x <= 0.0 {
        return Err(ExcelError::Num);
    }
    if dfc < e_days {
        // P27-FIN-03 + P43-T12: Exact `EXCEL.EXE` `OddfPrice_Short` (`0x01435e00..0x01436324`,
        // 20468 `0x01436cb8..=0x01436f7f`, `ev_9bafb4e3f080ff467844005029a66e204778943f42bc73ffe2c89cd0293ca3f8`,
        // `ev_b4894e8991ca19f2524ca17d27b01a2576536372c25fae1e521c778055dd6653`) stateful ATP ALU + `[ebx+8]` checks.
        let dsc = days_basis_mode(p.set, first_coup, p.basis, 2, p.date_1904)?;
        let a_days = days_basis_mode(issue, p.set, p.basis, 0, p.date_1904)?;
        let t_exp = xdiv(dsc, e_days, &mut err);
        let nf = n_cpn as f64;
        let nm1 = xsub(nf, 1.0, &mut err);
        let exp_red = xadd(nm1, t_exp, &mut err);
        let pow_red = xpow(base_x, exp_red, &mut err).map_err(map_calc_err_fin)?;
        let p_red = xdiv(p.red, pow_red, &mut err);
        // `0x01436d2e..0x01436da4`: `pow1` (`[ebx+8]` check `0x01436d41`), then `((((100.0 * rate) / freq) * dfc) / e_days) / pow1`.
        let pow_c1 = xpow(base_x, t_exp, &mut err).map_err(map_calc_err_fin)?;
        let c1_num = xdiv(
            xmul(
                xdiv(xmul(100.0, p.rate, &mut err), ff, &mut err),
                dfc,
                &mut err,
            ),
            e_days,
            &mut err,
        );
        let p_c1 = xdiv(c1_num, pow_c1, &mut err);
        let mut s_cpn = 0.0_f64;
        for k in 2..=n_cpn {
            let km1 = xsub(k as f64, 1.0, &mut err);
            let ek = xadd(km1, t_exp, &mut err);
            let pk = xpow(base_x, ek, &mut err).map_err(map_calc_err_fin)?;
            let cpn_x = xdiv(xmul(100.0, p.rate, &mut err), ff, &mut err);
            let term = xdiv(cpn_x, pk, &mut err);
            s_cpn = xadd(term, s_cpn, &mut err);
        }
        let r_f = xdiv(p.rate, ff, &mut err);
        let a_e = xdiv(a_days, e_days, &mut err);
        let ar = xmul(a_e, r_f, &mut err);
        let acc = xmul(ar, 100.0, &mut err);
        let sum_pv = xadd(xadd(p_red, p_c1, &mut err), s_cpn, &mut err);
        let price = xsub(sum_pv, acc, &mut err);
        Ok((price, 0.0))
    } else if dfc > e_days {
        // Long odd first coupon (`0x01436329..0x01436960`, 20468 `0x014373c0..=0x01437580`,
        // `ev_4469d9a96133e7133680305310331099f7b9e303f4e12b154c826d6c0711da9e`; exact `dfc == e_days` -> `#NUM!`).
        let (_, _, nc) = coupon_schedule(issue, first_coup, p.freq, p.date_1904)?;
        let step_m = (12 / p.freq) as i32;
        let mut q_end = first_coup;
        let mut sum_dc = 0.0_f64;
        let mut sum_a = 0.0_f64;
        for step in (1..=nc).rev() {
            let q_prev = add_months_eom(q_end, -step_m, false, p.date_1904)?;
            let nl = if p.basis == 1 {
                days_basis_mode(q_prev, q_end, 1, 3, p.date_1904)?
            } else {
                e_days
            };
            let dc = if step < 2 {
                days_basis_mode(issue, q_end, p.basis, 2, p.date_1904)?
            } else {
                nl
            };
            let q_dc = xdiv(dc, nl, &mut err);
            sum_dc = xadd(q_dc, sum_dc, &mut err);
            let d_end = p.set.min(q_end);
            let d_start = issue.max(q_prev);
            let a_seg = if d_start >= d_end {
                0.0
            } else {
                days_basis_mode(d_start, d_end, p.basis, 0, p.date_1904)?
            };
            let q_a = xdiv(a_seg, nl, &mut err);
            sum_a = xadd(q_a, sum_a, &mut err);
            q_end = q_prev;
        }
        let dsc = if p.basis == 2 || p.basis == 3 {
            days_basis_mode(p.set, ncd_f, p.basis, 2, p.date_1904)?
        } else {
            xsub(
                e_days,
                days_basis_mode(pcd_f, p.set, p.basis, 2, p.date_1904)?,
                &mut err,
            )
        };
        let nq = coup_calc_op1_forward(p.set, first_coup, p.freq, p.date_1904)? as f64;
        let t_frac = xdiv(dsc, e_days, &mut err);
        let exp_c1 = xadd(nq, t_frac, &mut err);
        let exp_red = xadd(exp_c1, n_after as f64, &mut err);
        let pow_red = xpow(base_x, exp_red, &mut err).map_err(map_calc_err_fin)?;
        let p_red = xdiv(p.red, pow_red, &mut err);
        let pow_c1 = xpow(base_x, exp_c1, &mut err).map_err(map_calc_err_fin)?;
        let c1_num = xmul(
            xdiv(xmul(100.0, p.rate, &mut err), ff, &mut err),
            sum_dc,
            &mut err,
        );
        let p_c1 = xdiv(c1_num, pow_c1, &mut err);
        let mut s_cpn = 0.0_f64;
        for k in 1..=n_after {
            let k_nq = xadd(k as f64, nq, &mut err);
            let ek = xadd(k_nq, t_frac, &mut err);
            let pk = xpow(base_x, ek, &mut err).map_err(map_calc_err_fin)?;
            let cpn_x = xdiv(xmul(100.0, p.rate, &mut err), ff, &mut err);
            let term = xdiv(cpn_x, pk, &mut err);
            s_cpn = xadd(term, s_cpn, &mut err);
        }
        let cpn_acc = xdiv(xmul(100.0, p.rate, &mut err), ff, &mut err);
        let acc = xmul(cpn_acc, sum_a, &mut err);
        let sum_pv = xadd(xadd(p_red, p_c1, &mut err), s_cpn, &mut err);
        let price = xsub(sum_pv, acc, &mut err);
        Ok((price, 0.0))
    } else {
        // `0x01435fc8` / `0x0143634e`: exact `dfc == e_days` returns `#NUM!`
        Err(ExcelError::Num)
    }
}

fn odd_first_price_calc(
    p: BondParams,
    issue: i64,
    first_coup: i64,
    yld: f64,
) -> Result<f64, ExcelError> {
    let (price, _) = odd_first_price_and_deriv(p, issue, first_coup, yld)?;
    Ok(price)
}

fn fn_oddfprice(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 8 || args.len() > 9 {
        return Err(ExcelError::Value);
    }
    let params = BondParams {
        set: atp_date_req(args, 0, ctx)?,
        mat: atp_date_req(args, 1, ctx)?,
        rate: atp_num_req(args, 4, ctx)?,
        red: atp_num_req(args, 6, ctx)?,
        freq: freq_req(args, 7, ctx)?,
        basis: basis_opt(args, 8, ctx)?,
        date_1904: ctx.date_1904(),
    };
    odd_first_price_calc(
        params,
        atp_date_req(args, 2, ctx)?,
        atp_date_req(args, 3, ctx)?,
        atp_num_req(args, 5, ctx)?,
    )
}

fn fn_oddfyield(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    use super::excel_formula_xll_calc::{
        excel_power, excel_x87_add_pc64 as xadd, excel_x87_div_pc64 as xdiv,
        excel_x87_mul_pc64 as xmul,
    };
    if args.len() < 8 || args.len() > 9 {
        return Err(ExcelError::Value);
    }
    let params = BondParams {
        set: atp_date_req(args, 0, ctx)?,
        mat: atp_date_req(args, 1, ctx)?,
        rate: atp_num_req(args, 4, ctx)?,
        red: atp_num_req(args, 6, ctx)?,
        freq: freq_req(args, 7, ctx)?,
        basis: basis_opt(args, 8, ctx)?,
        date_1904: ctx.date_1904(),
    };
    let issue = atp_date_req(args, 2, ctx)?;
    let first_coup = atp_date_req(args, 3, ctx)?;
    let pr = atp_num_req(args, 5, ctx)?;
    if !(issue <= params.set && params.set < first_coup && first_coup < params.mat)
        || pr <= 0.0
        || params.rate < 0.0
        || params.red <= 0.0
    {
        return Err(ExcelError::Num);
    }
    let _ = oddf_verify_schedule(first_coup, params.mat, params.freq, params.date_1904)?;
    let (pcd_f, ncd_f, _) = coupon_schedule(params.set, first_coup, params.freq, params.date_1904)?;
    let e_days = coup_days_len(pcd_f, ncd_f, params.freq, params.basis)?;
    let (_, _, n_cpn) = coupon_schedule(params.set, params.mat, params.freq, params.date_1904)?;
    let _ = days_basis_mode(issue, first_coup, params.basis, 2, params.date_1904)?;
    let yf = yield_years_frac(params.set, params.mat, params.basis, params.date_1904)?;

    // Exact EXCEL.EXE Excel_OddfYield_Leaf (0x0143696b) initial guess via x87 PC=64
    let d = xadd(pr, -100.0);
    let yf100 = xmul(yf, 100.0);
    let init_den = xadd(xdiv(d, 4.0), xadd(xdiv(xmul(yf, d), 2.0), yf100));
    let mut y = if init_den != 0.0 {
        xdiv(xadd(xmul(xmul(params.rate, yf), 100.0), -d), init_den)
    } else {
        params.rate
    };
    if y < 0.0 {
        y = 0.0;
    }

    let ff = params.freq as f64;
    let nf = n_cpn as f64;
    // Exact unified EXCEL.EXE `0x01436bc6..0x01437035` (`ev_f4ff243ee1e58`):
    // In BOTH short (`dfc < e_days`) and long (`dfc > e_days`) odd-first coupons,
    // `0x01436c0b` evaluates `OddfPrice_0x01435e00(y)` and ALWAYS uses the `0x01436c7a..0x01436f5c`
    // short-coupon derivative `k = 1..=n_cpn` in x87 PC=64, returning `y` before `y += delta`
    // once `|delta| < 1e-10`.
    let dsc = days_basis_mode(params.set, first_coup, params.basis, 2, params.date_1904)?;
    let dsc_e = xdiv(dsc, e_days);
    let c_neg = -xmul(xdiv(params.rate, ff), 100.0);
    for _ in 0..100 {
        let base = xadd(xdiv(y, ff), 1.0);
        if base <= 0.0 {
            return Err(ExcelError::Num);
        }
        let p_val = odd_first_price_calc(params, issue, first_coup, y)?;
        let mut dp = 0.0_f64;
        for k in 1..=n_cpn {
            let pk1 = excel_power(base, xadd(k as f64, dsc_e)).map_err(map_calc_err_fin)?;
            let t_exp = xadd(dsc_e, xadd(k as f64, -1.0));
            dp = xadd(xdiv(xmul(c_neg, t_exp), xmul(ff, pk1)), dp);
        }
        let p_n1 = excel_power(base, xadd(dsc_e, nf)).map_err(map_calc_err_fin)?;
        let n_num = xmul(xadd(dsc_e, xadd(nf, -1.0)), params.red);
        dp = xadd(dp, -xdiv(n_num, xmul(ff, p_n1)));
        if dp == 0.0 || !dp.is_finite() {
            return Err(ExcelError::Num);
        }
        let delta = xdiv(xadd(pr, -p_val), dp);
        if delta.abs() < f64::from_bits(0x3ddb_7cdf_d9d7_bdbb) {
            return Ok(y);
        }
        y = xadd(y, delta);
        if !y.is_finite() {
            return Err(ExcelError::Num);
        }
    }
    Err(ExcelError::Num)
}

/// Exact Safe Rust port of `Excel_OddLast_Core` (`0x0143a786`) returning `(sum_dc, sum_a, sum_dsc)`.
fn odd_last_sums(
    set: i64,
    mat: i64,
    last_int: i64,
    freq: i64,
    basis: i64,
    date_1904: bool,
) -> Result<(f64, f64, f64), ExcelError> {
    if !(last_int < set && set < mat) {
        return Err(ExcelError::Num);
    }
    let step = (12 / freq) as i32;
    // P28-T03: Exact `Excel_OddLast_Core` (`0x0143a786` `ev_ca4ae9769c80c` -> `0x0143a9de: call 0x1435046`
    // `ev_b21481fdabdea` -> `0x01435d0d` `ev_f9e9b46fa2b1e`): Loop 1 computes `pin_eom = is_eom(last_int)`
    // and counts quasi-coupon periods via `0x014359b0` (`ev_96d579e1ca540`), while Loop 2
    // (`0x0143aa71: push 0; call 0xbaa342`, `ev_79b2271493d1b`) steps without EOM pinning (`pin_eom = false`).
    let (ly, lm, ld) = serial_to_date(last_int, date_1904)?;
    let pin_eom = ld == excel_days_in_month(ly, lm, date_1904);
    let mut n = 0i32;
    loop {
        n += 1;
        let q = add_months_eom(last_int, n * step, pin_eom, date_1904)?;
        if q >= mat {
            break;
        }
    }
    let mut sum_dc = 0.0_f64;
    let mut sum_a = 0.0_f64;
    let mut sum_dsc = 0.0_f64;
    let mut q_cur = last_int;
    for i in 1..=n {
        let q_next = add_months_eom(q_cur, step, false, date_1904)?;
        let nl = days_basis_mode(q_cur, q_next, basis, 3, date_1904)?;
        if nl <= 0.0 {
            return Err(ExcelError::Num);
        }
        let dc = if i < n {
            nl
        } else {
            days_basis_mode(q_cur, mat, basis, 3, date_1904)?
        };
        let a = if q_next < set {
            dc
        } else if q_cur < set {
            days_basis_mode(q_cur, set, basis, 1, date_1904)?
        } else {
            0.0
        };
        let d_s = set.max(q_cur);
        let d_e = mat.min(q_next);
        let dsc = if d_s >= d_e {
            0.0
        } else {
            days_basis_mode(d_s, d_e, basis, 0, date_1904)?
        };
        sum_dc += dc / nl;
        sum_a += a / nl;
        sum_dsc += dsc / nl;
        q_cur = q_next;
    }
    Ok((sum_dc, sum_a, sum_dsc))
}

fn odd_last_price_calc(p: BondParams, last_int: i64, yld: f64) -> Result<f64, ExcelError> {
    if !(last_int < p.set && p.set < p.mat) || p.rate < 0.0 || yld < 0.0 || p.red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (sum_dc, sum_a, sum_dsc) =
        odd_last_sums(p.set, p.mat, last_int, p.freq, p.basis, p.date_1904)?;
    use super::excel_formula_xll_calc::{
        excel_atp_add_f64 as aadd, excel_atp_div_f64 as adiv, excel_atp_mul_f64 as amul,
        excel_atp_sub_f64 as asub,
    };
    let ff = p.freq as f64;
    let c = adiv(amul(100.0, p.rate), ff);
    let num = aadd(amul(sum_dc, c), p.red);
    let den = aadd(adiv(amul(sum_dsc, yld), ff), 1.0);
    Ok(asub(adiv(num, den), amul(sum_a, c)))
}

fn fn_oddlprice(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 7 || args.len() > 8 {
        return Err(ExcelError::Value);
    }
    let params = BondParams {
        set: atp_date_req(args, 0, ctx)?,
        mat: atp_date_req(args, 1, ctx)?,
        rate: atp_num_req(args, 3, ctx)?,
        red: atp_num_req(args, 5, ctx)?,
        freq: freq_req(args, 6, ctx)?,
        basis: basis_opt(args, 7, ctx)?,
        date_1904: ctx.date_1904(),
    };
    odd_last_price_calc(
        params,
        atp_date_req(args, 2, ctx)?,
        atp_num_req(args, 4, ctx)?,
    )
}

fn fn_oddlyield(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() < 7 || args.len() > 8 {
        return Err(ExcelError::Value);
    }
    let set = atp_date_req(args, 0, ctx)?;
    let mat = atp_date_req(args, 1, ctx)?;
    let last_int = atp_date_req(args, 2, ctx)?;
    let rate = atp_num_req(args, 3, ctx)?;
    let pr = atp_num_req(args, 4, ctx)?;
    let red = atp_num_req(args, 5, ctx)?;
    let freq = freq_req(args, 6, ctx)?;
    let basis = basis_opt(args, 7, ctx)?;
    if !(last_int < set && set < mat) || rate < 0.0 || pr <= 0.0 || red <= 0.0 {
        return Err(ExcelError::Num);
    }
    let (sum_dc, sum_a, sum_dsc) = odd_last_sums(set, mat, last_int, freq, basis, ctx.date_1904())?;
    if sum_dsc == 0.0 {
        return Err(ExcelError::Num);
    }
    use super::excel_formula_xll_calc::{
        excel_atp_add_f64 as aadd, excel_atp_div_f64 as adiv, excel_atp_mul_f64 as amul,
        excel_atp_sub_f64 as asub,
    };
    let ff = freq as f64;
    let c = adiv(amul(100.0, rate), ff);
    let num = aadd(amul(sum_dc, c), red);
    let den = aadd(amul(sum_a, c), pr);
    Ok(amul(adiv(asub(num, den), den), adiv(ff, sum_dsc)))
}

// ============================================================================
// Engineering: Radix Conversions (10-bit BIN / 30-bit OCT / 40-bit HEX)
// ============================================================================

fn parse_signed_radix(raw: &str, radix: u32) -> Result<i64, ExcelError> {
    if raw.is_empty() {
        return Ok(0);
    }
    if raw.len() > 10 {
        return Err(ExcelError::Num);
    }
    let mut val = 0u64;
    for ch in raw.chars() {
        let d = ch.to_digit(radix).ok_or(ExcelError::Num)? as u64;
        val = val * (radix as u64) + d;
    }
    let bits = match radix {
        2 => 10,
        8 => 30,
        16 => 40,
        _ => return Err(ExcelError::Num),
    };
    let sign_bit = 1u64 << (bits - 1);
    let mask = (1u64 << bits) - 1;
    if raw.len() == 10 && (val & sign_bit) != 0 {
        let neg_mag = ((!val) & mask) + 1;
        Ok(-(neg_mag as i64))
    } else {
        Ok(val as i64)
    }
}

fn format_signed_radix(n: i64, radix: u32, places: Option<i64>) -> Result<String, ExcelError> {
    let (min_v, max_v, bits): (i64, i64, u32) = match radix {
        2 => (-512, 511, 10),
        8 => (-536_870_912, 536_870_911, 30),
        16 => (-549_755_813_888, 549_755_813_887, 40),
        _ => return Err(ExcelError::Num),
    };
    if n < min_v || n > max_v {
        return Err(ExcelError::Num);
    }
    if let Some(p) = places {
        if !(1..=10).contains(&p) {
            return Err(ExcelError::Num);
        }
    }
    if n < 0 {
        let mask = (1u64 << bits) - 1;
        let twos = (n as i128 as u64) & mask;
        let s = match radix {
            2 => format!("{twos:010b}"),
            8 => format!("{twos:010o}"),
            16 => format!("{twos:010X}"),
            _ => return Err(ExcelError::Num),
        };
        return Ok(s);
    }
    let u = n as u64;
    let mut s = match radix {
        2 => format!("{u:b}"),
        8 => format!("{u:o}"),
        16 => format!("{u:X}"),
        _ => return Err(ExcelError::Num),
    };
    if let Some(p) = places {
        let target = p as usize;
        if s.len() > target {
            return Err(ExcelError::Num);
        }
        if s.len() < target {
            s = format!("{:0>width$}", s, width = target);
        }
    }
    Ok(s)
}

fn radix_text_arg(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Result<String, ExcelError> {
    let val = super::eval::eval_atp_req_scalar(arg, ctx)?;
    if matches!(val, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    coerce_to_text(&val)
}

fn radix_num_arg(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> Result<i64, ExcelError> {
    let val = super::eval::eval_atp_req_scalar(arg, ctx)?;
    if matches!(val, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    coerce_to_number_in_epoch(&val, ctx.date_1904()).and_then(f64_to_i64_finite)
}

fn radix_opt_places_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Option<i64>, ExcelError> {
    let Some(val) = super::eval::eval_opt_arg_scalar(arg, ctx) else {
        return Ok(None);
    };
    if matches!(val, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    coerce_to_number_in_epoch(&val, ctx.date_1904())
        .and_then(f64_to_i64_finite)
        .map(Some)
}

fn fn_radix_to_dec(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    from_radix: u32,
    _to: u32,
) -> Result<f64, ExcelError> {
    if args.len() != 1 {
        return Err(ExcelError::Value);
    }
    let s = radix_text_arg(args[0].as_ref(), ctx)?;
    Ok(parse_signed_radix(&s, from_radix)? as f64)
}

fn fn_dec_to_radix(args: &[Option<Expr>], ctx: &EvalContext<'_>, to_radix: u32) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match radix_num_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let places = match radix_opt_places_arg(args.get(1).and_then(|a| a.as_ref()), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    match format_signed_radix(n, to_radix, places) {
        Ok(s) => CellValue::Text(s),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_radix_to_radix(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    from_radix: u32,
    to_radix: u32,
) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let s = match radix_text_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let n = match parse_signed_radix(&s, from_radix) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let places = match radix_opt_places_arg(args.get(1).and_then(|a| a.as_ref()), ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    match format_signed_radix(n, to_radix, places) {
        Ok(out) => CellValue::Text(out),
        Err(e) => CellValue::Error(e),
    }
}

// ============================================================================
// Engineering: Bitwise, Thresholds, Error Funcs, Bessel, Complex, CONVERT
// ============================================================================

#[derive(Clone, Copy)]
enum BitOp {
    And,
    Or,
    Xor,
}

const BIT_MAX: f64 = 281_474_976_710_655.0; // 2^48 - 1

fn bit_int_arg(
    args: &[Option<Expr>],
    idx: usize,
    ctx: &EvalContext<'_>,
) -> Result<u64, ExcelError> {
    let v = num_req(args, idx, ctx)?;
    if !v.is_finite() || v < 0.0 || v > BIT_MAX || v.fract() != 0.0 {
        return Err(ExcelError::Num);
    }
    Ok(v as u64)
}

fn fn_bitop(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: BitOp) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let a = bit_int_arg(args, 0, ctx)?;
    let b = bit_int_arg(args, 1, ctx)?;
    let r = match op {
        BitOp::And => a & b,
        BitOp::Or => a | b,
        BitOp::Xor => a ^ b,
    };
    Ok(r as f64)
}

fn fn_bitshift(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    left: bool,
) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let n = bit_int_arg(args, 0, ctx)?;
    let s = f64_to_i64_finite(num_req(args, 1, ctx)?)?;
    // Exact EXCEL.EXE 0x012f1b50..0x012f1b97: n == 0 returns 0 immediately before |shift| <= 53 check
    if n == 0 {
        return Ok(0.0);
    }
    if !(-53..=53).contains(&s) {
        return Err(ExcelError::Num);
    }
    let eff_left = if left { s >= 0 } else { s < 0 };
    let amt = s.unsigned_abs() as u32;
    let res = if eff_left {
        if amt >= 48 {
            if n == 0 {
                0
            } else {
                return Err(ExcelError::Num);
            }
        } else {
            let shifted = (n as u128) << amt;
            if shifted > (BIT_MAX as u128) {
                return Err(ExcelError::Num);
            }
            shifted as u64
        }
    } else if amt >= 48 {
        0
    } else {
        n >> amt
    };
    Ok(res as f64)
}

fn fn_delta(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.is_empty() || args.len() > 2 {
        return Err(ExcelError::Value);
    }
    let a = atp_num_req(args, 0, ctx)?;
    let b = atp_num_opt(args, 1, ctx, 0.0)?;
    Ok(if a == b { 1.0 } else { 0.0 })
}

fn fn_gestep(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.is_empty() || args.len() > 2 {
        return Err(ExcelError::Value);
    }
    let a = atp_num_req(args, 0, ctx)?;
    let step = atp_num_opt(args, 1, ctx, 0.0)?;
    Ok(if a >= step { 1.0 } else { 0.0 })
}

fn fn_erf(args: &[Option<Expr>], ctx: &EvalContext<'_>, precise: bool) -> Result<f64, ExcelError> {
    if precise {
        if args.len() != 1 {
            return Err(ExcelError::Value);
        }
        if args[0].is_none() {
            return Err(ExcelError::Na);
        }
        return super::excel_formula_xll_calc::excel_erf_f64(atp_num_req(args, 0, ctx)?)
            .map_err(map_calc_err_fin);
    }
    if args.is_empty() || args.len() > 2 {
        return Err(ExcelError::Value);
    }
    // P49-T07: Evaluate `lower_limit` before checking `upper_limit` omission so `ERF(1/0,)` -> `#DIV/0!`.
    let lo = atp_num_req(args, 0, ctx)?;
    if args.len() == 2 {
        let hi = atp_num_req(args, 1, ctx)?;
        let e_lo = super::excel_formula_xll_calc::excel_erf_f64(lo).map_err(map_calc_err_fin)?;
        let e_hi = super::excel_formula_xll_calc::excel_erf_f64(hi).map_err(map_calc_err_fin)?;
        Ok(super::excel_formula_xll_calc::excel_sub_f64_x87(e_hi, e_lo))
    } else {
        super::excel_formula_xll_calc::excel_erf_f64(lo).map_err(map_calc_err_fin)
    }
}

fn fn_erfc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 1 {
        return Err(ExcelError::Value);
    }
    if args[0].is_none() {
        return Err(ExcelError::Na);
    }
    super::excel_formula_xll_calc::excel_erfc_f64(atp_num_req(args, 0, ctx)?)
        .map_err(map_calc_err_fin)
}

#[derive(Clone, Copy)]
enum BesselKind {
    I,
    J,
    K,
    Y,
}

fn fn_bessel(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    kind: BesselKind,
) -> Result<f64, ExcelError> {
    if args.len() != 2 {
        return Err(ExcelError::Value);
    }
    let x = atp_num_req(args, 0, ctx)?;
    let n = atp_num_req(args, 1, ctx)?;
    let res = match kind {
        BesselKind::I => super::excel_formula_xll_calc::excel_besseli_f64(x, n),
        BesselKind::J => super::excel_formula_xll_calc::excel_besselj_f64(x, n),
        BesselKind::K => super::excel_formula_xll_calc::excel_besselk_f64(x, n),
        BesselKind::Y => super::excel_formula_xll_calc::excel_bessely_f64(x, n),
    };
    res.map_err(map_calc_err_fin)
}

// ============================================================================
// Complex Arithmetic (26 functions)
// ============================================================================

/// Parses an Excel complex value into `(re, im, suffix_mask)` matching `EXCEL.EXE`
/// (`0x00b6bf41`, `0x0142b5ca`, `0x01429d73`, `0x0143275b`):
/// `1` = explicit `'i'`, `2` = explicit `'j'`, `3` = unsuffixed real (compatible with either).
/// Allows ASCII spaces around signs and before `'i'`/`'j'`, but rejects whitespace inside numeric tokens.
fn parse_complex(val: &CellValue) -> Result<(f64, f64, u8), ExcelError> {
    fn skip_spaces(b: &[u8], i: &mut usize) {
        while *i < b.len() && b[*i] == b' ' {
            *i += 1;
        }
    }
    fn take_unsigned_num<'a>(s: &'a str, i: &mut usize) -> Option<&'a str> {
        let b = s.as_bytes();
        let start = *i;
        let mut digits = 0usize;
        while *i < b.len() && b[*i].is_ascii_digit() {
            *i += 1;
            digits += 1;
        }
        if *i < b.len() && b[*i] == b'.' {
            *i += 1;
            while *i < b.len() && b[*i].is_ascii_digit() {
                *i += 1;
                digits += 1;
            }
        }
        if digits == 0 {
            *i = start;
            return None;
        }
        if *i < b.len() && (b[*i] == b'e' || b[*i] == b'E') {
            let exp_start = *i;
            *i += 1;
            if *i < b.len() && (b[*i] == b'+' || b[*i] == b'-') {
                *i += 1;
            }
            let mut exp_digits = 0usize;
            while *i < b.len() && b[*i].is_ascii_digit() {
                *i += 1;
                exp_digits += 1;
            }
            if exp_digits == 0 {
                *i = exp_start;
            }
        }
        Some(&s[start..*i])
    }

    // P37-T13 + P38-T08: Exact `EXCEL.EXE ParseComplex` (`0x0142b5ca..0x0142b870` / `0x0142c500`
    // -> `0x00b2cf35`, `ev_468473814006685c3108780427109512a7dbb7c93b62a68bf1c0c59ef5144eec`,
    // `ev_ae4f94472a5e09868055c8acc7c28af3e6942d8489ea8ee0f9bb4f293a8d087a`,
    // `ev_da5e0fff51d6f0fef86324834cf66cc3663076826447edfea251f2d2602b5ee5`):
    // parses numeric components strictly via Excel's 15-significant-digit decimal parser
    // (rejecting `|exp| >= 309` such as `1E-310`, `5E-324`, `0E-400`, `0E+400` with `#NUM!`),
    // flushes subnormal magnitudes (`|v| < f64::MIN_POSITIVE`) to `+0.0`, and never produces `-0.0`.
    fn parse_complex_component(num_str: &str, sign: f64) -> Result<f64, ExcelError> {
        let raw_mag = super::excel_formula_xll_calc::excel_parse_numeric_literal_15(num_str)
            .ok_or(ExcelError::Num)?;
        if !raw_mag.is_finite() {
            return Err(ExcelError::Num);
        }
        if raw_mag.abs() < f64::MIN_POSITIVE {
            return Ok(0.0);
        }
        Ok(raw_mag * sign)
    }

    match val {
        CellValue::Number(n) => Ok((normalize_zero(*n), 0.0, 3)),
        CellValue::Empty => Ok((0.0, 0.0, 3)),
        CellValue::Bool(_) => Err(ExcelError::Value),
        CellValue::Error(e) => Err(*e),
        CellValue::Text(raw) => {
            let b = raw.as_bytes();
            let mut i = 0usize;
            skip_spaces(b, &mut i);
            if i >= b.len() {
                return Err(ExcelError::Num);
            }
            let sign1 = if b[i] == b'+' {
                i += 1;
                skip_spaces(b, &mut i);
                1.0
            } else if b[i] == b'-' {
                i += 1;
                skip_spaces(b, &mut i);
                -1.0
            } else {
                1.0
            };
            if i < b.len() && (b[i] == b'i' || b[i] == b'j') {
                let mask: u8 = if b[i] == b'j' { 2 } else { 1 };
                i += 1;
                skip_spaces(b, &mut i);
                return if i == b.len() {
                    Ok((0.0, sign1, mask))
                } else {
                    Err(ExcelError::Num)
                };
            }
            let num1_str = take_unsigned_num(raw, &mut i).ok_or(ExcelError::Num)?;
            let val1 = parse_complex_component(num1_str, sign1)?;
            skip_spaces(b, &mut i);
            if i == b.len() {
                return Ok((val1, 0.0, 3));
            }
            if b[i] == b'i' || b[i] == b'j' {
                let mask: u8 = if b[i] == b'j' { 2 } else { 1 };
                i += 1;
                skip_spaces(b, &mut i);
                return if i == b.len() {
                    Ok((0.0, val1, mask))
                } else {
                    Err(ExcelError::Num)
                };
            }
            if b[i] == b'+' || b[i] == b'-' {
                // Exact EXCEL.EXE `ParseComplex` (`0x0142b5ca`): separator sign followed by
                // either bare `'i'`/`'j'` OR an optional single inner `+`/`-` sign immediately
                // before an explicit numeric magnitude (e.g., `"3+-4i"`, `"3-+4i"`, `"3++4i"`,
                // `"3--4i"`; rejects bare `"3+-i"`).
                let sep_sign = if b[i] == b'-' { -1.0 } else { 1.0 };
                i += 1;
                skip_spaces(b, &mut i);
                let val2 = if i < b.len() && (b[i] == b'i' || b[i] == b'j') {
                    sep_sign
                } else {
                    let inner_sign = if i < b.len() && b[i] == b'+' {
                        i += 1;
                        skip_spaces(b, &mut i);
                        1.0
                    } else if i < b.len() && b[i] == b'-' {
                        i += 1;
                        skip_spaces(b, &mut i);
                        -1.0
                    } else {
                        1.0
                    };
                    let num2_str = take_unsigned_num(raw, &mut i).ok_or(ExcelError::Num)?;
                    let v2 = parse_complex_component(num2_str, sep_sign * inner_sign)?;
                    skip_spaces(b, &mut i);
                    v2
                };
                if i < b.len() && (b[i] == b'i' || b[i] == b'j') {
                    let mask: u8 = if b[i] == b'j' { 2 } else { 1 };
                    i += 1;
                    skip_spaces(b, &mut i);
                    return if i == b.len() {
                        Ok((val1, val2, mask))
                    } else {
                        Err(ExcelError::Num)
                    };
                }
            }
            Err(ExcelError::Num)
        }
    }
}

#[inline]
fn mask_to_suffix(mask: u8) -> char {
    if mask == 2 {
        'j'
    } else {
        'i'
    }
}

fn format_complex(re: f64, im: f64, suffix: char) -> Result<CellValue, ExcelError> {
    super::excel_formula_xll_calc::excel_format_complex_str(re, im, suffix)
        .map(CellValue::Text)
        .map_err(map_calc_err_fin)
}

fn fn_complex(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let re = match atp_num_req(args, 0, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let im = match atp_num_req(args, 1, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let suffix = match super::eval::eval_opt_arg_scalar(args.get(2).and_then(|o| o.as_ref()), ctx) {
        Some(sv) => match coerce_to_text(&sv) {
            Ok(s) if s.is_empty() || s == "i" => 'i',
            Ok(s) if s == "j" => 'j',
            Ok(_) => return CellValue::Error(ExcelError::Value),
            Err(e) => return CellValue::Error(e),
        },
        None => 'i',
    };
    format_complex(re, im, suffix).unwrap_or_else(CellValue::Error)
}

#[inline]
fn req_complex_arg(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<(f64, f64, u8), ExcelError> {
    let Some(expr) = arg else {
        return Err(ExcelError::Na);
    };
    let ev = eval_expr(expr, ctx);
    if matches!(ev, EvalValue::Missing) {
        return Err(ExcelError::Na);
    }
    parse_complex(&super::eval::eval_value_to_scalar(ev, ctx))
}

fn fn_complex_scalar<F>(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    f: F,
) -> Result<f64, ExcelError>
where
    F: FnOnce(f64, f64) -> Result<f64, ExcelError>,
{
    if args.len() != 1 {
        return Err(ExcelError::Value);
    }
    let (re, im, _) = req_complex_arg(args[0].as_ref(), ctx)?;
    f(re, im)
}

fn fn_complex_unary<F: TupleFn>(args: &[Option<Expr>], ctx: &EvalContext<'_>, f: F) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let (re, im, mask) = match req_complex_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match f
        .call_c(re, im)
        .and_then(|(nr, ni)| format_complex(nr, ni, mask_to_suffix(mask)))
    {
        Ok(cv) => cv,
        Err(e) => CellValue::Error(e),
    }
}

fn collect_complex_list(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    include_empty_as_zero: bool,
) -> Result<Vec<(f64, f64, u8)>, ExcelError> {
    if args.is_empty() {
        return Err(ExcelError::Value);
    }
    let mut out = Vec::new();
    for (idx, arg) in args.iter().enumerate() {
        // Exact `ATP_ArgCoerce` (`0x00c0e973`, `P48-T08`): omitted required arg 0 yields `#N/A`;
        // omitted optional varargs (`idx >= 1`) are skipped in `IMSUM`/`IMPRODUCT`.
        if ctx.is_arg_omitted(arg.as_ref()) {
            if idx == 0 {
                return Err(ExcelError::Na);
            }
            continue;
        }
        let Some(expr) = arg else {
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => {
                // P50-T05: Runtime `EvalValue::Missing` behaves identically to syntactic omission:
                // required `idx == 0` yields `#N/A`, optional `idx >= 1` is skipped even in IMPRODUCT.
                if idx == 0 {
                    return Err(ExcelError::Na);
                }
                continue;
            }
            EvalValue::Scalar(v) => out.push(parse_complex(&v)?),
            EvalValue::Array(rows) => {
                for row in rows {
                    for c in row {
                        if matches!(c, CellValue::Empty) {
                            if include_empty_as_zero {
                                out.push((0.0, 0.0, 3));
                            }
                        } else {
                            out.push(parse_complex(&c)?);
                        }
                    }
                }
            }
            EvalValue::Ref(r) => {
                if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                    return Err(ExcelError::Ref);
                }
                if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                    return Err(ExcelError::Value);
                }
                for area in r.areas {
                    let width = u64::from(area.max_col - area.min_col + 1);
                    let area_cells: u64 =
                        u64::from(area.max_row - area.min_row + 1).saturating_mul(width);
                    for &s_idx in &area.sheet_indices {
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let mut expected_pos: u64 = 0;
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |coord, rec| {
                                let cell_pos = u64::from(coord.row - area.min_row)
                                    .saturating_mul(width)
                                    .saturating_add(u64::from(coord.col - area.min_col));
                                let v = ctx.wb.resolve_value(&rec.value);
                                if matches!(v, CellValue::Empty) {
                                    if include_empty_as_zero {
                                        out.push((0.0, 0.0, 3));
                                    }
                                    expected_pos = cell_pos.saturating_add(1);
                                    return ControlFlow::Continue(());
                                }
                                if include_empty_as_zero && cell_pos > expected_pos {
                                    out.push((0.0, 0.0, 3));
                                }
                                expected_pos = cell_pos.saturating_add(1);
                                match parse_complex(&v) {
                                    Ok(z) => out.push(z),
                                    Err(e) => return ControlFlow::Break(e),
                                }
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return Err(e);
                        }
                        if include_empty_as_zero && expected_pos < area_cells {
                            out.push((0.0, 0.0, 3));
                        }
                    }
                }
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => return Err(ExcelError::Value),
        }
    }
    Ok(out)
}

fn merge_suffix(list: &[(f64, f64, u8)], mismatch_err: ExcelError) -> Result<char, ExcelError> {
    let mut combined = 3u8;
    for &(_, _, mask) in list {
        combined &= mask;
        if combined == 0 {
            return Err(mismatch_err);
        }
    }
    Ok(mask_to_suffix(combined))
}

fn fn_imsum(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let list = match collect_complex_list(args, ctx, false) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let sfx = match merge_suffix(&list, ExcelError::Value) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let (re, im) = list
        .iter()
        .fold((0.0, 0.0), |(ar, ai), &(r, i, _)| (ar + r, ai + i));
    format_complex(re, im, sfx).unwrap_or_else(CellValue::Error)
}

fn fn_imsub(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let a = match req_complex_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let b = match req_complex_arg(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let sfx = match merge_suffix(&[a, b], ExcelError::Num) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    format_complex(a.0 - b.0, a.1 - b.1, sfx).unwrap_or_else(CellValue::Error)
}

fn fn_improduct(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    // Exact EXCEL.EXE `0x01429d73` / `0x0142aea3` / `0x0142b016` / `0x0142b3b0` -> `0x0142a968`
    // and `0x01431e5c -> 0x0142b488` (`ev_0cb320e4047227eae55ca5353b5eb3d99e18d383b2dbeb6e329ef73501666f40`,
    // `ev_437f4ca75123ac485d7f8dbcccdde37dd039ade3018dcfd5f718b8bbdab72746`):
    // walks arguments in order (blanks coerce to `(0, 0, mask=3)` in-line), multiplies step-by-step
    // via subnormal-flushing `excel_mul_f64` (flushing `1.0 * F5 -> 0.0`), and fails IMMEDIATELY
    // with `#VALUE!` on suffix mismatch or overflow.
    let list = match collect_complex_list(args, ctx, true) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let mut acc_re = 1.0_f64;
    let mut acc_im = 0.0_f64;
    let mut acc_mask = 3u8;
    for &(br, bi, bmask) in &list {
        acc_mask &= bmask;
        if acc_mask == 0 {
            return CellValue::Error(ExcelError::Value);
        }
        let Ok(p1) = super::excel_formula_xll_calc::excel_mul_f64(acc_re, br) else {
            return CellValue::Error(ExcelError::Value);
        };
        let Ok(p2) = super::excel_formula_xll_calc::excel_mul_f64(acc_im, bi) else {
            return CellValue::Error(ExcelError::Value);
        };
        let Ok(p3) = super::excel_formula_xll_calc::excel_mul_f64(acc_re, bi) else {
            return CellValue::Error(ExcelError::Value);
        };
        let Ok(p4) = super::excel_formula_xll_calc::excel_mul_f64(acc_im, br) else {
            return CellValue::Error(ExcelError::Value);
        };
        let nr = super::excel_formula_xll_calc::excel_sub_f64_x87(p1, p2);
        let ni = super::excel_formula_xll_calc::excel_add_f64_x87(p3, p4);
        if !nr.is_finite() || !ni.is_finite() {
            return CellValue::Error(ExcelError::Value);
        }
        acc_re = nr;
        acc_im = ni;
    }
    format_complex(acc_re, acc_im, mask_to_suffix(acc_mask)).unwrap_or_else(CellValue::Error)
}

fn c_div(ar: f64, ai: f64, br: f64, bi: f64) -> Result<(f64, f64), ExcelError> {
    if br == 0.0 && bi == 0.0 {
        return Err(ExcelError::Num);
    }
    // Exact EXCEL.EXE `ImDiv` (`0x01430605` / `0x0143112d`,
    // `ev_f8fe25f7e631d44ccabb39fffc78805fa130abd69086312f81627dcfffdce921`):
    // Smith's scaled complex division routed through `excel_div_f64` / `excel_mul_f64` so
    // subnormal divisors (`IMDIV("1+i", F5)`) trap `#NUM!` while normal divisors (`F11`) succeed.
    let (re, im) = if br.abs() >= bi.abs() {
        let r =
            super::excel_formula_xll_calc::excel_div_f64(bi, br).map_err(|_| ExcelError::Num)?;
        let bi_r =
            super::excel_formula_xll_calc::excel_mul_f64(bi, r).map_err(|_| ExcelError::Num)?;
        let den = super::excel_formula_xll_calc::excel_add_f64_x87(br, bi_r);
        let ai_r =
            super::excel_formula_xll_calc::excel_mul_f64(ai, r).map_err(|_| ExcelError::Num)?;
        let ar_r =
            super::excel_formula_xll_calc::excel_mul_f64(ar, r).map_err(|_| ExcelError::Num)?;
        let re = super::excel_formula_xll_calc::excel_div_f64(
            super::excel_formula_xll_calc::excel_add_f64_x87(ar, ai_r),
            den,
        )
        .map_err(|_| ExcelError::Num)?;
        let im = super::excel_formula_xll_calc::excel_div_f64(
            super::excel_formula_xll_calc::excel_sub_f64_x87(ai, ar_r),
            den,
        )
        .map_err(|_| ExcelError::Num)?;
        (re, im)
    } else {
        let r =
            super::excel_formula_xll_calc::excel_div_f64(br, bi).map_err(|_| ExcelError::Num)?;
        let br_r =
            super::excel_formula_xll_calc::excel_mul_f64(br, r).map_err(|_| ExcelError::Num)?;
        let den = super::excel_formula_xll_calc::excel_add_f64_x87(bi, br_r);
        let ar_r =
            super::excel_formula_xll_calc::excel_mul_f64(ar, r).map_err(|_| ExcelError::Num)?;
        let ai_r =
            super::excel_formula_xll_calc::excel_mul_f64(ai, r).map_err(|_| ExcelError::Num)?;
        let re = super::excel_formula_xll_calc::excel_div_f64(
            super::excel_formula_xll_calc::excel_add_f64_x87(ar_r, ai),
            den,
        )
        .map_err(|_| ExcelError::Num)?;
        let im = super::excel_formula_xll_calc::excel_div_f64(
            super::excel_formula_xll_calc::excel_sub_f64_x87(ai_r, ar),
            den,
        )
        .map_err(|_| ExcelError::Num)?;
        (re, im)
    };
    if !re.is_finite() || !im.is_finite() {
        return Err(ExcelError::Num);
    }
    Ok((re, im))
}

fn fn_imdiv(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let a = match req_complex_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let b = match req_complex_arg(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let sfx = match merge_suffix(&[a, b], ExcelError::Num) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    match c_div(a.0, a.1, b.0, b.1).and_then(|(re, im)| format_complex(re, im, sfx)) {
        Ok(cv) => cv,
        Err(e) => CellValue::Error(e),
    }
}

fn fn_impower(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let (re, im, mask) = match req_complex_arg(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let sfx = mask_to_suffix(mask);
    // P39-T08: `IMPOWER` uses ATP numeric coercion for the exponent (rejecting `TRUE`/`FALSE`
    // with `#VALUE!` while accepting numeric strings and blank `-> 0`).
    let p = match atp_num_req(args, 1, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_impower_f64(re, im, p)
        .map_err(map_calc_err_fin)
        .and_then(|(nr, ni)| format_complex(nr, ni, sfx))
    {
        Ok(cv) => cv,
        Err(e) => CellValue::Error(e),
    }
}

fn c_sqrt(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imsqrt_polar(re, im).map_err(map_calc_err_fin)
}

fn c_ln(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imln_f64(re, im).map_err(map_calc_err_fin)
}

fn c_sin(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imsin_f64(re, im).map_err(map_calc_err_fin)
}

fn c_cos(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imcos_f64(re, im).map_err(map_calc_err_fin)
}

fn c_sinh(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imsinh_f64(re, im).map_err(map_calc_err_fin)
}

fn c_cosh(re: f64, im: f64) -> Result<(f64, f64), ExcelError> {
    super::excel_formula_xll_calc::excel_imcosh_f64(re, im).map_err(map_calc_err_fin)
}

// ============================================================================
// CONVERT (Exact 154-Unit EXCEL.EXE Table `0x02ebf6b0..0x02ec0550` + `0x0149040c`)
// ============================================================================

#[derive(Clone, Copy)]
struct ParsedConvertUnit {
    cat: u8,
    factor: f64,
    si_exp_total: i32,
    bin_mult: f64,
    flags: u8,
}

/// Exact 154-entry static unit table extracted verbatim from `EXCEL.EXE`
/// (`0x02ebf6b0..0x02ec0550`, Batch 1N `p18_convert_units_exact.json`).
/// Returns `(cat, factor, flags)` where:
/// - bit 0 (`0x01`): SI prefix allowed
/// - bit 1 (`0x02`): binary prefix allowed
/// - bits 3..5 (`(flags >> 3) & 7`): temperature code (`1=C, 2=F, 3=K, 4=Rank, 5=Reau`)
/// - bits 6..7 (`((flags >> 6) & 3) + 1`): SI prefix power (`1`, `2`, or `3`)
fn lookup_excel_unit(u: &str) -> Option<(u8, f64, u8)> {
    let tup = match u {
        "g" => (1, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "sg" => (1, f64::from_bits(0x40cc_80f3_9372_45d6), 0),
        "lbm" => (1, f64::from_bits(0x407c_597a_58f7_121b), 0),
        "u" => (1, f64::from_bits(0x3b00_0f4b_7dea_07e2), 1),
        "ozm" => (1, f64::from_bits(0x403c_597a_58f7_121b), 0),
        "grain" => (1, f64::from_bits(0x3fb0_96a9_4f44_35e5), 0),
        "cwt" => (1, f64::from_bits(0x40e6_25e7_9581_0625), 0),
        "shweight" => (1, f64::from_bits(0x40e6_25e7_9581_0625), 0),
        "uk_cwt" => (1, f64::from_bits(0x40e8_ce4b_0dd8_2fd7), 0),
        "lcwt" => (1, f64::from_bits(0x40e8_ce4b_0dd8_2fd7), 0),
        "hweight" => (1, f64::from_bits(0x40e8_ce4b_0dd8_2fd7), 0),
        "stone" => (1, f64::from_bits(0x40b8_ce4b_0dd8_2fd7), 0),
        "ton" => (1, f64::from_bits(0x412b_af61_7ae1_47ae), 0),
        "uk_ton" => (1, f64::from_bits(0x412f_01dd_d14e_3bcd), 0),
        "LTON" => (1, f64::from_bits(0x412f_01dd_d14e_3bcd), 0),
        "brton" => (1, f64::from_bits(0x412f_01dd_d14e_3bcd), 0),
        "m" => (2, f64::from_bits(0x4202_a05f_2000_0000), 1),
        "mi" => (2, f64::from_bits(0x42ad_4617_8c80_0000), 0),
        "Nmi" => (2, f64::from_bits(0x42b0_d806_0570_0000), 0),
        "in" => (2, f64::from_bits(0x41ae_4777_0000_0000), 0),
        "ft" => (2, f64::from_bits(0x41e6_b599_4000_0000), 0),
        "yd" => (2, f64::from_bits(0x4201_0832_f000_0000), 0),
        "ang" => (2, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "Pica" => (2, f64::from_bits(0x414a_ea30_e38e_38e4), 0),
        "pica" => (2, f64::from_bits(0x4184_2fa4_aaaa_aaab), 0),
        "ell" => (2, f64::from_bits(0x4205_4a3f_ac00_0000), 0),
        "ly" => (2, f64::from_bits(0x4553_9078_1103_74d3), 1),
        "parsec" => (2, f64::from_bits(0x456f_e7b8_75f4_5676), 1),
        "pc" => (2, f64::from_bits(0x456f_e7b8_75f4_5676), 1),
        "survey_mi" => (2, f64::from_bits(0x42ad_461b_62c4_80bf), 0),
        "Picapt" => (2, f64::from_bits(0x414a_ea30_e38e_38e4), 0),
        "yr" => (3, f64::from_bits(0x417e_187e_0000_0000), 0),
        "day" => (3, f64::from_bits(0x40f5_1800_0000_0000), 0),
        "d" => (3, f64::from_bits(0x40f5_1800_0000_0000), 0),
        "hr" => (3, f64::from_bits(0x40ac_2000_0000_0000), 0),
        "mn" => (3, f64::from_bits(0x404e_0000_0000_0000), 0),
        "min" => (3, f64::from_bits(0x404e_0000_0000_0000), 0),
        "sec" => (3, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "s" => (3, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "Pa" => (4, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "p" => (4, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "atm" => (4, f64::from_bits(0x40f8_bcd0_0000_0000), 1),
        "at" => (4, f64::from_bits(0x40f8_bcd0_0000_0000), 1),
        "mmHg" => (4, f64::from_bits(0x4060_aa4d_d2f1_a9fc), 1),
        "psi" => (4, f64::from_bits(0x40ba_eec1_ddf7_0f99), 0),
        "Torr" => (4, f64::from_bits(0x4060_aa50_d794_35e5), 0),
        "N" => (5, f64::from_bits(0x40f8_6a00_0000_0000), 1),
        "dyn" => (5, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "dy" => (5, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "lbf" => (5, f64::from_bits(0x411b_2658_a567_15b9), 0),
        "pond" => (5, f64::from_bits(0x408e_a551_eb85_1eb8), 1),
        "J" => (6, f64::from_bits(0x4163_12d0_0000_0000), 1),
        "e" => (6, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "c" => (6, f64::from_bits(0x4183_f36c_0000_0000), 1),
        "cal" => (6, f64::from_bits(0x4183_f6d7_0000_0000), 1),
        "eV" => (6, f64::from_bits(0x3d7c_2f8f_b9dd_9c32), 1),
        "ev" => (6, f64::from_bits(0x3d7c_2f8f_b9dd_9c32), 1),
        "HPh" => (6, f64::from_bits(0x42b8_6a62_5599_41bb), 0),
        "hh" => (6, f64::from_bits(0x42b8_6a62_5599_41bb), 0),
        "Wh" => (6, f64::from_bits(0x4220_c388_d000_0000), 1),
        "wh" => (6, f64::from_bits(0x4220_c388_d000_0000), 1),
        "flb" => (6, f64::from_bits(0x4169_dc34_6f77_4eee), 0),
        "BTU" => (6, f64::from_bits(0x4203_a6e5_f9f1_999a), 0),
        "btu" => (6, f64::from_bits(0x4203_a6e5_f9f1_999a), 0),
        "HP" => (7, f64::from_bits(0x4087_4d99_5645_aa01), 0),
        "h" => (7, f64::from_bits(0x4087_4d99_5645_aa01), 0),
        "W" => (7, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "w" => (7, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "PS" => (7, f64::from_bits(0x4086_fbfd_70a3_d70a), 0),
        "T" => (8, f64::from_bits(0x40c3_8800_0000_0000), 1),
        "ga" => (8, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "C" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 8),
        "cel" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 8),
        "F" => (9, f64::from_bits(0x3ffc_cccc_cccc_cccd), 16),
        "fah" => (9, f64::from_bits(0x3ffc_cccc_cccc_cccd), 16),
        "K" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 25),
        "kel" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 25),
        "Rank" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 32),
        "Reau" => (9, f64::from_bits(0x3ff0_0000_0000_0000), 40),
        "tsp" => (10, f64::from_bits(0x3f74_3059_50cb_96e4), 0),
        "tbs" => (10, f64::from_bits(0x3f8e_4885_f931_6256), 0),
        "oz" => (10, f64::from_bits(0x3f9e_4885_f931_6256), 0),
        "cup" => (10, f64::from_bits(0x3fce_4885_f931_6256), 0),
        "pt" => (10, f64::from_bits(0x3fde_4885_f931_6256), 0),
        "qt" => (10, f64::from_bits(0x3fee_4885_f931_6256), 0),
        "gal" => (10, f64::from_bits(0x400e_4885_f931_6256), 0),
        "l" => (10, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "lt" => (10, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "L" => (10, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "uk_pt" => (10, f64::from_bits(0x3fe2_2f32_378a_b0c9), 1),
        "us_pt" => (10, f64::from_bits(0x3fde_4885_f931_6256), 0),
        "ang3" => (10, f64::from_bits(0x3a53_ce9a_36f2_3c10), 129),
        "ang^3" => (10, f64::from_bits(0x3a53_ce9a_36f2_3c10), 129),
        "barrel" => (10, f64::from_bits(0x4063_df97_eb88_6889), 0),
        "bushel" => (10, f64::from_bits(0x4041_9e99_d9ea_1974), 0),
        "ft3" => (10, f64::from_bits(0x403c_511c_dbb6_7d33), 128),
        "ft^3" => (10, f64::from_bits(0x403c_511c_dbb6_7d33), 128),
        "GRT" => (10, f64::from_bits(0x40a6_1f5e_8ba6_91d0), 0),
        "regton" => (10, f64::from_bits(0x40a6_1f5e_8ba6_91d0), 0),
        "in3" => (10, f64::from_bits(0x3f90_c7c5_3fd4_701e), 128),
        "in^3" => (10, f64::from_bits(0x3f90_c7c5_3fd4_701e), 128),
        "ly3" => (10, f64::from_bits(0x4a82_1b28_da4d_b07c), 128),
        "ly^3" => (10, f64::from_bits(0x4a82_1b28_da4d_b07c), 128),
        "m3" => (10, f64::from_bits(0x408f_4000_0000_0000), 129),
        "m^3" => (10, f64::from_bits(0x408f_4000_0000_0000), 129),
        "mi3" => (10, f64::from_bits(0x428e_53d7_f9fd_04a3), 128),
        "mi^3" => (10, f64::from_bits(0x428e_53d7_f9fd_04a3), 128),
        "MTON" => (10, f64::from_bits(0x4091_b2b2_0952_0e40), 0),
        "Nmi3" => (10, f64::from_bits(0x4297_1bee_4198_0000), 128),
        "Nmi^3" => (10, f64::from_bits(0x4297_1bee_4198_0000), 128),
        "Pica3" => (10, f64::from_bits(0x3e67_921d_2555_f2d3), 128),
        "Pica^3" => (10, f64::from_bits(0x3e67_921d_2555_f2d3), 128),
        "tspm" => (10, f64::from_bits(0x3f74_7ae1_47ae_147b), 0),
        "uk_gal" => (10, f64::from_bits(0x4012_2f32_378a_b0c9), 0),
        "yd3" => (10, f64::from_bits(0x4087_e470_5961_f9a3), 128),
        "yd^3" => (10, f64::from_bits(0x4087_e470_5961_f9a3), 128),
        "uk_qt" => (10, f64::from_bits(0x3ff2_2f32_378a_b0c9), 0),
        "Picapt3" => (10, f64::from_bits(0x3e67_921d_2555_f2d3), 128),
        "Picapt^3" => (10, f64::from_bits(0x3e67_921d_2555_f2d3), 128),
        "uk_acre" => (11, f64::from_bits(0x44d5_6c83_5e33_36b4), 0),
        "us_acre" => (11, f64::from_bits(0x44d5_6c88_fbef_c3ef), 0),
        "ang2" => (11, f64::from_bits(0x3ff0_0000_0000_0000), 65),
        "ang^2" => (11, f64::from_bits(0x3ff0_0000_0000_0000), 65),
        "ar" => (11, f64::from_bits(0x4480_f0cf_064d_d592), 1),
        "ft2" => (11, f64::from_bits(0x43e0_1db9_4881_ec80), 64),
        "ft^2" => (11, f64::from_bits(0x43e0_1db9_4881_ec80), 64),
        "ha" => (11, f64::from_bits(0x44ea_7843_79d9_9db4), 0),
        "in2" => (11, f64::from_bits(0x436c_a69e_b9ca_8800), 64),
        "in^2" => (11, f64::from_bits(0x436c_a69e_b9ca_8800), 64),
        "ly2" => (11, f64::from_bits(0x4ab7_ec35_9d1f_72ef), 64),
        "ly^2" => (11, f64::from_bits(0x4ab7_ec35_9d1f_72ef), 64),
        "m2" => (11, f64::from_bits(0x4415_af1d_78b5_8c40), 65),
        "m^2" => (11, f64::from_bits(0x4415_af1d_78b5_8c40), 65),
        "Morgen" => (11, f64::from_bits(0x44ca_7843_79d9_9db4), 0),
        "mi2" => (11, f64::from_bits(0x456a_c7a4_35c0_0461), 64),
        "mi^2" => (11, f64::from_bits(0x456a_c7a4_35c0_0461), 64),
        "Nmi2" => (11, f64::from_bits(0x4571_bb70_ad75_1416), 64),
        "Nmi^2" => (11, f64::from_bits(0x4571_bb70_ad75_1416), 64),
        "Pica2" => (11, f64::from_bits(0x42a6_a341_5d11_cd6e), 64),
        "Pica^2" => (11, f64::from_bits(0x42a6_a341_5d11_cd6e), 64),
        "yd2" => (11, f64::from_bits(0x4412_2170_7192_2a10), 64),
        "yd^2" => (11, f64::from_bits(0x4412_2170_7192_2a10), 64),
        "Picapt2" => (11, f64::from_bits(0x42a6_a341_5d11_cd6e), 64),
        "Picapt^2" => (11, f64::from_bits(0x42a6_a341_5d11_cd6e), 64),
        "bit" => (12, f64::from_bits(0x3ff0_0000_0000_0000), 3),
        "byte" => (12, f64::from_bits(0x4020_0000_0000_0000), 3),
        "admkn" => (13, f64::from_bits(0x3fe0_7905_ecf0_a058), 0),
        "kn" => (13, f64::from_bits(0x3fe0_7654_320f_edcc), 0),
        "m/h" => (13, f64::from_bits(0x3f32_3456_789a_bcdf), 1),
        "m/hr" => (13, f64::from_bits(0x3f32_3456_789a_bcdf), 1),
        "m/s" => (13, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "m/sec" => (13, f64::from_bits(0x3ff0_0000_0000_0000), 1),
        "mph" => (13, f64::from_bits(0x3fdc_9c4d_a900_3eea), 1),
        _ => return None,
    };
    Some(tup)
}

fn parse_convert_unit(raw: &str, skip_pc: bool) -> Option<ParsedConvertUnit> {
    if !(skip_pc && raw == "pc") {
        if let Some((cat, factor, flags)) = lookup_excel_unit(raw) {
            return Some(ParsedConvertUnit {
                cat,
                factor,
                si_exp_total: 0,
                bin_mult: 1.0,
                flags,
            });
        }
    }

    const BIN_PREFIXES: &[(&str, f64)] = &[
        ("Yi", 1_208_925_819_614_629_174_706_176.0),
        ("Zi", 1_180_591_620_717_411_303_424.0),
        ("Ei", 1_152_921_504_606_846_976.0),
        ("Pi", 1_125_899_906_842_624.0),
        ("Ti", 1_099_511_627_776.0),
        ("Gi", 1_073_741_824.0),
        ("Mi", 1_048_576.0),
        ("ki", 1_024.0),
    ];
    for &(pfx, mult) in BIN_PREFIXES {
        if let Some(rest) = raw.strip_prefix(pfx) {
            if let Some((cat, factor, flags)) = lookup_excel_unit(rest) {
                if (flags & 0x02) != 0 {
                    return Some(ParsedConvertUnit {
                        cat,
                        factor,
                        si_exp_total: 0,
                        bin_mult: mult,
                        flags,
                    });
                }
            }
        }
    }

    const SI_PREFIXES: &[(&str, i32)] = &[
        ("da", 1),
        ("Y", 24),
        ("Z", 21),
        ("E", 18),
        ("P", 15),
        ("T", 12),
        ("G", 9),
        ("M", 6),
        ("k", 3),
        ("h", 2),
        ("e", 1),
        ("d", -1),
        ("c", -2),
        ("m", -3),
        ("u", -6),
        ("n", -9),
        ("p", -12),
        ("f", -15),
        ("a", -18),
        ("z", -21),
        ("y", -24),
    ];
    for &(pfx, exp) in SI_PREFIXES {
        if let Some(rest) = raw.strip_prefix(pfx) {
            if let Some((cat, factor, flags)) = lookup_excel_unit(rest) {
                if (flags & 0x01) != 0 {
                    let si_pow = (((flags >> 6) & 3) + 1) as i32;
                    return Some(ParsedConvertUnit {
                        cat,
                        factor,
                        si_exp_total: exp * si_pow,
                        bin_mult: 1.0,
                        flags,
                    });
                }
            }
        }
    }
    None
}

fn fn_convert(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<f64, ExcelError> {
    if args.len() != 3 {
        return Err(ExcelError::Value);
    }
    let val = atp_num_req(args, 0, ctx)?;
    // P47-T06 (`EXCEL.EXE 20468` `0x0149107e` -> `0x0142ac7b`,
    // `ev_c2196305da868d9dc758e51098dbc89c98f708feeec7fae46a680ab829d2812c`,
    // `ev_3347a1082bc8f60bfea33d74957d6e2240e7ae39f0609d8b6ecff85cbb0606a6`):
    // `CONVERT` extracts `from_unit` then `to_unit` via `0x0142ac7b`, which rejects `xltypeBool`
    // (`TRUE`/`FALSE`) with `#VALUE!` before `parse_convert_unit` (`#N/A`) runs.
    if ctx.is_arg_omitted(args[1].as_ref()) {
        return Err(ExcelError::Na);
    }
    let Some(e1) = args[1].as_ref() else {
        return Err(ExcelError::Na);
    };
    let v1 = super::eval::eval_to_scalar(e1, ctx);
    if matches!(v1, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    let from_s = coerce_to_text(&v1)?;
    if ctx.is_arg_omitted(args[2].as_ref()) {
        return Err(ExcelError::Na);
    }
    let Some(e2) = args[2].as_ref() else {
        return Err(ExcelError::Na);
    };
    let v2 = super::eval::eval_to_scalar(e2, ctx);
    if matches!(v2, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    let to_s = coerce_to_text(&v2)?;

    let mut u1 = parse_convert_unit(&from_s, false).ok_or(ExcelError::Na)?;
    let mut u2 = parse_convert_unit(&to_s, false).ok_or(ExcelError::Na)?;
    // Exact EXCEL.EXE ConvertPc_0x01490600 disambiguation: "pc" defaults to parsec (cat 2),
    // but switches to pico-calorie ("p" + "c", cat 6) when paired with an Energy unit!
    if u1.cat != u2.cat {
        if from_s == "pc" && u2.cat == 6 {
            u1 = parse_convert_unit(&from_s, true).ok_or(ExcelError::Na)?;
        } else if to_s == "pc" && u1.cat == 6 {
            u2 = parse_convert_unit(&to_s, true).ok_or(ExcelError::Na)?;
        }
    }
    if u1.cat != u2.cat {
        return Err(ExcelError::Na);
    }
    if u1.cat == 9 {
        let from_code = (u1.flags >> 3) & 7;
        let to_code = (u2.flags >> 3) & 7;
        let from_k_scale = 10.0_f64.powi(u1.si_exp_total);
        let to_k_scale = 10.0_f64.powi(u2.si_exp_total);
        return super::excel_formula_xll_calc::excel_convert_temp_f64(
            val,
            from_code,
            to_code,
            from_k_scale,
            to_k_scale,
        )
        .map_err(map_calc_err_fin);
    }
    use super::excel_formula_xll_calc::{excel_x87_div_pc64 as xdiv, excel_x87_mul_pc64 as xmul};
    // Exact EXCEL.EXE `0x014907aa..0x01490874` (`0x00aa56fe` / `0x005bad46` / `0x005bf80b`):
    // x87 PC=64 double-rounding preserves exact decimal scaling (e.g. `273150 * 0.001 == 273.15`).
    let net_si = u1.si_exp_total - u2.si_exp_total;
    let scale = xmul(10.0_f64.powi(net_si), xdiv(u1.bin_mult, u2.bin_mult));
    let primary = xmul(xdiv(xmul(val, u1.factor), u2.factor), scale);
    let out = if primary.is_finite() {
        primary
    } else {
        xmul(xmul(xdiv(val, u2.factor), u1.factor), scale)
    };
    if !out.is_finite() {
        return Err(ExcelError::Num);
    }
    Ok(out)
}
