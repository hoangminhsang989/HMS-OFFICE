use std::f64::consts::PI;
use std::ops::ControlFlow;

use crate::grid::{CellCoord, CellValue, ExcelError};

use super::ast::Expr;
use super::eval::{
    coerce_to_number_in_epoch, coerce_to_text, eval_expr, eval_to_array_grid, EvalContext,
    EvalValue, MAX_ARRAY_CELLS,
};
use super::functions::{eval_arg_scalar, f64_to_i64_finite, normalize_zero};
use super::functions_arrays::next_rand_unit_f64;
use super::functions_stats::{
    percentile_exc, percentile_inc, sample_median, sample_modes, sample_stdev_var,
};
use super::parser::parse_formula;

pub fn is_math_function(name: &str) -> bool {
    matches!(
        name,
        "ACOS"
            | "ACOSH"
            | "ACOT"
            | "ACOTH"
            | "AGGREGATE"
            | "ARABIC"
            | "ASIN"
            | "ASINH"
            | "ATAN"
            | "ATAN2"
            | "ATANH"
            | "BASE"
            | "CEILING"
            | "CEILING.MATH"
            | "CEILING.PRECISE"
            | "COMBIN"
            | "COMBINA"
            | "COS"
            | "COSH"
            | "COT"
            | "COTH"
            | "CSC"
            | "CSCH"
            | "DECIMAL"
            | "DEGREES"
            | "EVEN"
            | "FACT"
            | "FACTDOUBLE"
            | "FLOOR"
            | "FLOOR.MATH"
            | "FLOOR.PRECISE"
            | "GCD"
            | "ISO.CEILING"
            | "LCM"
            | "MDETERM"
            | "MINVERSE"
            | "MMULT"
            | "MROUND"
            | "MULTINOMIAL"
            | "MUNIT"
            | "ODD"
            | "PRODUCT"
            | "QUOTIENT"
            | "RADIANS"
            | "RAND"
            | "ROMAN"
            | "ROUNDBAHTDOWN"
            | "ROUNDBAHTUP"
            | "SEC"
            | "SECH"
            | "SERIESSUM"
            | "SIN"
            | "SINH"
            | "SQRTPI"
            | "SUBTOTAL"
            | "SUMPRODUCT"
            | "SUMSQ"
            | "SUMX2MY2"
            | "SUMX2PY2"
            | "SUMXMY2"
            | "TAN"
            | "TANH"
    )
}

pub fn dispatch_math_function(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    Some(match name {
        // Trig & Hyperbolic
        "SIN" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sin_f64(x).map_err(|_| ExcelError::Num)
        })),
        "COS" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_cos_f64(x).map_err(|_| ExcelError::Num)
        })),
        "TAN" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_tan_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "ATAN" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            Ok(normalize_zero(
                super::excel_formula_xll_calc::excel_atan_f64_x87(x),
            ))
        })),
        "ASIN" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_asin_f64(x).map_err(|_| ExcelError::Num)
        })),
        "ACOS" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_acos_f64(x).map_err(|_| ExcelError::Num)
        })),
        "ATAN2" => EvalValue::Scalar(fn_atan2(args, ctx)),
        "SINH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sinh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "COSH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_cosh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "TANH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_tanh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "ASINH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_asinh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "ACOSH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_acosh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "ATANH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_ws_atanh_f64(x).map_err(|_| ExcelError::Num)
        })),
        "COT" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_cot_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "COTH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_coth_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "ACOT" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_acot_f64(x).map_err(map_calc_err_math)
        })),
        "ACOTH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_acoth_f64(x).map_err(|_| ExcelError::Num)
        })),
        "CSC" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_csc_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "CSCH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_csch_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "SEC" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sec_f64(x).map_err(|e| match e {
                super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
                _ => ExcelError::Num,
            })
        })),
        "SECH" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sech_f64(x).map_err(|_| ExcelError::Num)
        })),
        "RADIANS" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_mul_f64(x, PI / 180.0).map_err(map_calc_err_math)
        })),
        "DEGREES" => EvalValue::Scalar(unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_mul_f64(x, 180.0 / PI).map_err(map_calc_err_math)
        })),
        "SQRTPI" => EvalValue::Scalar(atp_unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sqrtpi_f64(x).map_err(map_calc_err_math)
        })),
        "RAND" => EvalValue::Scalar(if !args.is_empty() {
            CellValue::Error(ExcelError::Value)
        } else {
            CellValue::Number(next_rand_unit_f64())
        }),

        // Rounding & Integer / Combinatorics
        "EVEN" => EvalValue::Scalar(fn_even_odd(args, ctx, true)),
        "ODD" => EvalValue::Scalar(fn_even_odd(args, ctx, false)),
        "MROUND" => EvalValue::Scalar(fn_mround(args, ctx)),
        "CEILING" => EvalValue::Scalar(fn_ceiling_legacy(args, ctx)),
        "CEILING.MATH" => EvalValue::Scalar(fn_ceiling_math(args, ctx)),
        "CEILING.PRECISE" | "ISO.CEILING" => EvalValue::Scalar(fn_ceiling_precise(args, ctx)),
        "FLOOR" => EvalValue::Scalar(fn_floor_legacy(args, ctx)),
        "FLOOR.MATH" => EvalValue::Scalar(fn_floor_math(args, ctx)),
        "FLOOR.PRECISE" => EvalValue::Scalar(fn_floor_precise(args, ctx)),
        "QUOTIENT" => EvalValue::Scalar(fn_quotient(args, ctx)),
        "GCD" => EvalValue::Scalar(fn_gcd(args, ctx)),
        "LCM" => EvalValue::Scalar(fn_lcm(args, ctx)),
        "FACT" => EvalValue::Scalar(fn_fact(args, ctx)),
        "FACTDOUBLE" => EvalValue::Scalar(fn_factdouble(args, ctx)),
        "COMBIN" => EvalValue::Scalar(fn_combin(args, ctx, false)),
        "COMBINA" => EvalValue::Scalar(fn_combin(args, ctx, true)),
        "MULTINOMIAL" => EvalValue::Scalar(fn_multinomial(args, ctx)),
        "ROUNDBAHTDOWN" => EvalValue::Scalar(fn_round_baht(args, ctx, false)),
        "ROUNDBAHTUP" => EvalValue::Scalar(fn_round_baht(args, ctx, true)),

        // Radix & Roman
        "BASE" => EvalValue::Scalar(fn_base(args, ctx)),
        "DECIMAL" => EvalValue::Scalar(fn_decimal(args, ctx)),
        "ROMAN" => EvalValue::Scalar(fn_roman(args, ctx)),
        "ARABIC" => EvalValue::Scalar(fn_arabic(args, ctx)),

        // Aggregation & Series
        "PRODUCT" => EvalValue::Scalar(fn_product(args, ctx)),
        "SERIESSUM" => EvalValue::Scalar(fn_seriessum(args, ctx)),
        "SUMSQ" => EvalValue::Scalar(fn_sumsq(args, ctx)),
        "SUMPRODUCT" => EvalValue::Scalar(fn_sumproduct(args, ctx)),
        "SUMX2MY2" => EvalValue::Scalar(fn_sum_pairs(args, ctx, PairOp::X2MinusY2)),
        "SUMX2PY2" => EvalValue::Scalar(fn_sum_pairs(args, ctx, PairOp::X2PlusY2)),
        "SUMXMY2" => EvalValue::Scalar(fn_sum_pairs(args, ctx, PairOp::XMinusY2)),
        "SUBTOTAL" => fn_subtotal(args, ctx),
        "AGGREGATE" => EvalValue::Scalar(fn_aggregate(args, ctx)),

        // Matrix
        "MUNIT" => fn_munit(args, ctx),
        "MMULT" => fn_mmult(args, ctx),
        "MDETERM" => EvalValue::Scalar(fn_mdeterm(args, ctx)),
        "MINVERSE" => fn_minverse(args, ctx),

        _ => return None,
    })
}

fn unary_num<F>(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: F) -> CellValue
where
    F: FnOnce(f64) -> Result<f64, ExcelError>,
{
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match op(x) {
        Ok(r) if r.is_finite() => CellValue::Number(normalize_zero(r)),
        Ok(_) => CellValue::Error(ExcelError::Num),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_atan2(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // Excel ATAN2 takes (x_num, y_num), opposite order of Rust's y.atan2(x)!
    let x =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let y =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_atan2_f64(x, y) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_even_odd(args: &[Option<Expr>], ctx: &EvalContext<'_>, is_even: bool) -> CellValue {
    unary_num(args, ctx, |x| {
        if x == 0.0 {
            return Ok(if is_even { 0.0 } else { 1.0 });
        }
        let sign = if x < 0.0 { -1.0 } else { 1.0 };
        let abs_x = x.abs();
        let out = if is_even {
            (abs_x / 2.0).ceil() * 2.0
        } else {
            let c = abs_x.ceil();
            if c % 2.0 == 0.0 {
                c + 1.0
            } else {
                c
            }
        };
        Ok(normalize_zero(sign * out))
    })
}

#[inline]
fn finite_number_cell(v: f64) -> CellValue {
    if v.is_finite() {
        CellValue::Number(normalize_zero(v))
    } else {
        CellValue::Error(ExcelError::Num)
    }
}

fn map_calc_err_math(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
    match e {
        super::excel_formula_xll_calc::CalcError::Null => ExcelError::Null,
        super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
        super::excel_formula_xll_calc::CalcError::Value => ExcelError::Value,
        super::excel_formula_xll_calc::CalcError::Ref => ExcelError::Ref,
        super::excel_formula_xll_calc::CalcError::Name => ExcelError::Name,
        super::excel_formula_xll_calc::CalcError::Num => ExcelError::Num,
        super::excel_formula_xll_calc::CalcError::Na => ExcelError::Na,
        super::excel_formula_xll_calc::CalcError::GettingData => ExcelError::Value,
        super::excel_formula_xll_calc::CalcError::Spill => ExcelError::Spill,
        super::excel_formula_xll_calc::CalcError::Calc => ExcelError::Calc,
    }
}

#[inline]
fn atp_coerce_to_number(v: &CellValue, date_1904: bool) -> Result<f64, ExcelError> {
    if matches!(v, CellValue::Bool(_)) {
        return Err(ExcelError::Value);
    }
    coerce_to_number_in_epoch(v, date_1904)
}

fn atp_unary_num<F>(args: &[Option<Expr>], ctx: &EvalContext<'_>, f: F) -> CellValue
where
    F: FnOnce(f64) -> Result<f64, ExcelError>,
{
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let raw = match super::eval::eval_atp_req_scalar(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let x = match atp_coerce_to_number(&raw, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match f(x) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_mround(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // P46-T03 & P49-T07 (`EXCEL.EXE 20468` `ATP_ArgCoerce` `0x00eb19c4`, `0x00eb1a94`,
    // `ev_2104b94c74328299f34d3e0f4aa30fdbfe5caa13031399a1b08350c761ba8809`,
    // `ev_2f3dbaef704830a0854dfe0eba7763c35d2306ee1dcf969cce55ab93036bc0e2`):
    // evaluate & check omission strictly left-to-right so `MROUND(1/0,)` -> `#DIV/0!`.
    let num_v = match super::eval::eval_atp_req_scalar(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let num = match atp_coerce_to_number(&num_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let mult_v = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let mult = match atp_coerce_to_number(&mult_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_mround(num, mult) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_ceiling_legacy(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_ceiling_legacy(num, sig) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_ceiling_precise(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig = if let Some(sv) =
        super::eval::eval_opt_arg_scalar(args.get(1).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&sv, ctx.date_1904()) {
            Ok(v) => v.abs(),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1.0
    };
    match super::excel_formula_xll_calc::excel_ceiling_math(num, sig, 0.0) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_ceiling_math(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig = if let Some(sv) =
        super::eval::eval_opt_arg_scalar(args.get(1).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&sv, ctx.date_1904()) {
            Ok(v) => v.abs(),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1.0
    };
    let mode = if let Some(mv) =
        super::eval::eval_opt_arg_scalar(args.get(2).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&mv, ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        0.0
    };
    match super::excel_formula_xll_calc::excel_ceiling_math(num, sig, mode) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_floor_legacy(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_floor_legacy(num, sig) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_floor_precise(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig = if let Some(sv) =
        super::eval::eval_opt_arg_scalar(args.get(1).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&sv, ctx.date_1904()) {
            Ok(v) => v.abs(),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1.0
    };
    match super::excel_formula_xll_calc::excel_floor_math(num, sig, 0.0) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_floor_math(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let sig = if let Some(sv) =
        super::eval::eval_opt_arg_scalar(args.get(1).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&sv, ctx.date_1904()) {
            Ok(v) => v.abs(),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1.0
    };
    let mode = if let Some(mv) =
        super::eval::eval_opt_arg_scalar(args.get(2).and_then(|a| a.as_ref()), ctx)
    {
        match coerce_to_number_in_epoch(&mv, ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        0.0
    };
    match super::excel_formula_xll_calc::excel_floor_math(num, sig, mode) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_quotient(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let num_v = match super::eval::eval_atp_req_scalar(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let num = match atp_coerce_to_number(&num_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let den_v = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let den = match atp_coerce_to_number(&den_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if den == 0.0 {
        return CellValue::Error(ExcelError::Div0);
    }
    // P39-T11: Exact `EXCEL.EXE` `QUOTIENT` (`0x00e262ca..=0x00e263d9`, `0x0055f2ce`, `0x005bb900`;
    // `ev_6cbfdf43edaefeb6926f670192f0e45876403273037b5ad4a538458c4cddb1e5`,
    // `ev_ed547e45e38bba51aa57130313c0b5c10492659ad15d5181dc54ca8e81ee8038`,
    // `ev_e606b52dd39b12da4d020be3f2f614600a3b8c38aa0bbeba5adcb3318575758b`): exact `den == 0.0`
    // raises `#DIV/0!`, whereas ANY division fault (including subnormal `den` or overflow) maps
    // to `#NUM!` before truncation.
    let q = match super::excel_formula_xll_calc::excel_div_f64(num, den) {
        Ok(v) => v,
        Err(_) => return CellValue::Error(ExcelError::Num),
    };
    finite_number_cell(q.trunc())
}

fn collect_nonneg_ints(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Result<Vec<u64>, ExcelError> {
    if args.is_empty() {
        return Err(ExcelError::Value);
    }
    // P47-T04 (`EXCEL.EXE 20468` `0x0143ab20` + `0x01435ac5`,
    // `ev_8efb275343131e787dfe9e887e32450697da11b74059ee0a3086afa0432d3210`,
    // `ev_21ed56002fbcf47c57d76242313bbe560393a67c24ff0072d90d9f3c81da910e`):
    // - 1x1 `Ref` pointing to an empty cell (`xltypeNil`) is skipped; if all args are skipped,
    //   `count == 0` returns `#VALUE!` (`0x0143acad`).
    // - Multi-cell `Ref` and `Array` coerce every cell via `0x01435ac5` (`Empty -> 0.0`,
    //   numeric text `"12" -> 12.0`, non-numeric text / `Bool` -> `#VALUE!`, `Error` -> `e`).
    let mut vals = Vec::new();
    for (idx, arg) in args.iter().enumerate() {
        // Exact `ATP_ArgCoerce` (`0x00c0e973`, `P48-T08`): omitted required arg 0 (including
        // `LET(v,,GCD(v,18))` `xltypeMissing`) yields `#N/A`; omitted optional varargs (`idx >= 1`)
        // are skipped rather than coerced to `0.0`.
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
                if idx == 0 {
                    return Err(ExcelError::Na);
                }
                continue;
            }
            EvalValue::Scalar(v) => vals.push(atp_coerce_to_number(&v, ctx.date_1904())?),
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        vals.push(atp_coerce_to_number(&cell, ctx.date_1904())?);
                    }
                }
            }
            EvalValue::Ref(r) => {
                // P48-T07 (`EXCEL.EXE 20468` `0x01433d72`, `0x0142ad93`,
                // `ev_5466c16f259136808b8d56c1373cddcc71ce44d9d7ad55428d253b43d849ec50`,
                // `ev_f277aac1693e4841b5455c8eb414e7f289ad0b128901b98e02703c4ba56f15ea`):
                // ATP `GCD`/`LCM`/`MULTINOMIAL` reject multi-area unions (`(A2,A3)`) and 3D references
                // (`Sheet1:Sigma_48!A2`) with `#VALUE!`, returning `#REF!` only on deleted sheets.
                if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                    return Err(ExcelError::Ref);
                }
                if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                    return Err(ExcelError::Value);
                }
                let single_cell = r.areas[0].min_row == r.areas[0].max_row
                    && r.areas[0].min_col == r.areas[0].max_col;
                if single_cell {
                    let a = &r.areas[0];
                    let v = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                    if !matches!(v, CellValue::Empty) {
                        vals.push(atp_coerce_to_number(&v, ctx.date_1904())?);
                    }
                } else {
                    for area in r.areas {
                        let total_cells = (area.max_row - area.min_row + 1) as u64
                            * (area.max_col - area.min_col + 1) as u64;
                        for &s_idx in &area.sheet_indices {
                            let ws = ctx.wb.sheet_by_index(s_idx);
                            let mut non_empty_count: u64 = 0;
                            let flow = ws.visit_range_non_empty(
                                area.min_row,
                                area.max_row,
                                area.min_col,
                                area.max_col,
                                |coord, rec| {
                                    if ctx
                                        .override_cell
                                        .as_ref()
                                        .is_some_and(|(os, oc, _)| *os == s_idx && *oc == coord)
                                    {
                                        return ControlFlow::Continue(());
                                    }
                                    let v = ctx.wb.resolve_value(&rec.value);
                                    if !matches!(v, CellValue::Empty) {
                                        non_empty_count += 1;
                                        match atp_coerce_to_number(&v, ctx.date_1904()) {
                                            Ok(n) => vals.push(n),
                                            Err(e) => return ControlFlow::Break(e),
                                        }
                                    }
                                    ControlFlow::Continue(())
                                },
                            );
                            if let ControlFlow::Break(e) = flow {
                                return Err(e);
                            }
                            if let Some((os, oc, ref ov)) = ctx.override_cell {
                                if os == s_idx
                                    && oc.row >= area.min_row
                                    && oc.row <= area.max_row
                                    && oc.col >= area.min_col
                                    && oc.col <= area.max_col
                                    && !matches!(ov, CellValue::Empty)
                                {
                                    non_empty_count += 1;
                                    vals.push(atp_coerce_to_number(ov, ctx.date_1904())?);
                                }
                            }
                            if non_empty_count < total_cells {
                                vals.push(0.0);
                            }
                        }
                    }
                }
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => return Err(ExcelError::Value),
        }
    }
    if vals.is_empty() {
        return Err(ExcelError::Value);
    }
    let mut ints = Vec::with_capacity(vals.len());
    for n in vals {
        if !n.is_finite() || n < 0.0 || n > 9_007_199_254_740_992.0 {
            return Err(ExcelError::Num);
        }
        ints.push(n.trunc() as u64);
    }
    Ok(ints)
}

#[inline]
fn gcd_u64(mut a: u64, mut b: u64) -> u64 {
    while b != 0 {
        let r = a % b;
        a = b;
        b = r;
    }
    a
}

fn fn_gcd(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let ints = match collect_nonneg_ints(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if ints.is_empty() {
        return CellValue::Number(0.0);
    }
    let mut g = 0u64;
    for v in ints {
        g = gcd_u64(g, v);
    }
    CellValue::Number(g as f64)
}

fn fn_lcm(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let ints = match collect_nonneg_ints(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if ints.is_empty() {
        return CellValue::Number(0.0);
    }
    let mut lcm = 1u128;
    for v in ints {
        if v == 0 {
            return CellValue::Number(0.0);
        }
        let g = gcd_u64((lcm % v as u128) as u64, v) as u128;
        lcm = match (lcm / g).checked_mul(v as u128) {
            Some(n) if n <= 9_007_199_254_740_992 => n,
            _ => return CellValue::Error(ExcelError::Num),
        };
    }
    CellValue::Number(lcm as f64)
}

fn fn_fact(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    unary_num(args, ctx, |x| {
        super::excel_formula_xll_calc::excel_fact_f64(x).map_err(map_calc_err_math)
    })
}

fn fn_factdouble(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    atp_unary_num(args, ctx, |x| {
        super::excel_formula_xll_calc::excel_factdouble_f64(x).map_err(map_calc_err_math)
    })
}

fn fn_combin(args: &[Option<Expr>], ctx: &EvalContext<'_>, with_rep: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let k_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if with_rep {
        match super::excel_formula_xll_calc::excel_combina_f64_raw(n_f, k_f) {
            Ok(v) => CellValue::Number(v),
            Err(e) => CellValue::Error(map_calc_err_math(e)),
        }
    } else {
        match super::excel_formula_xll_calc::excel_combin_f64_raw(n_f, k_f) {
            Ok(v) => CellValue::Number(v),
            Err(e) => CellValue::Error(map_calc_err_math(e)),
        }
    }
}

fn fn_multinomial(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let ints = match collect_nonneg_ints(args, ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let i64s: Vec<i64> = ints.into_iter().map(|v| v as i64).collect();
    match super::excel_formula_xll_calc::excel_multinomial_f64(&i64s) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_round_baht(args: &[Option<Expr>], ctx: &EvalContext<'_>, up: bool) -> CellValue {
    unary_num(args, ctx, |x| {
        let scaled = x * 4.0;
        let q = if up {
            if scaled >= 0.0 {
                scaled.ceil()
            } else {
                scaled.floor()
            }
        } else {
            scaled.trunc()
        };
        Ok(normalize_zero(q / 4.0))
    })
}

fn fn_base(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let num =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let radix =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let min_len = if args.len() == 3 && !ctx.is_arg_omitted(args[2].as_ref()) {
        if let Some(expr) = args[2].as_ref() {
            let ev = eval_expr(expr, ctx);
            if matches!(ev, EvalValue::Missing) {
                0
            } else {
                let sc = super::eval::eval_value_to_scalar(ev, ctx);
                let min_len_f = match coerce_to_number_in_epoch(&sc, ctx.date_1904()) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(e),
                };
                if !min_len_f.is_finite() || min_len_f < 0.0 {
                    return CellValue::Error(ExcelError::Num);
                }
                match f64_to_i64_finite(min_len_f) {
                    Ok(v) => v,
                    Err(e) => return CellValue::Error(e),
                }
            }
        } else {
            0
        }
    } else {
        0
    };
    if !num.is_finite()
        || num < 0.0
        || num >= 9_007_199_254_740_992.0
        || !(2..=36).contains(&radix)
        || !(0..=255).contains(&min_len)
    {
        return CellValue::Error(ExcelError::Num);
    }
    let mut n = num.trunc() as u64;
    let r = radix as u64;
    let mut digits = Vec::new();
    if n == 0 {
        digits.push('0');
    } else {
        while n > 0 {
            let rem = (n % r) as u8;
            let ch = if rem < 10 {
                (b'0' + rem) as char
            } else {
                (b'A' + (rem - 10)) as char
            };
            digits.push(ch);
            n /= r;
        }
    }
    while digits.len() < min_len as usize {
        digits.push('0');
    }
    digits.reverse();
    CellValue::Text(digits.into_iter().collect())
}

fn fn_decimal(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let radix_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    match super::excel_formula_xll_calc::excel_decimal_f64(&units, radix_f) {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_roman(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let form = if args.len() == 2 && !ctx.is_arg_omitted(args[1].as_ref()) {
        if let Some(expr) = args[1].as_ref() {
            let ev = eval_expr(expr, ctx);
            if matches!(ev, EvalValue::Missing) {
                0
            } else {
                let fv = super::eval::eval_value_to_scalar(ev, ctx);
                match fv {
                    CellValue::Bool(true) => 0,
                    CellValue::Bool(false) => 4,
                    other => match coerce_to_number_in_epoch(&other, ctx.date_1904())
                        .and_then(f64_to_i64_finite)
                    {
                        Ok(v) => v,
                        Err(e) => return CellValue::Error(e),
                    },
                }
            }
        } else {
            0
        }
    } else {
        0
    };
    if !(0..=3999).contains(&n) || !(0..=4).contains(&form) {
        return CellValue::Error(ExcelError::Value);
    }
    if n == 0 {
        return CellValue::Text(String::new());
    }
    const TABLE: &[(i64, &str, i64)] = &[
        (1000, "M", 0),
        (999, "IM", 4),
        (995, "VM", 3),
        (990, "XM", 2),
        (950, "LM", 1),
        (900, "CM", 0),
        (500, "D", 0),
        (499, "ID", 4),
        (495, "VD", 3),
        (490, "XD", 2),
        (450, "LD", 1),
        (400, "CD", 0),
        (100, "C", 0),
        (99, "IC", 2),
        (95, "VC", 1),
        (90, "XC", 0),
        (50, "L", 0),
        (49, "IL", 2),
        (45, "VL", 1),
        (40, "XL", 0),
        (10, "X", 0),
        (9, "IX", 0),
        (5, "V", 0),
        (4, "IV", 0),
        (1, "I", 0),
    ];
    let mut rem = n;
    let mut out = String::new();
    while rem > 0 {
        for &(val, sym, min_form) in TABLE {
            if rem >= val && form >= min_form {
                out.push_str(sym);
                rem -= val;
                break;
            }
        }
    }
    CellValue::Text(out)
}

fn fn_arabic(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    if super::excel_formula_xll_calc::excel_str_to_utf16(&text).len() > 255 {
        return CellValue::Error(ExcelError::Value);
    }
    let trimmed = text.trim_matches(|c| matches!(c, ' ' | '\t' | '\r' | '\n'));
    if trimmed.is_empty() {
        return CellValue::Number(0.0);
    }
    let (neg, body) = if let Some(rest) = trimmed.strip_prefix('-') {
        (true, rest)
    } else {
        (false, trimmed)
    };
    if body.is_empty() {
        return CellValue::Error(if neg {
            ExcelError::Num
        } else {
            ExcelError::Value
        });
    }
    let mut vals = Vec::with_capacity(body.len());
    for ch in body.chars() {
        let v = match ch.to_ascii_uppercase() {
            'I' => 1,
            'V' => 5,
            'X' => 10,
            'L' => 50,
            'C' => 100,
            'D' => 500,
            'M' => 1000,
            _ => return CellValue::Error(ExcelError::Value),
        };
        vals.push(v);
    }
    let mut total = 0i64;
    let mut max_right = 0i64;
    for &v in vals.iter().rev() {
        if v < max_right {
            total -= v;
        } else {
            max_right = v;
            total += v;
        }
    }
    if neg {
        total = -total;
    }
    CellValue::Number(normalize_zero(total as f64))
}

fn fn_product(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut prod = 1.0f64;
    let mut seen = false;
    let mut overflow = false;
    match super::functions::for_each_numeric_arg_opts(args, ctx, false, false, |n| {
        seen = true;
        if !overflow {
            match super::excel_formula_xll_calc::excel_mul_f64(prod, n) {
                Ok(v) => prod = v,
                Err(_) => overflow = true,
            }
        }
    }) {
        Ok(()) => {
            if !seen {
                CellValue::Number(0.0)
            } else if !overflow && prod.is_finite() {
                CellValue::Number(normalize_zero(prod))
            } else {
                CellValue::Error(ExcelError::Num)
            }
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_seriessum(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let x_v = match super::eval::eval_atp_req_scalar(args[0].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let x = match atp_coerce_to_number(&x_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let n_v = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let n = match atp_coerce_to_number(&n_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let m_v = match super::eval::eval_atp_req_scalar(args[2].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let m = match atp_coerce_to_number(&m_v, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    // P53-T05 (`EXCEL.EXE 20468` `0x01434652 -> 0x01435ac5 -> 0x00eb61eb`, `0x01434940`,
    // `rgfn 0x02ccd97c`, `ev_0d634dbb8416988a71fad96c52a3076110d85325df969ac0c1e9087fd6a36518`,
    // `ev_162b4f278dc055e0e972e1fab79fca16dc83666da443d006b587e8a58c2e29ab`,
    // `ev_2d260231018ecfefbb854d2696c0fc6dea2cf115db5c3392b583ab4a6f93ea36`):
    // Routes `coefficients` (`args[3]`) through ATP Stage-1 `CoerceMulti` (`eval_atp_array_arg`)
    // so scalar & `1x1` `Ref` coerce numeric text and `Empty -> [0.0]` (allowing `0^(-1)`/`0^0`
    // -> `#NUM!`), while multi-cell `Ref` skips `Empty` without advancing the exponent and
    // rejects multi-cell `Text`/`Bool` with `#VALUE!`.
    let coeffs = match super::functions_fin_eng::eval_atp_array_arg(args[3].as_ref(), ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let mut nums = Vec::new();
    for row in coeffs {
        for cell in row {
            match cell {
                CellValue::Empty => continue,
                CellValue::Number(v) => nums.push(v),
                CellValue::Error(e) => return CellValue::Error(e),
                _ => return CellValue::Error(ExcelError::Value),
            }
        }
    }
    match super::excel_formula_xll_calc::excel_seriessum_f64(x, n, m, &nums) {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(e) => CellValue::Error(map_calc_err_math(e)),
    }
}

fn fn_sumsq(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut sum = 0.0f64;
    let mut overflow = false;
    match super::functions::for_each_numeric_arg_opts(args, ctx, false, false, |n| {
        if !overflow {
            match super::excel_formula_xll_calc::excel_mul_f64(n, n) {
                Ok(sq) => sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, sq),
                Err(_) => overflow = true,
            }
        }
    }) {
        Ok(()) => {
            if !overflow && sum.is_finite() {
                CellValue::Number(normalize_zero(sum))
            } else {
                CellValue::Error(ExcelError::Num)
            }
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_sumproduct(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    // P55-T06 (`EXCEL.EXE 20468` `0x00b7240c`, `rgfn 0x02ccb3b8`,
    // `ev_ae8b23646c00aad33a5fd5dba2e7e3e9b034260a3211c1169ebab3c52ad789e8`,
    // `ev_2dac4fd9d536cbcbc82c7ba5f4a47e380da3ee7510e4b1a85425f806a341d70a`):
    // Excel 2021 `SUMPRODUCT` loops `0..argc` up to the 255-argument limit (not legacy BIFF8 30).
    if args.is_empty() || args.len() > 255 {
        return CellValue::Error(ExcelError::Value);
    }
    let mut grids = Vec::with_capacity(args.len());
    for arg in args {
        let Some(expr) = arg else {
            return CellValue::Error(ExcelError::Value);
        };
        let val = eval_expr(expr, ctx);
        // P36-T07: Excel 16 `SUMPRODUCT` validates outer `(rows, cols)` shape on `RefArray`
        // (mismatch -> `#VALUE!`) and treats every `RefArray` element as `0.0` without propagating
        // element errors (`SUMPRODUCT(OFFSET(B1,{0,1,2},0)) == 0.0`).
        let g = match val {
            EvalValue::RefArray { rows, cols, .. } => {
                if rows == 0 || cols == 0 {
                    return CellValue::Error(ExcelError::Value);
                }
                vec![vec![CellValue::Empty; cols]; rows]
            }
            other => match eval_to_array_grid(other, ctx) {
                Ok(g) => g,
                Err(e) => return CellValue::Error(e),
            },
        };
        grids.push(g);
    }
    let rows = grids[0].len();
    let cols = grids[0].first().map_or(0, Vec::len);
    if rows == 0 || cols == 0 {
        return CellValue::Error(ExcelError::Value);
    }
    for g in &grids[1..] {
        if g.len() != rows || g.first().map_or(0, Vec::len) != cols {
            return CellValue::Error(ExcelError::Value);
        }
    }
    let mut sum = 0.0f64;
    let mut overflow = false;
    for r in 0..rows {
        for c in 0..cols {
            let mut prod = 1.0f64;
            let mut row_ovf = false;
            for g in &grids {
                match &g[r][c] {
                    CellValue::Number(n) => {
                        if !row_ovf {
                            match super::excel_formula_xll_calc::excel_mul_f64(prod, *n) {
                                Ok(v) => prod = v,
                                Err(_) => {
                                    row_ovf = true;
                                    overflow = true;
                                    prod = 0.0;
                                }
                            }
                        }
                    }
                    CellValue::Error(e) => return CellValue::Error(*e),
                    _ => prod = 0.0,
                }
            }
            if !overflow {
                sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, prod);
                if !sum.is_finite() {
                    overflow = true;
                }
            }
        }
    }
    if !overflow && sum.is_finite() {
        CellValue::Number(normalize_zero(sum))
    } else {
        CellValue::Error(ExcelError::Num)
    }
}

#[derive(Clone, Copy)]
enum PairOp {
    X2MinusY2,
    X2PlusY2,
    XMinusY2,
}

fn fn_sum_pairs(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: PairOp) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let (Some(e1), Some(e2)) = (args[0].as_ref(), args[1].as_ref()) else {
        return CellValue::Error(ExcelError::Value);
    };
    let g1 = match eval_to_array_grid(eval_expr(e1, ctx), ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let g2 = match eval_to_array_grid(eval_expr(e2, ctx), ctx) {
        Ok(g) => g,
        Err(e) => return CellValue::Error(e),
    };
    let flat1: Vec<CellValue> = g1.into_iter().flatten().collect();
    let flat2: Vec<CellValue> = g2.into_iter().flatten().collect();
    if flat1.len() != flat2.len() {
        return CellValue::Error(ExcelError::Na);
    }
    let mut sum = 0.0f64;
    for (a, b) in flat1.iter().zip(flat2.iter()) {
        if let CellValue::Error(e) = a {
            return CellValue::Error(*e);
        }
        if let CellValue::Error(e) = b {
            return CellValue::Error(*e);
        }
        if let (CellValue::Number(x), CellValue::Number(y)) = (a, b) {
            sum += match op {
                PairOp::X2MinusY2 => x * x - y * y,
                PairOp::X2PlusY2 => x * x + y * y,
                PairOp::XMinusY2 => (x - y) * (x - y),
            };
        }
    }
    if sum.is_finite() {
        CellValue::Number(normalize_zero(sum))
    } else {
        CellValue::Error(ExcelError::Num)
    }
}

// ============================================================================
// SUBTOTAL & AGGREGATE (hidden row + nested SUBTOTAL/AGGREGATE awareness)
// ============================================================================

fn ast_has_subtotal_or_aggregate(expr: &Expr) -> bool {
    match expr {
        Expr::Call { name, args } => {
            if name == "SUBTOTAL" || name == "AGGREGATE" {
                return true;
            }
            args.iter().flatten().any(ast_has_subtotal_or_aggregate)
        }
        Expr::DynamicCall { callee, args } => {
            ast_has_subtotal_or_aggregate(callee)
                || args.iter().flatten().any(ast_has_subtotal_or_aggregate)
        }
        Expr::Unary { expr, .. } | Expr::Postfix { expr, .. } | Expr::Paren(expr) => {
            ast_has_subtotal_or_aggregate(expr)
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => {
            ast_has_subtotal_or_aggregate(left) || ast_has_subtotal_or_aggregate(right)
        }
        Expr::Union(items) => items.iter().any(ast_has_subtotal_or_aggregate),
        Expr::ArrayLit(rows) => rows
            .iter()
            .any(|row| row.iter().any(ast_has_subtotal_or_aggregate)),
        _ => false,
    }
}

fn cell_is_nested_subtotal(ctx: &EvalContext<'_>, sheet_idx: usize, coord: CellCoord) -> bool {
    let Some(formula) = ctx
        .wb
        .sheet_by_index(sheet_idx)
        .get_record(coord)
        .and_then(|r| r.formula.as_deref())
    else {
        return false;
    };
    let upper = formula.to_ascii_uppercase();
    if !upper.contains("SUBTOTAL") && !upper.contains("AGGREGATE") {
        return false;
    }
    parse_formula(formula)
        .map(|expr| ast_has_subtotal_or_aggregate(&expr))
        .unwrap_or(false)
}

#[derive(Clone, Copy)]
enum SubtotalErrorMode {
    Propagate,
    Skip,
    Keep,
}

#[derive(Copy, Clone, PartialEq, Eq)]
enum MissingSheetSubtotalPolicy {
    /// Standard `SUBTOTAL` / materialized `AGGREGATE` / array `AGGREGATE(12..19)`: follow `err_mode`.
    FollowErr,
    /// `AGGREGATE(12..19)`: mark missing single-sheet `Ref` materialized in the workbook cache,
    /// then follow `err_mode`.
    MaterializeAndFollowErr,
    /// `AGGREGATE(1..11)`: if the missing sheet has been materialized in the workbook cache by an
    /// array-coercion function (`MEDIAN`/`LARGE`/`IRR`/`LINEST`/`AGGREGATE(12..19)`), follow
    /// `err_mode`; otherwise use clean-workbook unmaterialized behavior (`fnum == 2 -> Skip`,
    /// `fnum == 3 -> Keep`, `fnum in {1, 4..11} -> Propagate #REF!`).
    AggregateRef(i64),
}

#[derive(Copy, Clone)]
struct SubtotalCollectOpts {
    ignore_manual_hidden: bool,
    ignore_filter_hidden: bool,
    err_mode: SubtotalErrorMode,
    ignore_nested: bool,
    require_ref: bool,
    missing_policy: MissingSheetSubtotalPolicy,
}

fn collect_subtotal_items(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    opts: SubtotalCollectOpts,
) -> Result<Vec<CellValue>, ExcelError> {
    let SubtotalCollectOpts {
        ignore_manual_hidden,
        ignore_filter_hidden,
        err_mode,
        ignore_nested,
        require_ref,
        missing_policy,
    } = opts;
    // P57-T04A: Pre-evaluate all supplied arguments left-to-right; when `require_ref` is true
    // (`SUBTOTAL` and `AGGREGATE(1..=13)`), direct scalar errors (`IF(TRUE,1/0)`) and non-ref
    // arguments propagate BEFORE dereferencing missing single-sheet `Ref` operands.
    let mut evaled: Vec<EvalValue> = Vec::with_capacity(args.len());
    for arg in args {
        let Some(expr) = arg else {
            continue;
        };
        let ev = eval_expr(expr, ctx);
        if require_ref {
            match &ev {
                EvalValue::Missing => return Err(ExcelError::Value),
                EvalValue::Scalar(CellValue::Error(e)) => return Err(*e),
                EvalValue::Scalar(_)
                | EvalValue::Array(_)
                | EvalValue::RefArray { .. }
                | EvalValue::Lambda(_) => return Err(ExcelError::Value),
                EvalValue::Ref(_) => {}
            }
        }
        evaled.push(ev);
    }

    let mut items = Vec::new();
    for ev in evaled {
        match ev {
            EvalValue::Missing => {
                if require_ref {
                    return Err(ExcelError::Value);
                }
            }
            EvalValue::Scalar(v) => {
                if require_ref {
                    if let CellValue::Error(e) = v {
                        return Err(e);
                    }
                    return Err(ExcelError::Value);
                }
                if let CellValue::Error(e) = v {
                    match err_mode {
                        SubtotalErrorMode::Propagate => return Err(e),
                        SubtotalErrorMode::Skip => {}
                        SubtotalErrorMode::Keep => items.push(CellValue::Error(e)),
                    }
                } else {
                    items.push(v);
                }
            }
            EvalValue::Array(rows) => {
                if require_ref {
                    return Err(ExcelError::Value);
                }
                for row in rows {
                    for cell in row {
                        if let CellValue::Error(e) = cell {
                            match err_mode {
                                SubtotalErrorMode::Propagate => return Err(e),
                                SubtotalErrorMode::Skip => {}
                                SubtotalErrorMode::Keep => items.push(CellValue::Error(e)),
                            }
                        } else {
                            items.push(cell);
                        }
                    }
                }
            }
            EvalValue::Ref(r) => {
                if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                    return Err(ExcelError::Value);
                }
                for area in r.areas {
                    // P56-T04 & P57-T04D (`EXCEL.EXE 20468` `SUBTOTAL` `0x02cccb38`/`0x00b6ac89`,
                    // `AGGREGATE` `0x02cce7dc`/`0x005e667d`): missing single-sheet `ptgArea3d`
                    // (`sheet_indices.is_empty()`).
                    if area.sheet_indices.is_empty() {
                        let eff_mode = match missing_policy {
                            MissingSheetSubtotalPolicy::FollowErr => err_mode,
                            MissingSheetSubtotalPolicy::MaterializeAndFollowErr => {
                                if let Some(ref mk) = area.missing_sheet_key {
                                    ctx.wb.mark_missing_sheet_materialized(mk);
                                }
                                err_mode
                            }
                            MissingSheetSubtotalPolicy::AggregateRef(fnum) => {
                                let materialized = area
                                    .missing_sheet_key
                                    .as_deref()
                                    .is_some_and(|mk| ctx.wb.is_missing_sheet_materialized(mk));
                                if materialized {
                                    err_mode
                                } else {
                                    match fnum {
                                        2 => SubtotalErrorMode::Skip,
                                        3 => SubtotalErrorMode::Keep,
                                        _ => SubtotalErrorMode::Propagate,
                                    }
                                }
                            }
                        };
                        match eff_mode {
                            SubtotalErrorMode::Propagate => return Err(ExcelError::Ref),
                            SubtotalErrorMode::Skip => continue,
                            SubtotalErrorMode::Keep => {
                                let rows = (area.max_row as usize)
                                    .saturating_sub(area.min_row as usize)
                                    + 1;
                                let cols = (area.max_col as usize)
                                    .saturating_sub(area.min_col as usize)
                                    + 1;
                                let total = rows.saturating_mul(cols);
                                items.reserve(total.min(1024));
                                for _ in 0..total {
                                    items.push(CellValue::Error(ExcelError::Ref));
                                }
                                continue;
                            }
                        }
                    }
                    for &s_idx in &area.sheet_indices {
                        // P50-T01 (`EXCEL.EXE 20468` `0x00b6ac89`,
                        // `ev_916372ef542bc65ed11d5c5079576c92234132dbcb29a7cb4eac17da6c408d4e`):
                        // record self/SCC/downstream circular dependency on every SUBTOTAL/AGGREGATE ref area.
                        ctx.check_area_self_cycle(
                            s_idx,
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                        );
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |coord, rec| {
                                let skip_manual = ignore_manual_hidden
                                    && (ws.is_row_manually_hidden(coord.row).unwrap_or(false)
                                        || ws.is_row_outline_hidden(coord.row).unwrap_or(false));
                                let skip_filter = ignore_filter_hidden
                                    && ws.is_row_filter_hidden(coord.row).unwrap_or(false);
                                if skip_manual || skip_filter {
                                    return ControlFlow::Continue(());
                                }
                                if ignore_nested && cell_is_nested_subtotal(ctx, s_idx, coord) {
                                    return ControlFlow::Continue(());
                                }
                                let v = ctx.wb.resolve_value(&rec.value);
                                if let CellValue::Error(e) = v {
                                    match err_mode {
                                        SubtotalErrorMode::Propagate => {
                                            return ControlFlow::Break(e);
                                        }
                                        SubtotalErrorMode::Skip => {
                                            return ControlFlow::Continue(());
                                        }
                                        SubtotalErrorMode::Keep => {
                                            items.push(CellValue::Error(e));
                                            return ControlFlow::Continue(());
                                        }
                                    }
                                }
                                items.push(v);
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return Err(e);
                        }
                    }
                }
            }
            EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
                return Err(ExcelError::Value);
            }
        }
    }
    Ok(items)
}

fn excel_sum_slice_kb78113(nums: &[f64]) -> Result<f64, ExcelError> {
    let mut sum = 0.0_f64;
    let mut prev_acc_exp: Option<i32> = None;
    for &n in nums {
        let pre_exp = ((sum.to_bits() >> 52) & 0x7ff) as i32;
        prev_acc_exp = Some(pre_exp);
        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
    }
    super::excel_formula_xll_calc::excel_sum_finalize(sum, prev_acc_exp, nums.len())
        .map_err(map_calc_err_math)
}

fn eval_agg_code(code: i64, items: &[CellValue], k_opt: Option<f64>) -> Result<f64, ExcelError> {
    let nums: Vec<f64> = items
        .iter()
        .filter_map(|v| match v {
            CellValue::Number(n) => Some(*n),
            _ => None,
        })
        .collect();

    match code {
        1 => {
            if nums.is_empty() {
                Err(ExcelError::Div0)
            } else {
                let s = excel_sum_slice_kb78113(&nums)?;
                super::excel_formula_xll_calc::excel_div_f64(s, nums.len() as f64)
                    .map_err(map_calc_err_math)
            }
        }
        2 => Ok(nums.len() as f64),
        3 => Ok(items
            .iter()
            .filter(|v| !matches!(v, CellValue::Empty))
            .count() as f64),
        4 => Ok(nums.iter().copied().reduce(f64::max).unwrap_or(0.0)),
        5 => Ok(nums.iter().copied().reduce(f64::min).unwrap_or(0.0)),
        6 => {
            if nums.is_empty() {
                Ok(0.0)
            } else {
                let mut prod = 1.0_f64;
                for &n in &nums {
                    prod = super::excel_formula_xll_calc::excel_mul_f64(prod, n)
                        .map_err(map_calc_err_math)?;
                }
                Ok(normalize_zero(prod))
            }
        }
        7 => sample_stdev_var(&nums, true, true),
        8 => sample_stdev_var(&nums, false, true),
        9 => excel_sum_slice_kb78113(&nums),
        10 => sample_stdev_var(&nums, true, false),
        11 => sample_stdev_var(&nums, false, false),
        12 => sample_median(&nums),
        13 => sample_modes(&nums).and_then(|m| m.into_iter().next().ok_or(ExcelError::Na)),
        14 => {
            let k_f = k_opt.ok_or(ExcelError::Value)?;
            if !k_f.is_finite() || k_f < 1.0 || k_f > (nums.len() as f64) {
                return Err(ExcelError::Num);
            }
            let k = k_f.ceil() as usize;
            let mut sorted = nums;
            sorted.sort_by(|a, b| b.total_cmp(a));
            Ok(sorted[k - 1])
        }
        15 => {
            let k_f = k_opt.ok_or(ExcelError::Value)?;
            if !k_f.is_finite() || k_f < 1.0 || k_f > (nums.len() as f64) {
                return Err(ExcelError::Num);
            }
            let k = k_f.trunc() as usize;
            let mut sorted = nums;
            sorted.sort_by(f64::total_cmp);
            Ok(sorted[k - 1])
        }
        16 => percentile_inc(&nums, k_opt.ok_or(ExcelError::Value)?),
        17 => {
            let q_raw = k_opt.ok_or(ExcelError::Value)?;
            if !q_raw.is_finite() || q_raw < 0.0 || q_raw >= 5.0 {
                return Err(ExcelError::Num);
            }
            percentile_inc(&nums, q_raw.trunc() / 4.0)
        }
        18 => percentile_exc(&nums, k_opt.ok_or(ExcelError::Value)?),
        19 => {
            let q_raw = k_opt.ok_or(ExcelError::Value)?;
            if !q_raw.is_finite() || q_raw < 1.0 || q_raw >= 4.0 {
                return Err(ExcelError::Num);
            }
            percentile_exc(&nums, q_raw.trunc() / 4.0)
        }
        _ => Err(ExcelError::Value),
    }
}

fn fn_subtotal(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let fnum =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(n) => n,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
    let (code, ignore_manual_hidden) = if (1..=11).contains(&fnum) {
        (fnum, false)
    } else if (101..=111).contains(&fnum) {
        (fnum - 100, true)
    } else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let err_mode = match code {
        2 => SubtotalErrorMode::Skip,
        3 => SubtotalErrorMode::Keep,
        _ => SubtotalErrorMode::Propagate,
    };
    let items = match collect_subtotal_items(
        &args[1..],
        ctx,
        SubtotalCollectOpts {
            ignore_manual_hidden,
            ignore_filter_hidden: true,
            err_mode,
            ignore_nested: true,
            require_ref: true,
            missing_policy: MissingSheetSubtotalPolicy::FollowErr,
        },
    ) {
        Ok(v) => v,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    match eval_agg_code(code, &items, None) {
        Ok(v) => EvalValue::Scalar(finite_number_cell(v)),
        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
    }
}

fn fn_aggregate(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let fnum =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    if !(1..=19).contains(&fnum) {
        return CellValue::Error(ExcelError::Value);
    }
    let opts = if let Some(expr) = args[1].as_ref() {
        let raw_opt = match coerce_to_number_in_epoch(
            &super::eval::eval_to_scalar(expr, ctx),
            ctx.date_1904(),
        ) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
        if !raw_opt.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        if raw_opt < 0.0 {
            return CellValue::Error(ExcelError::Value);
        }
        match f64_to_i64_finite(raw_opt) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        0
    };
    if !(0..=7).contains(&opts) {
        return CellValue::Error(ExcelError::Value);
    }
    let ignore_nested = opts <= 3;
    let ignore_hidden = matches!(opts, 1 | 3 | 5 | 7);
    let ignore_errors = matches!(opts, 2 | 3 | 6 | 7);

    let (data_args, k_opt) = if fnum >= 14 {
        if args.len() != 4 || args[2].is_none() {
            return CellValue::Error(ExcelError::Value);
        }
        // P50-T07, P51-T08 & P57-T04B: When `AGGREGATE` is lifted across `function_num` starting
        // with `1..=13` (e.g. `AGGREGATE({9,14},4,B2:B7,C2:C3)`), `args[3]` stays `EvalValue::Ref`
        // for `1..=13` slots and supplies its top-left cell value as `k` for `14..=19` slots;
        // 3D/multi-area/unresolved single-sheet `k` refs yield `#VALUE!` while truly deleted refs
        // (`missing_sheet_key.is_none()`) yield `#REF!`.
        let k_val = match args[3].as_ref() {
            Some(expr) => match eval_expr(expr, ctx) {
                EvalValue::Ref(r) => {
                    if r.areas.is_empty()
                        || r.areas
                            .iter()
                            .any(|a| a.sheet_indices.is_empty() && a.missing_sheet_key.is_none())
                    {
                        CellValue::Error(ExcelError::Ref)
                    } else if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                        CellValue::Error(ExcelError::Value)
                    } else {
                        let a = &r.areas[0];
                        // P58-T04A: Worksheet `Ref` cell errors supplied as `AGGREGATE(14..19)`
                        // scalar `k` collapse to `#VALUE!`, while direct scalar errors still
                        // propagate via the `other` arm.
                        match ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col) {
                            CellValue::Error(_) => CellValue::Error(ExcelError::Value),
                            other => other,
                        }
                    }
                }
                other => super::eval::eval_value_to_scalar(other, ctx),
            },
            None => CellValue::Empty,
        };
        let k = match coerce_to_number_in_epoch(&k_val, ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
        (&args[2..3], Some(k))
    } else {
        if args[2..].iter().any(Option::is_none) {
            return CellValue::Error(ExcelError::Value);
        }
        (&args[2..], None)
    };

    let err_mode = if ignore_errors || fnum == 2 {
        SubtotalErrorMode::Skip
    } else if fnum == 3 {
        SubtotalErrorMode::Keep
    } else {
        SubtotalErrorMode::Propagate
    };
    let missing_policy = if fnum >= 12 {
        MissingSheetSubtotalPolicy::MaterializeAndFollowErr
    } else {
        MissingSheetSubtotalPolicy::AggregateRef(fnum)
    };
    let items = match collect_subtotal_items(
        data_args,
        ctx,
        SubtotalCollectOpts {
            ignore_manual_hidden: ignore_hidden,
            ignore_filter_hidden: ignore_hidden,
            err_mode,
            ignore_nested,
            require_ref: fnum <= 13,
            missing_policy,
        },
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match eval_agg_code(fnum, &items, k_opt) {
        Ok(v) => finite_number_cell(v),
        Err(e) => CellValue::Error(e),
    }
}

// ============================================================================
// Matrix Operations: MUNIT, MMULT, MDETERM, MINVERSE
// ============================================================================

fn parse_numeric_matrix(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<f64>>, ExcelError> {
    let expr = arg.ok_or(ExcelError::Value)?;
    let grid = eval_to_array_grid(eval_expr(expr, ctx), ctx)?;
    if grid.is_empty() || grid[0].is_empty() {
        return Err(ExcelError::Value);
    }
    let cols = grid[0].len();
    let mut mat = Vec::with_capacity(grid.len());
    for row in grid {
        if row.len() != cols {
            return Err(ExcelError::Value);
        }
        let mut out_row = Vec::with_capacity(cols);
        for cell in row {
            match cell {
                CellValue::Number(n) if n.is_finite() => out_row.push(n),
                CellValue::Error(e) => return Err(e),
                _ => return Err(ExcelError::Value),
            }
        }
        mat.push(out_row);
    }
    Ok(mat)
}

fn fn_munit(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let dim =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904())
            .and_then(f64_to_i64_finite)
        {
            Ok(d) => d,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
    if dim <= 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let n = dim as usize;
    if (n as u64).saturating_mul(n as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut rows = Vec::with_capacity(n);
    for r in 0..n {
        let mut row = vec![CellValue::Number(0.0); n];
        row[r] = CellValue::Number(1.0);
        rows.push(row);
    }
    EvalValue::Array(rows)
}

fn fn_mmult(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let a = match parse_numeric_matrix(args[0].as_ref(), ctx) {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let b = match parse_numeric_matrix(args[1].as_ref(), ctx) {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let rows_a = a.len();
    let cols_a = a[0].len();
    let rows_b = b.len();
    let cols_b = b[0].len();
    if cols_a != rows_b {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if (rows_a as u64).saturating_mul(cols_b as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let mut out = Vec::with_capacity(rows_a);
    for row_a in &a {
        let mut row_out = vec![0.0f64; cols_b];
        for (&va, row_b) in row_a.iter().zip(&b) {
            for (acc, &vb) in row_out.iter_mut().zip(row_b) {
                *acc += super::excel_formula_xll_calc::excel_mul_subflush(va, vb);
            }
        }
        let mut cell_row = Vec::with_capacity(cols_b);
        for acc in row_out {
            if !acc.is_finite() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
            }
            cell_row.push(CellValue::Number(normalize_zero(acc)));
        }
        out.push(cell_row);
    }
    EvalValue::Array(out)
}

const MAX_MATRIX_DIM: usize = 256;

fn fn_mdeterm(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let mut mat = match parse_numeric_matrix(args[0].as_ref(), ctx) {
        Ok(m) => m,
        Err(e) => return CellValue::Error(e),
    };
    let n = mat.len();
    if mat[0].len() != n {
        return CellValue::Error(ExcelError::Value);
    }
    if n > MAX_MATRIX_DIM {
        return CellValue::Error(ExcelError::Num);
    }
    // P35-T06: 1x1 `MDETERM` preserves subnormal inputs verbatim without multiplication,
    // while `n >= 2` flushes subnormal products/quotients via `excel_mul_subflush`/`excel_div_subflush`.
    if n == 1 {
        return finite_number_cell(mat[0][0]);
    }
    let mut det = 1.0f64;
    for col in 0..n {
        let mut pivot_row = col;
        let mut max_val = mat[col][col].abs();
        for (r, row) in mat.iter().enumerate().skip(col + 1) {
            let v = row[col].abs();
            if v > max_val {
                max_val = v;
                pivot_row = r;
            }
        }
        if max_val == 0.0 {
            return CellValue::Number(0.0);
        }
        if pivot_row != col {
            mat.swap(col, pivot_row);
            det = -det;
        }
        let pivot = mat[col][col];
        det = super::excel_formula_xll_calc::excel_mul_subflush(det, pivot);
        // P36-T05: Once `det` overflows to `+-Inf`, return `#NUM!` immediately before later
        // columns can short-circuit on a zero pivot (`diag(1e200, 1e200, 0) -> #NUM!`).
        if !det.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        if det == 0.0 {
            return CellValue::Number(0.0);
        }
        for r in (col + 1)..n {
            if mat[r][col] == 0.0 {
                continue;
            }
            let factor = match super::excel_formula_xll_calc::excel_div_subflush(mat[r][col], pivot)
            {
                Ok(v) => v,
                Err(_) => return CellValue::Error(ExcelError::Num),
            };
            if factor != 0.0 {
                let (top, bot) = mat.split_at_mut(r);
                for (dst, &src) in bot[0][col..n].iter_mut().zip(&top[col][col..n]) {
                    *dst -= super::excel_formula_xll_calc::excel_mul_subflush(factor, src);
                }
            }
        }
    }
    if det.is_finite() {
        CellValue::Number(normalize_zero(det))
    } else {
        CellValue::Error(ExcelError::Num)
    }
}

fn fn_minverse(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let a = match parse_numeric_matrix(args[0].as_ref(), ctx) {
        Ok(m) => m,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let n = a.len();
    if a[0].len() != n {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if n > MAX_MATRIX_DIM {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    if a.iter().flat_map(|row| row.iter()).all(|&v| v == 0.0)
        || a.iter().flat_map(|row| row.iter()).any(|v| !v.is_finite())
    {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    let mut aug = vec![vec![0.0f64; 2 * n]; n];
    for r in 0..n {
        for c in 0..n {
            aug[r][c] = a[r][c];
        }
        aug[r][n + r] = 1.0;
    }

    // Exact Gaussian elimination without pivot normalization + back-substitution
    // matching EXCEL.EXE Minverse_Elim (0x01450608, ev_46da935097ffd) & Minverse_BackSub
    // (0x01450464, ev_e60fa4baf6372) using x87 PC=3 (`CW=0x137F`) double-rounding via
    // `0x005bad46`/`0x005bf80b`/`0x005bf934` (P36-T06: 0 ULP across all 16 cells of 4x4 Hilbert `MINVERSE`).
    for col in 0..n {
        let mut pivot_row = col;
        let mut max_val = aug[col][col].abs();
        for (r, row) in aug.iter().enumerate().skip(col + 1) {
            let v = row[col].abs();
            if v > max_val {
                max_val = v;
                pivot_row = r;
            }
        }
        if max_val == 0.0 || max_val < f64::MIN_POSITIVE {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
        }
        if pivot_row != col {
            aug.swap(col, pivot_row);
        }
        let pivot = aug[col][col];
        let (head, tail) = aug.split_at_mut(col + 1);
        let pivot_row_tail = &head[col][(col + 1)..];
        for row in tail {
            if row[col] != 0.0 {
                let factor =
                    match super::excel_formula_xll_calc::excel_f80_div_subflush(row[col], pivot) {
                        Ok(v) => v,
                        Err(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Num)),
                    };
                row[col] = 0.0;
                for (dst, &pv) in row[(col + 1)..].iter_mut().zip(pivot_row_tail) {
                    let prod = super::excel_formula_xll_calc::excel_f80_mul_subflush(pv, factor);
                    let neg_prod = if ((prod.to_bits() >> 32) as u32 & 0xffff_0000) == 0 {
                        prod
                    } else {
                        -prod
                    };
                    *dst = super::excel_formula_xll_calc::excel_f80_add_f64(neg_prod, *dst);
                }
            }
        }
    }
    for rhs in n..(2 * n) {
        let last_diag = aug[n - 1][n - 1];
        if last_diag == 0.0 || last_diag.abs() < f64::MIN_POSITIVE {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
        }
        aug[n - 1][rhs] =
            match super::excel_formula_xll_calc::excel_f80_div_subflush(aug[n - 1][rhs], last_diag)
            {
                Ok(v) => v,
                Err(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Num)),
            };
        for r in (0..(n - 1)).rev() {
            let mut acc = aug[r][rhs];
            for (&a_rk, row_k) in aug[r][(r + 1)..n].iter().zip(&aug[(r + 1)..n]) {
                let prod = super::excel_formula_xll_calc::excel_f80_mul_subflush(a_rk, row_k[rhs]);
                let neg_prod = if ((prod.to_bits() >> 32) as u32 & 0xffff_0000) == 0 {
                    prod
                } else {
                    -prod
                };
                acc = super::excel_formula_xll_calc::excel_f80_add_f64(neg_prod, acc);
            }
            aug[r][rhs] =
                match super::excel_formula_xll_calc::excel_f80_div_subflush(acc, aug[r][r]) {
                    Ok(v) => v,
                    Err(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Num)),
                };
        }
    }

    let mut out = Vec::with_capacity(n);
    for row in aug {
        let mut out_row = Vec::with_capacity(n);
        for v in &row[n..] {
            if !v.is_finite() {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
            }
            out_row.push(CellValue::Number(normalize_zero(*v)));
        }
        out.push(out_row);
    }
    EvalValue::Array(out)
}
