use std::cmp::Ordering;
use std::ops::ControlFlow;

use crate::format::{
    format_text_function_value, max_serial_for_epoch, now_serial, serial_to_date, serial_to_hms,
    today_serial, weekday_sun0,
};
use crate::grid::{CellValue, ExcelError};
use crate::{MAX_COLS, MAX_ROWS};

use super::ast::Expr;
use super::eval::{
    broadcast_grid_cell, coerce_to_bool, coerce_to_number_in_epoch, coerce_to_text, eval_expr,
    eval_to_scalar, eval_value_to_scalar, excel_compare, materialize_sheet_area, EvalContext,
    EvalValue, RefValue, SheetArea, MAX_ARRAY_CELLS,
};

/// Returns `true` if `name` (uppercase normalized) is a built-in worksheet function.
pub fn is_builtin_function(name: &str) -> bool {
    matches!(
        name,
        "SUM"
            | "SUMIF"
            | "SUMIFS"
            | "AVERAGE"
            | "AVERAGEA"
            | "AVERAGEIF"
            | "COUNT"
            | "COUNTA"
            | "COUNTBLANK"
            | "COUNTIF"
            | "COUNTIFS"
            | "MIN"
            | "MINA"
            | "MAX"
            | "MAXA"
            | "ROUND"
            | "ROUNDUP"
            | "ROUNDDOWN"
            | "INT"
            | "TRUNC"
            | "MOD"
            | "ABS"
            | "SQRT"
            | "POWER"
            | "EXP"
            | "LN"
            | "LOG"
            | "LOG10"
            | "SIGN"
            | "PI"
            | "IF"
            | "IFS"
            | "IFERROR"
            | "IFNA"
            | "SWITCH"
            | "AND"
            | "OR"
            | "NOT"
            | "XOR"
            | "TRUE"
            | "FALSE"
            | "VLOOKUP"
            | "HLOOKUP"
            | "INDEX"
            | "MATCH"
            | "CHOOSE"
            | "ROW"
            | "COLUMN"
            | "ROWS"
            | "COLUMNS"
            | "LEFT"
            | "RIGHT"
            | "MID"
            | "LEN"
            | "TRIM"
            | "CLEAN"
            | "UPPER"
            | "LOWER"
            | "PROPER"
            | "CONCAT"
            | "CONCATENATE"
            | "TEXT"
            | "VALUE"
            | "FIND"
            | "SEARCH"
            | "SUBSTITUTE"
            | "EXACT"
            | "TODAY"
            | "NOW"
            | "DATE"
            | "DATEDIF"
            | "DATEVALUE"
            | "TIME"
            | "TIMEVALUE"
            | "YEAR"
            | "MONTH"
            | "DAY"
            | "HOUR"
            | "MINUTE"
            | "SECOND"
            | "WEEKDAY"
            | "EDATE"
            | "EOMONTH"
            | "ISBLANK"
            | "ISNUMBER"
            | "ISTEXT"
            | "ISLOGICAL"
            | "ISERROR"
            | "ISNA"
            | "ISREF"
            | "SINGLE"
            // Dynamic Array & Combinators
            | "ANCHORARRAY"
            | "SEQUENCE"
            | "RANDARRAY"
            | "RANDBETWEEN"
            | "FILTER"
            | "SORT"
            | "SORTBY"
            | "UNIQUE"
            | "TRANSPOSE"
            | "CHOOSECOLS"
            | "CHOOSEROWS"
            | "TAKE"
            | "DROP"
            | "TOCOL"
            | "TOROW"
            | "WRAPROWS"
            | "WRAPCOLS"
            | "VSTACK"
            | "HSTACK"
            | "EXPAND"
            // Functional & Scope
            | "LET"
            | "LAMBDA"
            | "ISOMITTED"
            | "MAP"
            | "REDUCE"
            | "SCAN"
            | "BYROW"
            | "BYCOL"
            | "MAKEARRAY"
            // Lookup & Reference (modern + dynamic)
            | "XLOOKUP"
            | "XMATCH"
            | "LOOKUP"
            | "INDIRECT"
            | "OFFSET"
            | "ADDRESS"
            // Full Text Parity
            | "TEXTSPLIT"
            | "TEXTBEFORE"
            | "TEXTAFTER"
            | "TEXTJOIN"
            | "ARRAYTOTEXT"
            | "VALUETOTEXT"
            | "NUMBERVALUE"
            | "CHAR"
            | "CODE"
            | "UNICHAR"
            | "UNICODE"
            | "REPT"
            | "REPLACE"
            | "REPLACEB"
            | "FINDB"
            | "SEARCHB"
            | "LEFTB"
            | "RIGHTB"
            | "MIDB"
            | "LENB"
            | "DOLLAR"
            | "USDOLLAR"
            | "FIXED"
            | "T"
            | "ASC"
            | "DBCS"
            | "PHONETIC"
            | "BAHTTEXT"
            | "THAIDAYOFWEEK"
            | "THAIDIGIT"
            | "THAIMONTHOFYEAR"
            | "THAINUMSOUND"
            | "THAINUMSTRING"
            | "THAISTRINGLENGTH"
            | "THAIYEAR"
            | "GETPIVOTDATA"
            | "HYPERLINK"
            // Phase 12B Modern M365 & Reference Functions
            | "AREAS"
            | "REGEXTEST"
            | "REGEXEXTRACT"
            | "REGEXREPLACE"
            | "PERCENTOF"
            | "TRIMRANGE"
            | "GROUPBY"
            | "PIVOTBY"
    ) || super::functions_db_info::is_db_info_function(name)
        || super::functions_math::is_math_function(name)
        || super::functions_stats::is_stats_function(name)
        || super::functions_fin_eng::is_fin_eng_function(name)
}

#[derive(Clone, Copy)]
enum LiftMode {
    None,
    AllArgs,
    Indices(&'static [usize]),
    Step { start: usize, step: usize },
}

fn scalar_lift_mode(name: &str) -> LiftMode {
    match name {
        // Lookup functions with scalar needle/parameter positions and fixed table/array positions
        "VLOOKUP" | "HLOOKUP" => LiftMode::Indices(&[0, 2, 3]),
        "MATCH" => LiftMode::Indices(&[0, 2]),
        "XMATCH" => LiftMode::Indices(&[0, 2, 3]),
        "XLOOKUP" => LiftMode::Indices(&[0, 4, 5]),
        "LOOKUP" => LiftMode::Indices(&[0]),

        // Criteria, order-statistic, rank, linear forecast, database, ETS, and workday/networkdays functions
        "SUBTOTAL" => LiftMode::Indices(&[0]),
        // P48-T11 (`EXCEL.EXE 20468` `0x005e667d`,
        // `ev_a046c877169475be170282c3f4684db2d4ae8f99c5a1a1778495070fc62c9f4e`):
        // `AGGREGATE` arg 3 is scalar `k` ONLY for 4-arg `function_num` in `14..=19`; for `1..=13`,
        // `args[2..]` are vararg range references (`ref1, ref2, ...`).
        "AGGREGATE" => LiftMode::Indices(&[0, 1]),
        "TRIMMEAN" => LiftMode::Indices(&[1]),
        "PROB" => LiftMode::Indices(&[2, 3]),
        "NPV" | "XNPV" => LiftMode::Indices(&[0]),
        "IRR" => LiftMode::Indices(&[1]),
        "XIRR" => LiftMode::Indices(&[2]),
        "MIRR" => LiftMode::Indices(&[1, 2]),
        "SERIESSUM" => LiftMode::Indices(&[0, 1, 2]),
        "FVSCHEDULE" => LiftMode::Indices(&[0]),
        "Z.TEST" | "ZTEST" => LiftMode::Indices(&[1, 2]),
        "CELL" => LiftMode::Indices(&[0]),
        // P49-T10, P50-T08 & P51-T09 (`EXCEL.EXE 20468` `0x02cd1eac`,
        // `ev_187c047a8b01193395dce2ff63764f6340c387fd9c0e742a41ca73fd14bc8a6d`):
        // `rgfn` has `0x0a` (Ref+Val) on BOTH `arg0` (`data_field`) and `arg1` (`pivot_table`),
        // and `0x02` (Val) on `arg2+` (`field_i`, `item_i`). Thus `arg2+` lift both Refs and
        // Arrays, `arg0` lifts only `Array`/`RefArray` (NEVER multi-cell `Ref`), and `arg1`
        // stays on the strict-Ref lift path (`ref_array_lift_positions`).
        "GETPIVOTDATA" => LiftMode::Step { start: 2, step: 1 },
        "DSUM" | "DAVERAGE" | "DCOUNT" | "DCOUNTA" | "DGET" | "DMAX" | "DMIN" | "DPRODUCT"
        | "DSTDEV" | "DSTDEVP" | "DVAR" | "DVARP" => LiftMode::Indices(&[1]),
        "FORECAST.ETS" => LiftMode::Indices(&[0, 3, 4, 5]),
        "FORECAST.ETS.CONFINT" => LiftMode::Indices(&[0, 3, 4, 5, 6]),
        "FORECAST.ETS.SEASONALITY" => LiftMode::Indices(&[2, 3]),
        "FORECAST.ETS.STAT" => LiftMode::Indices(&[2, 3, 4, 5]),
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => LiftMode::Indices(&[1]),
        "COUNTIFS" => LiftMode::Step { start: 1, step: 2 },
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => LiftMode::Step { start: 2, step: 2 },
        "SMALL" | "LARGE" | "PERCENTILE" | "PERCENTILE.INC" | "PERCENTILE.EXC" | "QUARTILE"
        | "QUARTILE.INC" | "QUARTILE.EXC" => LiftMode::Indices(&[1]),
        "RANK" | "RANK.EQ" | "RANK.AVG" => LiftMode::Indices(&[0, 2]),
        "PERCENTRANK" | "PERCENTRANK.INC" | "PERCENTRANK.EXC" => LiftMode::Indices(&[1, 2]),
        "FORECAST" | "FORECAST.LINEAR" => LiftMode::Indices(&[0]),
        "WORKDAY" | "NETWORKDAYS" => LiftMode::Indices(&[0, 1]),
        "WORKDAY.INTL" | "NETWORKDAYS.INTL" => LiftMode::Indices(&[0, 1, 2]),

        // Pure scalar functions (lifted elementwise across all argument positions)
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "INT" | "TRUNC" | "MOD" | "ABS" | "SQRT" | "POWER"
        | "EXP" | "LN" | "LOG" | "LOG10" | "SIGN" | "NOT" | "CONCATENATE" | "LEFT" | "RIGHT"
        | "MID" | "LEN" | "TRIM" | "CLEAN" | "UPPER" | "LOWER" | "PROPER" | "TEXT" | "VALUE"
        | "FIND" | "SEARCH" | "SUBSTITUTE" | "EXACT" | "DATE" | "DATEDIF" | "DATEVALUE"
        | "TIME" | "TIMEVALUE" | "YEAR" | "MONTH" | "DAY" | "HOUR" | "MINUTE" | "SECOND"
        | "WEEKDAY" | "EDATE" | "EOMONTH" | "ISBLANK" | "ISNUMBER" | "ISTEXT" | "ISLOGICAL"
        | "ISERROR" | "ISNA" | "ISERR" | "ISNONTEXT" | "ISEVEN" | "ISODD" | "ERROR.TYPE"
        | "NUMBERVALUE" | "CHAR" | "CODE" | "UNICHAR" | "UNICODE" | "REPT" | "REPLACE"
        | "REPLACEB" | "FINDB" | "SEARCHB" | "LEFTB" | "RIGHTB" | "MIDB" | "LENB" | "DOLLAR"
        | "USDOLLAR" | "FIXED" | "ASC" | "DBCS" | "BAHTTEXT" | "ENCODEURL" | "ADDRESS"
        | "VALUETOTEXT" | "DAYS" | "DAYS360" | "WEEKNUM" | "ISOWEEKNUM" | "YEARFRAC" | "SIN"
        | "COS" | "TAN" | "ASIN" | "ACOS" | "ATAN" | "ATAN2" | "SINH" | "COSH" | "TANH"
        | "ASINH" | "ACOSH" | "ATANH" | "COT" | "COTH" | "ACOT" | "ACOTH" | "CSC" | "CSCH"
        | "SEC" | "SECH" | "CEILING" | "CEILING.MATH" | "CEILING.PRECISE" | "ISO.CEILING"
        | "FLOOR" | "FLOOR.MATH" | "FLOOR.PRECISE" | "MROUND" | "EVEN" | "ODD" | "FACT"
        | "FACTDOUBLE" | "COMBIN" | "COMBINA" | "PERMUT" | "PERMUTATIONA" | "QUOTIENT"
        | "RADIANS" | "DEGREES" | "SQRTPI" | "BASE" | "DECIMAL" | "ARABIC" | "ROMAN"
        | "ROUNDBAHTDOWN" | "ROUNDBAHTUP" | "BETA.DIST" | "BETA.INV" | "BETADIST" | "BETAINV"
        | "BINOM.DIST" | "BINOM.DIST.RANGE" | "BINOM.INV" | "BINOMDIST" | "CRITBINOM"
        | "CHIDIST" | "CHIINV" | "CHISQ.DIST" | "CHISQ.DIST.RT" | "CHISQ.INV" | "CHISQ.INV.RT"
        | "CONFIDENCE" | "CONFIDENCE.NORM" | "CONFIDENCE.T" | "EXPON.DIST" | "EXPONDIST"
        | "F.DIST" | "F.DIST.RT" | "F.INV" | "F.INV.RT" | "FDIST" | "FINV" | "FISHER"
        | "FISHERINV" | "GAMMA" | "GAMMA.DIST" | "GAMMA.INV" | "GAMMADIST" | "GAMMAINV"
        | "GAMMALN" | "GAMMALN.PRECISE" | "GAUSS" | "PHI" | "HYPGEOM.DIST" | "HYPGEOMDIST"
        | "LOGINV" | "LOGNORM.DIST" | "LOGNORM.INV" | "LOGNORMDIST" | "NEGBINOM.DIST"
        | "NEGBINOMDIST" | "NORM.DIST" | "NORM.INV" | "NORM.S.DIST" | "NORM.S.INV" | "NORMDIST"
        | "NORMINV" | "NORMSDIST" | "NORMSINV" | "POISSON" | "POISSON.DIST" | "STANDARDIZE"
        | "T.DIST" | "T.DIST.2T" | "T.DIST.RT" | "T.INV" | "T.INV.2T" | "TDIST" | "TINV"
        | "WEIBULL" | "WEIBULL.DIST" | "PV" | "FV" | "PMT" | "IPMT" | "PPMT" | "NPER" | "RATE"
        | "CUMIPMT" | "CUMPRINC" | "ISPMT" | "SLN" | "SYD" | "DB" | "DDB" | "VDB" | "EFFECT"
        | "NOMINAL" | "PDURATION" | "RRI" | "DOLLARDE" | "DOLLARFR" | "DISC" | "INTRATE"
        | "RECEIVED" | "PRICE" | "PRICEDISC" | "PRICEMAT" | "YIELD" | "YIELDDISC" | "YIELDMAT"
        | "ACCRINT" | "ACCRINTM" | "COUPDAYBS" | "COUPDAYS" | "COUPDAYSNC" | "COUPNCD"
        | "COUPNUM" | "COUPPCD" | "DURATION" | "MDURATION" | "TBILLEQ" | "TBILLPRICE"
        | "TBILLYIELD" | "AMORLINC" | "AMORDEGRC" | "ODDFPRICE" | "ODDFYIELD" | "ODDLPRICE"
        | "ODDLYIELD" | "BESSELI" | "BESSELJ" | "BESSELK" | "BESSELY" | "BIN2DEC" | "BIN2HEX"
        | "BIN2OCT" | "OCT2BIN" | "OCT2DEC" | "OCT2HEX" | "DEC2BIN" | "DEC2HEX" | "DEC2OCT"
        | "HEX2BIN" | "HEX2DEC" | "HEX2OCT" | "BITAND" | "BITOR" | "BITXOR" | "BITLSHIFT"
        | "BITRSHIFT" | "COMPLEX" | "CONVERT" | "DELTA" | "ERF" | "ERF.PRECISE" | "ERFC"
        | "ERFC.PRECISE" | "GESTEP" | "IMABS" | "IMAGINARY" | "IMARGUMENT" | "IMCONJUGATE"
        | "IMCOS" | "IMCOSH" | "IMCOT" | "IMCSC" | "IMCSCH" | "IMDIV" | "IMEXP" | "IMLN"
        | "IMLOG10" | "IMLOG2" | "IMPOWER" | "IMREAL" | "IMSEC" | "IMSECH" | "IMSIN" | "IMSINH"
        | "IMSQRT" | "IMSUB" | "IMTAN" | "INFO" | "MUNIT" | "FILTERXML" | "RANDBETWEEN" => {
            LiftMode::AllArgs
        }
        _ => LiftMode::None,
    }
}

#[inline]
fn is_db_func(name: &str) -> bool {
    matches!(
        name,
        "DSUM"
            | "DAVERAGE"
            | "DCOUNT"
            | "DCOUNTA"
            | "DGET"
            | "DMAX"
            | "DMIN"
            | "DPRODUCT"
            | "DSTDEV"
            | "DSTDEVP"
            | "DVAR"
            | "DVARP"
    )
}

/// Argument positions where Excel 16 lifts elementwise over `EvalValue::RefArray`
/// (e.g. `OFFSET`/`INDIRECT` returning an array of references).
fn ref_array_lift_positions(name: &str, argc: usize) -> Vec<usize> {
    if is_db_func(name) {
        return [0usize, 2usize].into_iter().filter(|&i| i < argc).collect();
    }
    match name {
        "SUBTOTAL" => (1..argc).collect(),
        "COUNTBLANK" | "AREAS" | "ROW" | "COLUMN" | "COUNTIF" | "ISFORMULA" | "FORMULATEXT"
        | "PHONETIC" => (0..argc.min(1)).collect(),
        "CELL" | "GETPIVOTDATA" | "RANK" | "RANK.EQ" | "RANK.AVG" => {
            [1usize].into_iter().filter(|&i| i < argc).collect()
        }
        "SUMIF" | "AVERAGEIF" => [0usize, 2usize].into_iter().filter(|&i| i < argc).collect(),
        "COUNTIFS" => (0..argc).step_by(2).collect(),
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => std::iter::once(0usize)
            .chain((1..argc).step_by(2))
            .filter(|&i| i < argc)
            .collect(),
        _ => Vec::new(),
    }
}

/// Legacy Analysis ToolPak (ATP) functions migrated from `ANALYS32.XLL` reject multi-cell `Ref`
/// operands with `#VALUE!` (instead of lifting them), while still lifting `EvalValue::Array`
/// operands (`{...}` or `+A1:A2`).
#[inline]
fn is_atp_no_ref_lift(name: &str) -> bool {
    matches!(
        name,
        "EDATE"
            | "EOMONTH"
            | "WORKDAY"
            | "WORKDAY.INTL"
            | "NETWORKDAYS"
            | "NETWORKDAYS.INTL"
            | "YEARFRAC"
            | "WEEKNUM"
            | "ISEVEN"
            | "ISODD"
            | "FACTDOUBLE"
            | "MROUND"
            | "QUOTIENT"
            | "RANDBETWEEN"
            | "SQRTPI"
            | "SERIESSUM"
            | "FVSCHEDULE"
            | "XNPV"
            | "XIRR"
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
            | "DISC"
            | "DOLLARDE"
            | "DOLLARFR"
            | "DURATION"
            | "EFFECT"
            | "INTRATE"
            | "MDURATION"
            | "NOMINAL"
            | "ODDFPRICE"
            | "ODDFYIELD"
            | "ODDLPRICE"
            | "ODDLYIELD"
            | "PRICE"
            | "PRICEDISC"
            | "PRICEMAT"
            | "RECEIVED"
            | "TBILLEQ"
            | "TBILLPRICE"
            | "TBILLYIELD"
            | "YIELD"
            | "YIELDDISC"
            | "YIELDMAT"
            | "BESSELI"
            | "BESSELJ"
            | "BESSELK"
            | "BESSELY"
            | "BIN2DEC"
            | "BIN2HEX"
            | "BIN2OCT"
            | "OCT2BIN"
            | "OCT2DEC"
            | "OCT2HEX"
            | "DEC2BIN"
            | "DEC2HEX"
            | "DEC2OCT"
            | "HEX2BIN"
            | "HEX2DEC"
            | "HEX2OCT"
            | "COMPLEX"
            | "CONVERT"
            | "DELTA"
            | "ERF"
            | "ERF.PRECISE"
            | "ERFC"
            | "ERFC.PRECISE"
            | "GESTEP"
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
            | "IMREAL"
            | "IMSEC"
            | "IMSECH"
            | "IMSIN"
            | "IMSINH"
            | "IMSQRT"
            | "IMSUB"
            | "IMTAN"
    )
}

/// Argument positions parsed through `EXCEL.EXE` `ParseDateArg` (`0x00d1bba8`), which exhibits
/// in-place `xltypeStr -> xltypeNum` coercion during 1904 array broadcast reuse.
#[inline]
fn is_atp_date_arg_pos(name: &str, idx: usize) -> bool {
    match name {
        "EDATE" | "EOMONTH" | "WORKDAY" | "WORKDAY.INTL" | "WEEKNUM" => idx == 0,
        "NETWORKDAYS" | "NETWORKDAYS.INTL" | "YEARFRAC" | "COUPDAYBS" | "COUPDAYS"
        | "COUPDAYSNC" | "COUPNCD" | "COUPNUM" | "COUPPCD" | "PRICE" | "PRICEDISC" | "YIELD"
        | "YIELDDISC" | "DURATION" | "MDURATION" | "DISC" | "INTRATE" | "RECEIVED" | "TBILLEQ"
        | "TBILLPRICE" | "TBILLYIELD" | "ACCRINTM" => idx <= 1,
        "AMORLINC" | "AMORDEGRC" => idx == 1 || idx == 2,
        "ACCRINT" | "PRICEMAT" | "YIELDMAT" | "ODDLPRICE" | "ODDLYIELD" => idx <= 2,
        "ODDFPRICE" | "ODDFYIELD" => idx <= 3,
        _ => false,
    }
}

/// Collapses a single element returned from a lifted dynamic-array call (array-of-arrays
/// implicit intersection -> top-left cell, matching Excel 16 `XLOOKUP` with 2D `return_array`).
fn eval_value_to_lifted_cell(val: EvalValue, ctx: &EvalContext<'_>) -> CellValue {
    match val {
        EvalValue::Missing => CellValue::Empty,
        EvalValue::Scalar(v) => v,
        EvalValue::Array(rows) => rows
            .into_iter()
            .next()
            .and_then(|r| r.into_iter().next())
            .unwrap_or(CellValue::Error(ExcelError::Value)),
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                CellValue::Error(ExcelError::Ref)
            } else if r.areas.len() == 1 {
                let a = &r.areas[0];
                ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col)
            } else {
                CellValue::Error(ExcelError::Value)
            }
        }
        EvalValue::RefArray { .. } | EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
    }
}

/// P38-T01: Excel 16 array-lifting trigger for `IF`/`IFS`/`SWITCH`/`CHOOSE`:
/// ANY evaluated `EvalValue::Array(_)` (including `1x1`, e.g. `{TRUE}`, `SEQUENCE(1,1,1)`) or
/// `RefArray` enters lifted array evaluation (materializing empty branches as `0.0`), whereas a
/// single-cell `Ref` (`A1`) stays scalar and preserves `CellValue::Empty`.
#[inline]
fn eval_value_triggers_branch_lift(val: &EvalValue) -> bool {
    match val {
        EvalValue::Array(_) | EvalValue::RefArray { .. } => true,
        EvalValue::Ref(r) => {
            r.areas.len() == 1
                && r.areas[0].sheet_indices.len() <= 1
                && (r.areas[0].min_row != r.areas[0].max_row
                    || r.areas[0].min_col != r.areas[0].max_col)
        }
        _ => false,
    }
}

fn eval_value_to_lift_grid(
    val: EvalValue,
    ctx: &EvalContext<'_>,
) -> Result<Vec<Vec<CellValue>>, ExcelError> {
    match val {
        EvalValue::Missing => Ok(vec![vec![CellValue::Empty]]),
        EvalValue::Scalar(v) => Ok(vec![vec![v]]),
        EvalValue::Array(rows) => {
            if rows.is_empty() || rows[0].is_empty() {
                Err(ExcelError::Value)
            } else {
                Ok(rows)
            }
        }
        EvalValue::RefArray { rows, cols, items } => {
            if rows == 0 || cols == 0 {
                Err(ExcelError::Value)
            } else {
                Ok(super::eval::ref_array_to_error_grid(rows, cols, &items))
            }
        }
        EvalValue::Ref(r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return Err(ExcelError::Ref);
            }
            if r.areas.len() != 1 {
                return Err(ExcelError::Value);
            }
            let a = &r.areas[0];
            if a.sheet_indices.is_empty() {
                if a.min_row == a.max_row && a.min_col == a.max_col {
                    Ok(vec![vec![CellValue::Error(ExcelError::Ref)]])
                } else {
                    materialize_sheet_area(a, ctx)
                }
            } else if a.min_row == a.max_row && a.min_col == a.max_col {
                Ok(vec![vec![ctx.get_cell_value(
                    a.sheet_indices[0],
                    a.min_row,
                    a.min_col,
                )]])
            } else {
                materialize_sheet_area(a, ctx)
            }
        }
        EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

#[inline]
fn aggregate_first_fnum_uses_scalar_k(ev: &EvalValue, ctx: &EvalContext<'_>) -> bool {
    let check_cell = |cv: &CellValue| -> bool {
        coerce_to_number_in_epoch(cv, ctx.date_1904())
            .is_ok_and(|n| n.is_finite() && (14..=19).contains(&(n.trunc() as i64)))
    };
    match ev {
        EvalValue::Scalar(cv) => check_cell(cv),
        EvalValue::Array(rows) => rows.first().and_then(|r| r.first()).is_some_and(check_cell),
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            let a = &r.areas[0];
            check_cell(&ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col))
        }
        _ => false,
    }
}

fn try_lift_dispatch(
    name: &str,
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Option<EvalValue> {
    if args.is_empty() {
        return None;
    }
    let lift_positions: Vec<usize> = match scalar_lift_mode(name) {
        LiftMode::None => Vec::new(),
        LiftMode::AllArgs => (0..args.len()).filter(|&i| args[i].is_some()).collect(),
        LiftMode::Indices(idxs) => idxs
            .iter()
            .copied()
            .filter(|&i| i < args.len() && args[i].is_some())
            .collect(),
        LiftMode::Step { start, step } => (start..args.len())
            .step_by(step)
            .filter(|&i| i < args.len() && args[i].is_some())
            .collect(),
    };
    let ref_lift_positions: Vec<usize> = ref_array_lift_positions(name, args.len())
        .into_iter()
        .filter(|&i| args[i].is_some())
        .collect();
    if lift_positions.is_empty() && ref_lift_positions.is_empty() && name != "GETPIVOTDATA" {
        return None;
    }

    let reject_multi_ref_all = is_atp_no_ref_lift(name);
    let mut evaled: Vec<(usize, EvalValue)> = Vec::with_capacity(lift_positions.len() + 2);
    let mut ref_evaled: Vec<(usize, EvalValue)> = Vec::with_capacity(ref_lift_positions.len());
    let mut handled_positions: Vec<usize> =
        Vec::with_capacity(lift_positions.len() + ref_lift_positions.len() + 2);
    let mut any_multi = false;
    let mut arg0_is_multi = false;
    for &idx in &lift_positions {
        if let Some(expr) = args[idx].as_ref() {
            let mut v = eval_expr(expr, ctx);
            // P50-T06: `WORKDAY.INTL`/`NETWORKDAYS.INTL` `weekend` (idx == 2) lifts multi-cell
            // references (e.g. `J11:J12`) while `start_date`/`days`/`end_date` (idx 0, 1) keep
            // ATP multi-cell Ref `#VALUE!` rejection.
            let reject_multi_ref = reject_multi_ref_all
                && !(matches!(name, "WORKDAY.INTL" | "NETWORKDAYS.INTL") && idx == 2);
            if reject_multi_ref {
                if let EvalValue::Ref(ref r) = v {
                    // P48-T07 (`EXCEL.EXE 20468` `0x0142ad93`,
                    // `ev_f277aac1693e4841b5455c8eb414e7f289ad0b128901b98e02703c4ba56f15ea`):
                    // ATP functions return `#VALUE!` on 3D references (`sheet_indices.len() > 1`)
                    // as well as multi-area/multi-cell references, and `#REF!` only on deleted sheets.
                    if r.areas.is_empty() || r.areas.iter().any(|a| a.sheet_indices.is_empty()) {
                        v = EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
                    } else if r.areas.len() != 1
                        || r.areas[0].sheet_indices.len() != 1
                        || r.areas[0].min_row != r.areas[0].max_row
                        || r.areas[0].min_col != r.areas[0].max_col
                    {
                        v = EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                }
            }
            // P39-T01 + P40-T01: `EXCEL.EXE` triggers array lifting on ANY `EvalValue::Array`
            // (including 1x1 literals like `{"alpha40"}`, `{-5}`, `{0}`) across all scalar-lifted
            // functions (`XLOOKUP`, `XMATCH`, `MATCH`, `VLOOKUP`, `HLOOKUP`, `ABS`, `SQRT`, `LEN`,
            // `SIN`, ...), returning `EvalValue::Array` (`TYPE=64`, `ISREF=FALSE`).
            // P56-T03 (`EXCEL.EXE 20468` `0x02cd1b60`/`0x02cd1b6c` `arg1 = 0x0b`/`0x8b`):
            // Database `D*` `field` lifts `EvalValue::Array` literals (`{2,3}`), NEVER multi-cell
            // `EvalValue::Ref` (`F2:G2` -> scalar `#VALUE!` inside `fn_db`).
            let triggers_lift = if is_db_func(name) && idx == 1 && matches!(v, EvalValue::Ref(_)) {
                false
            } else {
                eval_value_triggers_branch_lift(&v)
            };
            if triggers_lift {
                any_multi = true;
                if idx == 0 {
                    arg0_is_multi = true;
                }
            }
            evaled.push((idx, v));
            handled_positions.push(idx);
        }
    }
    // P51-T09 (`EXCEL.EXE 20468` `0x02cd1eac`,
    // `ev_187c047a8b01193395dce2ff63764f6340c387fd9c0e742a41ca73fd14bc8a6d`):
    // `GETPIVOTDATA` `arg0` (`data_field`, `rgfn = 0x0a`) lifts `Array` / `RefArray` but does
    // NOT spill a plain multi-cell `Ref` (`=GETPIVOTDATA(D2:D3, A2)` -> scalar `#REF!`).
    if name == "GETPIVOTDATA" {
        if let Some(df_expr) = args[0].as_ref() {
            let v = eval_expr(df_expr, ctx);
            if matches!(v, EvalValue::Array(_)) {
                any_multi = true;
                evaled.push((0, v));
                handled_positions.push(0);
            } else {
                if matches!(v, EvalValue::RefArray { .. }) {
                    any_multi = true;
                }
                ref_evaled.push((0, v));
                handled_positions.push(0);
            }
        }
    }
    // P48-T11, P49-T09, P50-T07 & P51-T08:
    // - Always lift `AGGREGATE` `args[3..]` whenever an argument evaluates to `EvalValue::Array`
    //   (including 5+-arg calls like `AGGREGATE(9,4,B2:B6,{1,2},B10:B11)` -> `[1,2]` `#VALUE!`).
    // - For 4-arg `AGGREGATE`, Excel inspects the FIRST `function_num` (`fnum[0][0]`):
    //   - If `14..=19`, `args[3]` is coerced to scalar `k` (top-left cell whenever ANY earlier
    //     arg triggers lifting — e.g. `arg0` OR `arg1={4,5}` — or implicit intersection when
    //     scalar; 3D/multi-area `k` -> `#VALUE!`, deleted ref -> `#REF!`).
    //   - If `1..=13`, `args[3]` stays as `Ref` in `ref_evaled` so `1..=13` slots sum the `Ref`
    //     while `14..=19` slots in `AGGREGATE({9,14},4,B2:B7,C2:C3)` read its top-left scalar.
    if name == "AGGREGATE" && args.len() >= 4 {
        let first_uses_k = evaled
            .iter()
            .find(|&&(i, _)| i == 0)
            .is_some_and(|(_, ev0)| aggregate_first_fnum_uses_scalar_k(ev0, ctx));
        if args.len() == 4 {
            if let Some(k_expr) = args[3].as_ref() {
                let mut v = eval_expr(k_expr, ctx);
                if matches!(v, EvalValue::Array(_)) {
                    any_multi = true;
                    evaled.push((3, v));
                    handled_positions.push(3);
                } else if first_uses_k {
                    if let EvalValue::Ref(ref r) = v {
                        if r.areas.is_empty()
                            || r.areas.iter().any(|a| {
                                a.sheet_indices.is_empty() && a.missing_sheet_key.is_none()
                            })
                        {
                            v = EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
                        } else if r.areas.len() != 1 || r.areas[0].sheet_indices.len() != 1 {
                            v = EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                        } else {
                            let a = &r.areas[0];
                            // P58-T04A: Worksheet `Ref` cell errors supplied as `AGGREGATE(14..19)`
                            // scalar `k` collapse to `#VALUE!` (whereas direct scalar errors like
                            // `NA()` still propagate unchanged).
                            let raw_k = if any_multi
                                || (a.min_row == a.max_row && a.min_col == a.max_col)
                            {
                                ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col)
                            } else {
                                super::eval::eval_value_to_scalar(v, ctx)
                            };
                            v = EvalValue::Scalar(match raw_k {
                                CellValue::Error(_) => CellValue::Error(ExcelError::Value),
                                other => other,
                            });
                        }
                    }
                    if eval_value_triggers_branch_lift(&v) {
                        any_multi = true;
                    }
                    evaled.push((3, v));
                    handled_positions.push(3);
                } else {
                    if matches!(v, EvalValue::RefArray { .. }) {
                        any_multi = true;
                    }
                    ref_evaled.push((3, v));
                    handled_positions.push(3);
                }
            }
        } else {
            for (k_idx, k_opt) in args.iter().enumerate().skip(3) {
                if let Some(k_expr) = k_opt.as_ref() {
                    let v = eval_expr(k_expr, ctx);
                    if matches!(v, EvalValue::Array(_)) {
                        any_multi = true;
                        evaled.push((k_idx, v));
                        handled_positions.push(k_idx);
                    } else {
                        if matches!(v, EvalValue::RefArray { .. }) {
                            any_multi = true;
                        }
                        ref_evaled.push((k_idx, v));
                        handled_positions.push(k_idx);
                    }
                }
            }
        }
    }
    // Excel 16 `D*` functions (`DSUM`, `DGET`, ...): when arg 2 (`criteria`) is a non-`Ref`
    // `EvalValue::Array` literal (including 1x1 `{"Val"}`, `EXCEL.EXE 20468` `0x02cd1b00`,
    // `ev_77f09215afee76a6153dab4ddc7a82c6afaf01a3b52a7a89c9220d9cb3bfec3f`), Excel lifts over
    // it into a matching-shape `#VALUE!` grid, whereas a `Ref` criteria range is passed unlifted.
    if is_db_func(name) && args.len() == 3 {
        if let Some(crit_expr) = args[2].as_ref() {
            let v = eval_expr(crit_expr, ctx);
            if matches!(v, EvalValue::Array(_)) {
                any_multi = true;
                evaled.push((2, v));
                handled_positions.push(2);
            } else {
                if matches!(v, EvalValue::RefArray { .. }) {
                    any_multi = true;
                }
                ref_evaled.push((2, v));
                handled_positions.push(2);
            }
        }
    }
    for &idx in &ref_lift_positions {
        if handled_positions.contains(&idx) {
            continue;
        }
        if let Some(expr) = args[idx].as_ref() {
            let v = eval_expr(expr, ctx);
            // P41-T07 + P42-T08: `EXCEL.EXE 20468` `0x00b347bc`, `rgfn` `0x02cd1b00` (`0x08` strict-Ref
            // arg spec: `ROW`, `COLUMN`, `AREAS`, `COUNTBLANK`, `PHONETIC`, `FORMULATEXT`, `ISFORMULA`,
            // `CELL`, `D*`, `ev_ba11057ecc447b325c7c2b70c558c4958c36d9c0086de2fe5c8c2e34d6c84343`,
            // `ev_77f09215afee76a6153dab4ddc7a82c6afaf01a3b52a7a89c9220d9cb3bfec3f`) and `0x00b3474c..=0x00b3494b`,
            // `0x014813fc`, `0x01490b26`
            // (`ev_b69cbe74ef08f552b27b6a380a325e3c21debe3480ea8faffc2252eb67068a8d`,
            // `ev_583b7658c091ba93cc83f8ea79f8e39a5cfb6608f3cb6038d93ca946de3abae3`,
            // `ev_188310142fa90e4650788766bd7fed851bf5c4f5c9fe764f8a6b883ee4731e67`):
            // when a strict-`Ref` parameter evaluates to ANY `EvalValue::Array(_)` (including 1x1 from
            // `CHOOSE({1},...)`, `IF({TRUE},...)`, `INDEX(...,{2})`, `{"Val"}`), lift elementwise over
            // the array shape so `TYPE(...) == 64` and element errors (e.g. `#DIV/0!`) propagate via
            // `eval_arg_ref` instead of collapsing to scalar `#VALUE!`.
            let is_strict_ref_array_lift = matches!(
                name,
                "ROW"
                    | "COLUMN"
                    | "AREAS"
                    | "COUNTBLANK"
                    | "PHONETIC"
                    | "FORMULATEXT"
                    | "ISFORMULA"
                    | "CELL"
                    | "GETPIVOTDATA"
            ) || is_db_func(name);
            if is_strict_ref_array_lift && matches!(v, EvalValue::Array(_)) {
                any_multi = true;
                evaled.push((idx, v));
            } else {
                if matches!(v, EvalValue::RefArray { .. }) {
                    any_multi = true;
                }
                ref_evaled.push((idx, v));
            }
            handled_positions.push(idx);
        }
    }

    if !any_multi {
        let mut child_ctx = EvalContext {
            wb: ctx.wb,
            origin_sheet_idx: ctx.origin_sheet_idx,
            origin_coord: ctx.origin_coord,
            locals: ctx.locals.clone(),
            omitted_locals: ctx.omitted_locals.clone(),
            active_names: ctx.active_names.clone(),
            current_defined_name_key: ctx.current_defined_name_key.clone(),
            recursion_depth: ctx.recursion_depth,
            override_cell: ctx.override_cell.clone(),
            compiled_vba: ctx.compiled_vba,
            self_cycle_tracker: ctx.self_cycle_tracker.clone(),
            scc_members: ctx.scc_members.clone(),
            active_circular_cells: ctx.active_circular_cells.clone(),
            downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
            scc_peer_reads: ctx.scc_peer_reads.clone(),
        };
        let mut child_args: Vec<Option<Expr>> = args.to_vec();
        for (idx, val) in evaled.into_iter().chain(ref_evaled) {
            let key = format!("__lift_s_{idx}");
            if matches!(val, EvalValue::Missing) {
                child_ctx.omitted_locals.insert(key.clone());
            } else {
                child_ctx.omitted_locals.remove(&key);
            }
            child_ctx.locals.insert(key.clone(), val);
            child_args[idx] = Some(Expr::Name(key));
        }
        return Some(dispatch_function_inner(name, &child_args, &child_ctx));
    }

    // Excel 16 VLOOKUP/HLOOKUP dual-array rule: when `lookup_value` (arg 0) is multi-cell,
    // lift ONLY over arg 0 and collapse `col_index_num`/`range_lookup` (idx != 0) to top-left scalar.
    let vhlookup_lock_other = matches!(name, "VLOOKUP" | "HLOOKUP") && arg0_is_multi;

    let date_1904 = ctx.date_1904();
    // (arg_idx, key, grid, atp_1904_mutate_in_place)
    let mut grids: Vec<(usize, String, Vec<Vec<CellValue>>, bool)> =
        Vec::with_capacity(evaled.len());
    // (arg_idx, key, rows, cols, items)
    type LiftedRefGrid = (
        usize,
        String,
        usize,
        usize,
        Vec<Result<RefValue, ExcelError>>,
    );
    let mut ref_grids: Vec<LiftedRefGrid> = Vec::new();
    let mut fixed_vals: Vec<(usize, EvalValue)> = Vec::new();
    let mut out_r = 1usize;
    let mut out_c = 1usize;
    for (idx, val) in evaled {
        // P52-T06: Preserve `EvalValue::Missing` (`xltypeMissing`) verbatim in `fixed_vals`
        // (with `omitted_locals` binding at lines 934-936) instead of flattening it into
        // `CellValue::Empty` (`0.0`) inside `eval_value_to_lift_grid`.
        if matches!(val, EvalValue::Missing) {
            fixed_vals.push((idx, EvalValue::Missing));
            continue;
        }
        if vhlookup_lock_other && idx != 0 {
            fixed_vals.push((idx, EvalValue::Scalar(eval_value_to_lifted_cell(val, ctx))));
            continue;
        }
        let from_ref = matches!(val, EvalValue::Ref(_));
        let mut g = match eval_value_to_lift_grid(val, ctx) {
            Ok(grid) => grid,
            Err(e) => return Some(EvalValue::Scalar(CellValue::Error(e))),
        };
        let atp_date_pos = date_1904 && is_atp_date_arg_pos(name, idx);
        if atp_date_pos && from_ref {
            // Single-cell `Ref` holding text date: `0x00d1bba8` sees `xltypeRef` (`ebx & 0x1002 == 0`),
            // so pre-coerce text to 1904 serial number (`+1462` applied on every lifted call).
            for row in &mut g {
                for cell in row {
                    if matches!(cell, CellValue::Text(_)) {
                        if let Ok(s) = super::functions_db_info::coerce_to_date_serial(cell, true) {
                            *cell = CellValue::Number(s as f64);
                        }
                    }
                }
            }
        }
        let atp_mutate = atp_date_pos && !from_ref;
        out_r = out_r.max(g.len());
        out_c = out_c.max(g.first().map_or(0, Vec::len));
        grids.push((idx, format!("__lift_v_{idx}"), g, atp_mutate));
    }
    for (idx, val) in ref_evaled {
        match val {
            EvalValue::RefArray { rows, cols, items } => {
                out_r = out_r.max(rows);
                out_c = out_c.max(cols);
                ref_grids.push((idx, format!("__lift_ra_{idx}"), rows, cols, items));
            }
            other => fixed_vals.push((idx, other)),
        }
    }
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return Some(EvalValue::Scalar(CellValue::Error(ExcelError::Num)));
    }

    let mut child_ctx = EvalContext {
        wb: ctx.wb,
        origin_sheet_idx: ctx.origin_sheet_idx,
        origin_coord: ctx.origin_coord,
        locals: ctx.locals.clone(),
        omitted_locals: ctx.omitted_locals.clone(),
        active_names: ctx.active_names.clone(),
        current_defined_name_key: ctx.current_defined_name_key.clone(),
        recursion_depth: ctx.recursion_depth,
        override_cell: ctx.override_cell.clone(),
        compiled_vba: ctx.compiled_vba,
        self_cycle_tracker: ctx.self_cycle_tracker.clone(),
        scc_members: ctx.scc_members.clone(),
        active_circular_cells: ctx.active_circular_cells.clone(),
        downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
        scc_peer_reads: ctx.scc_peer_reads.clone(),
    };
    let mut child_args: Vec<Option<Expr>> = args.to_vec();
    for (idx, key, _, _) in &grids {
        child_ctx.omitted_locals.remove(key);
        child_args[*idx] = Some(Expr::Name(key.clone()));
    }
    for (idx, key, _, _, _) in &ref_grids {
        child_ctx.omitted_locals.remove(key);
        child_args[*idx] = Some(Expr::Name(key.clone()));
    }
    for (idx, val) in fixed_vals {
        if matches!(val, EvalValue::Missing) {
            child_args[idx] = None;
            continue;
        }
        let key = format!("__lift_fs_{idx}");
        child_ctx.omitted_locals.remove(&key);
        child_ctx.locals.insert(key.clone(), val);
        child_args[idx] = Some(Expr::Name(key));
    }
    // Pre-evaluate non-lifted table/vector arguments once (except XLOOKUP lazy `if_not_found` arg 3)
    if name == "XLOOKUP" {
        child_ctx.locals.insert(
            "__xlookup_lifted".to_string(),
            EvalValue::Scalar(CellValue::Bool(true)),
        );
    }
    let mut workday_1904_hol_key: Option<String> = None;
    for (i, arg_opt) in args.iter().enumerate() {
        if handled_positions.contains(&i) {
            continue;
        }
        if name == "XLOOKUP" && i == 3 {
            continue;
        }
        if let Some(expr) = arg_opt.as_ref() {
            let key = format!("__lift_f_{i}");
            let v = eval_expr(expr, ctx);
            if date_1904 && ((name == "WORKDAY" && i == 2) || (name == "WORKDAY.INTL" && i == 3)) {
                workday_1904_hol_key = Some(key.clone());
            }
            child_ctx.omitted_locals.remove(&key);
            child_ctx.locals.insert(key.clone(), v);
            child_args[i] = Some(Expr::Name(key));
        }
    }

    let mut workday_hol_mutated = false;
    let mut out = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row_out = Vec::with_capacity(out_c);
        for c in 0..out_c {
            for (_, key, grid, atp_mutate) in &mut grids {
                let sr = if grid.len() == 1 { 0 } else { r };
                let cell = if let Some(row) = grid.get_mut(sr) {
                    let sc = if row.len() == 1 { 0 } else { c };
                    if let Some(slot) = row.get_mut(sc) {
                        let val = slot.clone();
                        if *atp_mutate && matches!(val, CellValue::Text(_)) {
                            // Exact `EXCEL.EXE` `0x00d1bba8` in-place broadcast mutation: first evaluation
                            // passes `CellValue::Text` (skipping `+1462`), then replaces the slot with
                            // `CellValue::Number(s_1904)` so subsequent broadcast reuses apply `+1462`.
                            if let Ok(s) =
                                super::functions_db_info::coerce_to_date_serial(&val, true)
                            {
                                *slot = CellValue::Number(s as f64);
                            }
                        }
                        val
                    } else {
                        CellValue::Error(ExcelError::Na)
                    }
                } else {
                    CellValue::Error(ExcelError::Na)
                };
                child_ctx
                    .locals
                    .insert(key.clone(), EvalValue::Scalar(cell));
            }
            for (_, key, rows, cols, items) in &ref_grids {
                let sr = if *rows == 1 { 0 } else { r };
                let sc = if *cols == 1 { 0 } else { c };
                let rv_val = if sr < *rows && sc < *cols {
                    match items.get(sr * *cols + sc) {
                        Some(Ok(rv)) => EvalValue::Ref(rv.clone()),
                        Some(Err(e)) => EvalValue::Scalar(CellValue::Error(*e)),
                        None => EvalValue::Scalar(CellValue::Error(ExcelError::Na)),
                    }
                } else {
                    EvalValue::Scalar(CellValue::Error(ExcelError::Na))
                };
                child_ctx.locals.insert(key.clone(), rv_val);
            }
            let ev = dispatch_function_inner(name, &child_args, &child_ctx);
            let out_cell = eval_value_to_lifted_cell(ev, &child_ctx);
            // P52-T11 & P53-T02 (`EXCEL.EXE 20468` `0x0143d7cc -> 0x00c86914 -> 0x00c86abf..0x00c86e8d`,
            // `ev_127c369caefd79579eccddfaabec0828549c158ff4899170b85caa7be995bbc1`,
            // `ev_5409d3ac8a72f35e724a84c6d0d2247d98507318115782702f2e766481a6a80f`):
            // On 1904 array-lifted `WORKDAY` / `WORKDAY.INTL`, `0x00c86abf` returns `start_date`
            // early when `floor(days) == 0.0` WITHOUT scanning `holidays`. Only once a lifted call
            // actually enters `0x00c86d1e..0x00c86e8d` (`floor(days) != 0.0` and call succeeded)
            // does `ParseDateArg` (`0x00d1bba8`) mutate valid date `xltypeStr` slots in the shared
            // `holidays` buffer in-place to `xltypeNum(s_1904)` so subsequent lifted slots apply `+1462`.
            if !workday_hol_mutated && matches!(out_cell, CellValue::Number(_)) {
                let days_scanned_holidays = child_args
                    .get(1)
                    .and_then(|o| o.as_ref())
                    .map(|d_expr| {
                        let dv = super::eval::eval_value_to_scalar(
                            super::eval::eval_expr(d_expr, &child_ctx),
                            &child_ctx,
                        );
                        super::eval::coerce_to_number_in_epoch(&dv, true)
                            .is_ok_and(|d| d.is_finite() && d.floor() != 0.0)
                    })
                    .unwrap_or(false);
                if days_scanned_holidays {
                    if let Some(ref hol_key) = workday_1904_hol_key {
                        if let Some(hol_val) = child_ctx.locals.get(hol_key).cloned() {
                            if let Ok(mut hgrid) =
                                super::eval::eval_to_array_grid(hol_val, &child_ctx)
                            {
                                let mut changed = false;
                                for hrow in &mut hgrid {
                                    for hcell in hrow {
                                        if matches!(hcell, CellValue::Text(_)) {
                                            if let Ok(s) =
                                                super::functions_db_info::coerce_to_date_serial(
                                                    hcell, true,
                                                )
                                            {
                                                *hcell = CellValue::Number(s as f64);
                                                changed = true;
                                            }
                                        }
                                    }
                                }
                                if changed {
                                    child_ctx
                                        .locals
                                        .insert(hol_key.clone(), EvalValue::Array(hgrid));
                                }
                            }
                        }
                        workday_hol_mutated = true;
                    }
                }
            }
            row_out.push(out_cell);
        }
        out.push(row_out);
    }
    Some(EvalValue::Array(out))
}

/// Evaluates a built-in Excel v1 function call. Unknown function names return `#NAME?`.
pub fn dispatch_function(name: &str, args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    // P48-T08 (`EXCEL.EXE 20468` `ATP_ArgCoerce` `0x00eb19c4`, `0x00eb1a94`,
    // `ev_2104b94c74328299f34d3e0f4aa30fdbfe5caa13031399a1b08350c761ba8809`,
    // `ev_2f3dbaef704830a0854dfe0eba7763c35d2306ee1dcf969cce55ab93036bc0e2`):
    // `LET(v,,...)` and `LAMBDA` omitted parameters bind `xltypeMissing` (`0x0080`), which
    // passes through to all worksheet functions identically to an explicit omitted comma `None`
    // (both before `try_lift_dispatch` and inside `dispatch_function_inner`), except `LET`,
    // `LAMBDA`, and `ISOMITTED` which inspect parameter identifiers directly.
    if !ctx.omitted_locals.is_empty()
        && !matches!(
            name,
            "LET"
                | "LAMBDA"
                | "ISOMITTED"
                | "IF"
                | "IFS"
                | "CHOOSE"
                | "SWITCH"
                | "IFERROR"
                | "IFNA"
        )
        && args
            .iter()
            .any(|a| a.is_some() && ctx.is_arg_omitted(a.as_ref()))
    {
        let norm_args: Vec<Option<Expr>> = args
            .iter()
            .map(|a| {
                if ctx.is_arg_omitted(a.as_ref()) {
                    None
                } else {
                    a.clone()
                }
            })
            .collect();
        if let Some(lifted) = try_lift_dispatch(name, &norm_args, ctx) {
            return lifted;
        }
        return dispatch_function_inner(name, &norm_args, ctx);
    }
    if let Some(lifted) = try_lift_dispatch(name, args, ctx) {
        return lifted;
    }
    dispatch_function_inner(name, args, ctx)
}

fn dispatch_function_inner(name: &str, args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    let val = match name {
        // --- Math (27) ---
        "SUM" => fn_sum(args, ctx),
        "SUMIF" => return fn_sumif(args, ctx),
        "SUMIFS" => fn_sumifs(args, ctx),
        "AVERAGE" => fn_average(args, ctx),
        "AVERAGEA" => fn_averagea(args, ctx),
        "AVERAGEIF" => return fn_averageif(args, ctx),
        "COUNT" => fn_count(args, ctx),
        "COUNTA" => fn_counta(args, ctx),
        "COUNTBLANK" => fn_countblank(args, ctx),
        "COUNTIF" => return fn_countif(args, ctx),
        "COUNTIFS" => fn_countifs(args, ctx),
        "MIN" => fn_min(args, ctx),
        "MINA" => fn_mina(args, ctx),
        "MAX" => fn_max(args, ctx),
        "MAXA" => fn_maxa(args, ctx),
        "ROUND" => fn_round(args, ctx, RoundMode::Nearest),
        "ROUNDUP" => fn_round(args, ctx, RoundMode::Up),
        "ROUNDDOWN" => fn_round(args, ctx, RoundMode::Down),
        "INT" => fn_int(args, ctx),
        "TRUNC" => fn_trunc(args, ctx),
        "MOD" => fn_mod(args, ctx),
        "ABS" => fn_unary_num(args, ctx, |x| Ok(normalize_zero(x.abs()))),
        "SQRT" => fn_unary_num(args, ctx, |x| {
            if x < 0.0 {
                Err(ExcelError::Num)
            } else {
                Ok(normalize_zero(x.sqrt()))
            }
        }),
        "POWER" => fn_power(args, ctx),
        "EXP" => fn_unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_exp_f64(x).map_err(|_| ExcelError::Num)
        }),
        "LN" => fn_unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_ln_f64(x).map_err(|_| ExcelError::Num)
        }),
        "LOG" => fn_log(args, ctx),
        "LOG10" => fn_unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_log10_f64(x).map_err(|_| ExcelError::Num)
        }),
        "SIGN" => fn_unary_num(args, ctx, |x| {
            super::excel_formula_xll_calc::excel_sign_f64(x).map_err(map_calc_err_fn)
        }),
        "PI" => {
            if !args.is_empty() {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Number(std::f64::consts::PI)
            }
        }

        // --- Logic (11) ---
        "IF" => return fn_if(args, ctx),
        "IFS" => return fn_ifs(args, ctx),
        "IFERROR" => return fn_iferror(args, ctx),
        "IFNA" => return fn_ifna(args, ctx),
        "SWITCH" => return fn_switch(args, ctx),
        "AND" => fn_and_or(args, ctx, LogicOp::And),
        "OR" => fn_and_or(args, ctx, LogicOp::Or),
        "NOT" => fn_not(args, ctx),
        "XOR" => fn_and_or(args, ctx, LogicOp::Xor),
        "TRUE" => {
            if !args.is_empty() {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Bool(true)
            }
        }
        "FALSE" => {
            if !args.is_empty() {
                CellValue::Error(ExcelError::Value)
            } else {
                CellValue::Bool(false)
            }
        }

        // --- Lookup & Reference (9) ---
        "VLOOKUP" => fn_vlookup(args, ctx),
        "HLOOKUP" => fn_hlookup(args, ctx),
        "INDEX" => return fn_index(args, ctx),
        "MATCH" => fn_match(args, ctx),
        "CHOOSE" => return fn_choose(args, ctx),
        "ROW" => return fn_row(args, ctx),
        "COLUMN" => return fn_column(args, ctx),
        "ROWS" => fn_rows(args, ctx),
        "COLUMNS" => fn_columns(args, ctx),

        // --- Text (17 + 6 US-English *B aliases) ---
        // P36-T14: Verified against live US-English Excel 16 (`EXCEL.EXE 16.0.20326.20318`):
        // in US-English mode all `*B` text functions use exact UTF-16 code-unit semantics.
        "LEFT" | "LEFTB" => fn_left(args, ctx),
        "RIGHT" | "RIGHTB" => fn_right(args, ctx),
        "MID" | "MIDB" => fn_mid(args, ctx),
        "LEN" | "LENB" => fn_len(args, ctx),
        "TRIM" => fn_trim(args, ctx),
        "CLEAN" => fn_clean(args, ctx),
        "UPPER" => fn_upper(args, ctx),
        "LOWER" => fn_lower(args, ctx),
        "PROPER" => fn_proper(args, ctx),
        "CONCAT" => fn_concat(args, ctx, true),
        "CONCATENATE" => fn_concat(args, ctx, false),
        "TEXT" => fn_text(args, ctx),
        "VALUE" => fn_value(args, ctx),
        "FIND" | "FINDB" => fn_find(args, ctx),
        "SEARCH" | "SEARCHB" => fn_search(args, ctx),
        "SUBSTITUTE" => fn_substitute(args, ctx),
        "EXACT" => fn_exact(args, ctx),

        // --- Date / Time (13) ---
        "TODAY" => fn_today(args, ctx),
        "NOW" => fn_now(args, ctx),
        "DATE" => fn_date(args, ctx),
        "DATEVALUE" => fn_datevalue(args, ctx),
        "TIME" => fn_time(args, ctx),
        "TIMEVALUE" => fn_timevalue(args, ctx),
        "YEAR" => fn_year(args, ctx),
        "MONTH" => fn_month(args, ctx),
        "DAY" => fn_day(args, ctx),
        "HOUR" => fn_hour(args, ctx),
        "MINUTE" => fn_minute(args, ctx),
        "SECOND" => fn_second(args, ctx),
        "WEEKDAY" => fn_weekday(args, ctx),
        "EDATE" => fn_edate(args, ctx, false),
        "EOMONTH" => fn_edate(args, ctx, true),
        "DATEDIF" => fn_datedif(args, ctx),

        // --- Info (7) ---
        "ISBLANK" => fn_isblank(args, ctx),
        "ISNUMBER" => fn_is_type(args, ctx, InfoKind::Number),
        "ISTEXT" => fn_is_type(args, ctx, InfoKind::Text),
        "ISLOGICAL" => fn_is_type(args, ctx, InfoKind::Logical),
        "ISERROR" => fn_is_type(args, ctx, InfoKind::Error),
        "ISNA" => fn_is_type(args, ctx, InfoKind::Na),
        // Exact `Excel_ISREF` (`0x01480fc6`, `ev_8e1a6e4356137`): true iff single-sheet/multi-area ref.
        "ISREF" => {
            if args.len() != 1 {
                CellValue::Error(ExcelError::Value)
            } else {
                let is_ref = match args[0].as_ref() {
                    Some(expr) => match eval_expr(expr, ctx) {
                        EvalValue::Ref(r) => {
                            !r.areas.is_empty()
                                && r.areas.iter().all(|a| a.sheet_indices.len() <= 1)
                        }
                        EvalValue::Scalar(CellValue::Error(ExcelError::Ref)) => {
                            super::eval::missing_single_sheet_ref_bounds(expr, ctx).is_some()
                        }
                        _ => false,
                    },
                    None => false,
                };
                CellValue::Bool(is_ref)
            }
        }
        "SINGLE" => {
            if args.len() != 1 {
                CellValue::Error(ExcelError::Value)
            } else if let Some(inner) = args[0].as_ref() {
                return super::eval::eval_implicit_intersect(inner, ctx);
            } else {
                CellValue::Error(ExcelError::Value)
            }
        }

        _ => {
            if let Some(res) = super::functions_arrays::dispatch_array_function(name, args, ctx) {
                return res;
            }
            if let Some(res) =
                super::functions_lookup_text::dispatch_lookup_text_function(name, args, ctx)
            {
                return res;
            }
            if let Some(res) = super::functions_db_info::dispatch_db_info_function(name, args, ctx)
            {
                return res;
            }
            if let Some(res) = super::functions_math::dispatch_math_function(name, args, ctx) {
                return res;
            }
            if let Some(res) = super::functions_stats::dispatch_stats_function(name, args, ctx) {
                return res;
            }
            if let Some(res) = super::functions_fin_eng::dispatch_fin_eng_function(name, args, ctx)
            {
                return res;
            }
            CellValue::Error(ExcelError::Name)
        }
    };
    EvalValue::Scalar(val)
}

#[inline]
pub(crate) fn normalize_zero(v: f64) -> f64 {
    if v == 0.0 {
        0.0
    } else {
        v
    }
}

#[inline]
pub(crate) fn f64_to_i64_finite(v: f64) -> Result<i64, ExcelError> {
    if !v.is_finite() {
        return Err(ExcelError::Num);
    }
    let t = v.trunc();
    // 2^63 (9_223_372_036_854_775_808.0) is the first non-representable positive boundary for i64
    if t < (i64::MIN as f64) || t >= 9_223_372_036_854_775_808.0 {
        return Err(ExcelError::Num);
    }
    Ok(t as i64)
}

pub(crate) fn eval_arg_scalar(arg: Option<&Expr>, ctx: &EvalContext<'_>) -> CellValue {
    match arg {
        Some(expr) => eval_to_scalar(expr, ctx),
        None => CellValue::Empty,
    }
}

fn require_arg(args: &[Option<Expr>], idx: usize) -> Result<Option<&Expr>, ExcelError> {
    if idx >= args.len() {
        Err(ExcelError::Value)
    } else {
        Ok(args[idx].as_ref())
    }
}

pub(crate) fn eval_arg_ref(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<Vec<SheetArea>, ExcelError> {
    let expr = arg.ok_or(ExcelError::Value)?;
    match eval_expr(expr, ctx) {
        EvalValue::Ref(r) => Ok(r.areas),
        EvalValue::Scalar(CellValue::Error(e)) => Err(e),
        EvalValue::Missing
        | EvalValue::Scalar(_)
        | EvalValue::Array(_)
        | EvalValue::RefArray { .. }
        | EvalValue::Lambda(_) => Err(ExcelError::Value),
    }
}

pub(crate) fn single_sheet_area(
    arg: Option<&Expr>,
    ctx: &EvalContext<'_>,
) -> Result<SheetArea, ExcelError> {
    let areas = eval_arg_ref(arg, ctx)?;
    if areas.len() != 1 {
        return Err(ExcelError::Value);
    }
    let Some(area) = areas.into_iter().next() else {
        return Err(ExcelError::Value);
    };
    if area.sheet_indices.len() != 1 {
        return Err(ExcelError::Value);
    }
    Ok(area)
}

pub(crate) fn resolve_cell(
    ctx: &EvalContext<'_>,
    sheet_idx: usize,
    row: u32,
    col: u16,
) -> CellValue {
    ctx.get_cell_value(sheet_idx, row, col)
}

/// Visits all non-empty cells across `EvalValue::Ref` areas, or passes scalar values.
pub(crate) fn for_each_numeric_arg<F>(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    ignore_errors: bool,
    on_num: F,
) -> Result<(), ExcelError>
where
    F: FnMut(f64),
{
    for_each_numeric_arg_opts(args, ctx, ignore_errors, true, on_num)
}

/// Configurable numeric-argument visitor (`count_omitted_as_zero == false` for `PRODUCT`).
pub(crate) fn for_each_numeric_arg_opts<F>(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    ignore_errors: bool,
    count_omitted_as_zero: bool,
    mut on_num: F,
) -> Result<(), ExcelError>
where
    F: FnMut(f64),
{
    if args.is_empty() {
        return Err(ExcelError::Value);
    }
    for arg in args {
        let Some(expr) = arg else {
            if count_omitted_as_zero {
                on_num(0.0);
            }
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => {
                if count_omitted_as_zero {
                    on_num(0.0);
                }
            }
            EvalValue::Scalar(v) => match v {
                CellValue::Error(e) => {
                    if !ignore_errors {
                        return Err(e);
                    }
                }
                // P36-T02: `PRODUCT` (`count_omitted_as_zero == false`) skips runtime scalar
                // `CellValue::Empty` (e.g. `LET(x,,PRODUCT(x,10))`, `PRODUCT(IF(TRUE,,1),10)`).
                CellValue::Empty if !count_omitted_as_zero => {}
                _ => match coerce_to_number_in_epoch(&v, ctx.date_1904()) {
                    Ok(n) => on_num(n),
                    Err(e) => {
                        if !ignore_errors {
                            return Err(e);
                        }
                    }
                },
            },
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        if !ignore_errors {
                            return Err(ExcelError::Ref);
                        }
                        continue;
                    }
                    for &s_idx in &area.sheet_indices {
                        ctx.check_area_self_cycle(
                            s_idx,
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                        );
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let ov_hit = ctx.override_cell.as_ref().and_then(|(os, oc, ov)| {
                            (*os == s_idx
                                && oc.row >= area.min_row
                                && oc.row <= area.max_row
                                && oc.col >= area.min_col
                                && oc.col <= area.max_col)
                                .then_some((*oc, ov))
                        });
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |coord, rec| {
                                if ov_hit.is_some_and(|(oc, _)| coord == oc) {
                                    return ControlFlow::Continue(());
                                }
                                let val = ctx.wb.resolve_value(&rec.value);
                                match val {
                                    CellValue::Number(n) => on_num(n),
                                    CellValue::Error(e) if !ignore_errors => {
                                        return ControlFlow::Break(e);
                                    }
                                    _ => {}
                                }
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return Err(e);
                        }
                        if let Some((_, ov)) = ov_hit {
                            match ov {
                                CellValue::Number(n) => on_num(*n),
                                CellValue::Error(e) if !ignore_errors => return Err(*e),
                                _ => {}
                            }
                        }
                    }
                }
            }
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        match cell {
                            CellValue::Number(n) => on_num(n),
                            CellValue::Error(e) if !ignore_errors => return Err(e),
                            _ => {}
                        }
                    }
                }
            }
            EvalValue::RefArray { items, .. } => {
                // Excel 16: `COUNT(RefArray)` sees `#VALUE!` elements and skips them (`0`);
                // aggregators (`SUM`/`AVERAGE`/`MIN`/`MAX`/`PRODUCT`/`STDEV*`/`VAR*`) read the
                // top-left cell of each `RefValue` element, coercing numeric text, skipping
                // bools/blanks/non-numeric text, and propagating errors.
                if !ignore_errors {
                    for item in items {
                        let rv = item?;
                        if rv.areas.is_empty()
                            || rv.areas.iter().any(|a| a.sheet_indices.len() != 1)
                        {
                            return Err(ExcelError::Ref);
                        }
                        let a = &rv.areas[0];
                        let cell = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                        match cell {
                            CellValue::Number(n) => on_num(n),
                            CellValue::Error(e) => return Err(e),
                            // P36-T07: Excel 16 never coerces numeric text inside `RefArray` elements.
                            CellValue::Text(_) | CellValue::Bool(_) | CellValue::Empty => {}
                        }
                    }
                }
            }
            EvalValue::Lambda(_) => {
                if !ignore_errors {
                    return Err(ExcelError::Value);
                }
            }
        }
    }
    Ok(())
}

/// Exact `*A` argument visitor matching `EXCEL.EXE` `AVERAGEA` (`0x005e7207`, `ev_c4501c0e8f7ab`),
/// `MAXA`/`MINA` (`0x00ae221a`, `ev_ac4f3e932acae`), `STDEVA`/`VARA` (`0x0148a58d`, `ev_71f006469c26a`),
/// and `STDEVPA`/`VARPA` (`0x0148a5aa`, `ev_1d776433ba1dd`):
/// - Range/array cells: numbers -> `v`, `TRUE` -> `1.0`, `FALSE` -> `0.0`, text -> `0.0`, empty -> skip, error -> propagate.
/// - Direct scalar args: numbers -> `v`, bool -> `1.0`/`0.0`, numeric text -> parsed number, non-numeric text -> `#VALUE!`, empty -> skip, error -> propagate.
pub(crate) fn for_each_numeric_arg_a<F>(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
    mut on_num: F,
) -> Result<(), ExcelError>
where
    F: FnMut(f64),
{
    if args.is_empty() {
        return Err(ExcelError::Value);
    }
    for arg in args {
        let Some(expr) = arg else {
            on_num(0.0);
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => on_num(0.0),
            EvalValue::Scalar(v) => match v {
                CellValue::Empty => on_num(0.0),
                CellValue::Error(e) => return Err(e),
                CellValue::Number(n) => on_num(n),
                CellValue::Bool(b) => on_num(if b { 1.0 } else { 0.0 }),
                CellValue::Text(_) => on_num(coerce_to_number_in_epoch(&v, ctx.date_1904())?),
            },
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        return Err(ExcelError::Ref);
                    }
                    for &s_idx in &area.sheet_indices {
                        ctx.check_area_self_cycle(
                            s_idx,
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                        );
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let ov_hit = ctx.override_cell.as_ref().and_then(|(os, oc, ov)| {
                            (*os == s_idx
                                && oc.row >= area.min_row
                                && oc.row <= area.max_row
                                && oc.col >= area.min_col
                                && oc.col <= area.max_col)
                                .then_some((*oc, ov))
                        });
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |coord, rec| {
                                if ov_hit.is_some_and(|(oc, _)| coord == oc) {
                                    return ControlFlow::Continue(());
                                }
                                let val = ctx.wb.resolve_value(&rec.value);
                                match val {
                                    CellValue::Number(n) => on_num(n),
                                    CellValue::Bool(b) => on_num(if b { 1.0 } else { 0.0 }),
                                    CellValue::Text(_) => on_num(0.0),
                                    CellValue::Error(e) => return ControlFlow::Break(e),
                                    CellValue::Empty => {}
                                }
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return Err(e);
                        }
                        if let Some((_, ov)) = ov_hit {
                            match ov {
                                CellValue::Number(n) => on_num(*n),
                                CellValue::Bool(b) => on_num(if *b { 1.0 } else { 0.0 }),
                                CellValue::Text(_) => on_num(0.0),
                                CellValue::Error(e) => return Err(*e),
                                CellValue::Empty => {}
                            }
                        }
                    }
                }
            }
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        match cell {
                            CellValue::Number(n) => on_num(n),
                            CellValue::Bool(b) => on_num(if b { 1.0 } else { 0.0 }),
                            CellValue::Text(_) => on_num(0.0),
                            CellValue::Error(e) => return Err(e),
                            CellValue::Empty => {}
                        }
                    }
                }
            }
            EvalValue::RefArray { items, .. } => {
                // Excel 16 `*A` (`MINA`/`MAXA`/`STDEVA`/`VARA`/`STDEVPA`/`VARPA`) on `RefArray`:
                // reads top-left cell of each `RefValue`, coercing numeric text and skipping
                // non-numeric text, bools, and blanks while propagating errors.
                for item in items {
                    let rv = item?;
                    if rv.areas.is_empty() || rv.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                        return Err(ExcelError::Ref);
                    }
                    let a = &rv.areas[0];
                    let cell = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                    match cell {
                        CellValue::Number(n) => on_num(n),
                        CellValue::Error(e) => return Err(e),
                        // P36-T07: Excel 16 `*A` skips all text (including numeric text), bools, and blanks inside `RefArray`.
                        CellValue::Text(_) | CellValue::Bool(_) | CellValue::Empty => {}
                    }
                }
            }
            EvalValue::Lambda(_) => return Err(ExcelError::Value),
        }
    }
    Ok(())
}

// ============================================================================
// Math Functions
// ============================================================================

fn map_calc_err_fn(e: super::excel_formula_xll_calc::CalcError) -> ExcelError {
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

fn fn_sum(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut sum = 0.0_f64;
    let mut prev_acc_exp: Option<i32> = None;
    let mut term_count = 0usize;
    match for_each_numeric_arg(args, ctx, false, |n| {
        // 0x005e7832 / 0x005e7a01 / 0x005e83e6 / 0x005e8e81: record running sum exponent
        // immediately BEFORE adding current numeric term into [esp + 0x68].
        let pre_exp = ((sum.to_bits() >> 52) & 0x7ff) as i32;
        prev_acc_exp = Some(pre_exp);
        term_count += 1;
        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
    }) {
        Ok(()) => {
            match super::excel_formula_xll_calc::excel_sum_finalize(sum, prev_acc_exp, term_count) {
                Ok(v) => CellValue::Number(v),
                Err(e) => CellValue::Error(map_calc_err_fn(e)),
            }
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_average(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut sum = 0.0_f64;
    let mut prev_acc_exp: Option<i32> = None;
    let mut count = 0usize;
    match for_each_numeric_arg(args, ctx, false, |n| {
        let pre_exp = ((sum.to_bits() >> 52) & 0x7ff) as i32;
        prev_acc_exp = Some(pre_exp);
        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
        count += 1;
    }) {
        Ok(()) => {
            if count == 0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                match super::excel_formula_xll_calc::excel_sum_finalize(sum, prev_acc_exp, count)
                    .and_then(|s| super::excel_formula_xll_calc::excel_div_f64(s, count as f64))
                {
                    Ok(v) => CellValue::Number(normalize_zero(v)),
                    Err(e) => CellValue::Error(map_calc_err_fn(e)),
                }
            }
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_averagea(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut sum = 0.0_f64;
    let mut prev_acc_exp: Option<i32> = None;
    let mut count = 0usize;
    let mut add_term = |n_opt: Option<f64>| {
        if let Some(n) = n_opt {
            let pre_exp = ((sum.to_bits() >> 52) & 0x7ff) as i32;
            prev_acc_exp = Some(pre_exp);
            sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
        }
        count += 1;
    };
    // Exact EXCEL.EXE `0x005e7207` (`AVERAGEA`): in ranges/arrays, text and `FALSE` increment
    // `count` WITHOUT feeding `+ 0.0` into the KB78113 running accumulator/exponent state,
    // whereas numeric cells (including `0`) and `TRUE` (`1.0`) DO update `sum` & `prev_acc_exp`.
    for arg in args {
        let Some(expr) = arg else {
            add_term(Some(0.0));
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => add_term(Some(0.0)),
            EvalValue::Scalar(v) => match v {
                CellValue::Empty => add_term(Some(0.0)),
                CellValue::Error(e) => return CellValue::Error(e),
                CellValue::Number(n) => add_term(Some(n)),
                CellValue::Bool(b) => add_term(Some(if b { 1.0 } else { 0.0 })),
                CellValue::Text(_) => {
                    match super::eval::coerce_to_number_in_epoch(&v, ctx.date_1904()) {
                        Ok(n) => add_term(Some(n)),
                        Err(e) => return CellValue::Error(e),
                    }
                }
            },
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        return CellValue::Error(ExcelError::Ref);
                    }
                    for &s_idx in &area.sheet_indices {
                        ctx.check_area_self_cycle(
                            s_idx,
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                        );
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let ov_hit = ctx.override_cell.as_ref().and_then(|(os, oc, ov)| {
                            (*os == s_idx
                                && oc.row >= area.min_row
                                && oc.row <= area.max_row
                                && oc.col >= area.min_col
                                && oc.col <= area.max_col)
                                .then_some((*oc, ov))
                        });
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |coord, rec| {
                                if ov_hit.is_some_and(|(oc, _)| coord == oc) {
                                    return ControlFlow::Continue(());
                                }
                                let val = ctx.wb.resolve_value(&rec.value);
                                match val {
                                    CellValue::Number(n) => add_term(Some(n)),
                                    CellValue::Bool(true) => add_term(Some(1.0)),
                                    CellValue::Bool(false) | CellValue::Text(_) => add_term(None),
                                    CellValue::Error(e) => return ControlFlow::Break(e),
                                    CellValue::Empty => {}
                                }
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return CellValue::Error(e);
                        }
                        if let Some((_, ov)) = ov_hit {
                            match ov {
                                CellValue::Number(n) => add_term(Some(*n)),
                                CellValue::Bool(true) => add_term(Some(1.0)),
                                CellValue::Bool(false) | CellValue::Text(_) => add_term(None),
                                CellValue::Error(e) => return CellValue::Error(*e),
                                CellValue::Empty => {}
                            }
                        }
                    }
                }
            }
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        match cell {
                            CellValue::Number(n) => add_term(Some(n)),
                            CellValue::Bool(true) => add_term(Some(1.0)),
                            CellValue::Bool(false) | CellValue::Text(_) => add_term(None),
                            CellValue::Error(e) => return CellValue::Error(e),
                            CellValue::Empty => {}
                        }
                    }
                }
            }
            EvalValue::RefArray { items, .. } => {
                // Excel 16 `AVERAGEA` on `RefArray`: reads top-left cell of each `RefValue`;
                // numeric text coerces to number, non-numeric text increments count as `0.0`,
                // bools and blanks are skipped, and errors propagate.
                for item in items {
                    let rv = match item {
                        Ok(rv) => rv,
                        Err(e) => return CellValue::Error(e),
                    };
                    if rv.areas.is_empty() || rv.areas.iter().any(|a| a.sheet_indices.len() != 1) {
                        return CellValue::Error(ExcelError::Ref);
                    }
                    let a = &rv.areas[0];
                    let cell = ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col);
                    match cell {
                        CellValue::Number(n) => add_term(Some(n)),
                        CellValue::Error(e) => return CellValue::Error(e),
                        // P36-T07: Excel 16 `AVERAGEA` counts ALL text (including numeric text)
                        // inside `RefArray` as `0.0` (`add_term(None)`), skipping bools and blanks.
                        CellValue::Text(_) => add_term(None),
                        CellValue::Bool(_) | CellValue::Empty => {}
                    }
                }
            }
            EvalValue::Lambda(_) => return CellValue::Error(ExcelError::Value),
        }
    }
    if count == 0 {
        CellValue::Error(ExcelError::Div0)
    } else {
        match super::excel_formula_xll_calc::excel_sum_finalize(sum, prev_acc_exp, count)
            .and_then(|s| super::excel_formula_xll_calc::excel_div_f64(s, count as f64))
        {
            Ok(v) => CellValue::Number(normalize_zero(v)),
            Err(e) => CellValue::Error(map_calc_err_fn(e)),
        }
    }
}

fn fn_count(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut count = 0usize;
    match for_each_numeric_arg(args, ctx, true, |_| count += 1) {
        Ok(()) => CellValue::Number(count as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_counta(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut count = 0usize;
    for arg in args {
        let Some(expr) = arg else {
            // Excel 16 `COUNTA(10,,20)` counts omitted comma arguments as non-empty placeholders.
            count += 1;
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing | EvalValue::Scalar(_) => count += 1,
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        // Missing-sheet ref evaluates every cell in bounds to `#REF!` (non-empty).
                        let cells = ((area.max_row - area.min_row + 1) as u64)
                            .saturating_mul((area.max_col - area.min_col + 1) as u64);
                        count = count.saturating_add(cells as usize);
                        continue;
                    }
                    for &s_idx in &area.sheet_indices {
                        ctx.check_area_self_cycle(
                            s_idx,
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                        );
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let _ = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |_, rec| {
                                let v = ctx.wb.resolve_value(&rec.value);
                                if !matches!(v, CellValue::Empty) {
                                    count += 1;
                                }
                                ControlFlow::<()>::Continue(())
                            },
                        );
                    }
                }
            }
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        if !matches!(cell, CellValue::Empty) {
                            count += 1;
                        }
                    }
                }
            }
            EvalValue::RefArray { items, .. } => count += items.len(),
            EvalValue::Lambda(_) => count += 1,
        }
    }
    CellValue::Number(count as f64)
}

fn fn_countblank(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let area = match single_sheet_area(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return CellValue::Error(e),
    };
    ctx.check_area_self_cycle(
        area.sheet_indices[0],
        area.min_row,
        area.max_row,
        area.min_col,
        area.max_col,
    );
    let total = (area.max_row - area.min_row + 1) as u64 * (area.max_col - area.min_col + 1) as u64;
    let ws = ctx.wb.sheet_by_index(area.sheet_indices[0]);
    let mut non_blank = 0u64;
    let _ = ws.visit_range_non_empty(
        area.min_row,
        area.max_row,
        area.min_col,
        area.max_col,
        |_, rec| {
            let v = ctx.wb.resolve_value(&rec.value);
            let is_blank = match v {
                CellValue::Empty => true,
                CellValue::Text(s) if s.is_empty() => true,
                _ => false,
            };
            if !is_blank {
                non_blank += 1;
            }
            ControlFlow::<()>::Continue(())
        },
    );
    CellValue::Number((total.saturating_sub(non_blank)) as f64)
}

fn fn_min(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut best: Option<f64> = None;
    match for_each_numeric_arg(args, ctx, false, |n| {
        best = Some(match best {
            Some(cur) => cur.min(n),
            None => n,
        });
    }) {
        Ok(()) => CellValue::Number(normalize_zero(best.unwrap_or(0.0))),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_max(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut best: Option<f64> = None;
    match for_each_numeric_arg(args, ctx, false, |n| {
        best = Some(match best {
            Some(cur) => cur.max(n),
            None => n,
        });
    }) {
        Ok(()) => CellValue::Number(normalize_zero(best.unwrap_or(0.0))),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_mina(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut best: Option<f64> = None;
    match for_each_numeric_arg_a(args, ctx, |n| {
        best = Some(match best {
            Some(cur) => cur.min(n),
            None => n,
        });
    }) {
        Ok(()) => CellValue::Number(normalize_zero(best.unwrap_or(0.0))),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_maxa(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut best: Option<f64> = None;
    match for_each_numeric_arg_a(args, ctx, |n| {
        best = Some(match best {
            Some(cur) => cur.max(n),
            None => n,
        });
    }) {
        Ok(()) => CellValue::Number(normalize_zero(best.unwrap_or(0.0))),
        Err(e) => CellValue::Error(e),
    }
}

#[derive(Clone, Copy)]
enum RoundMode {
    Nearest,
    Up,
    Down,
}

fn round_with_digits_f64(val: f64, digits: f64, mode: RoundMode) -> Result<f64, ExcelError> {
    let m = match mode {
        RoundMode::Nearest => super::excel_formula_xll_calc::ExcelRoundMode::Nearest,
        RoundMode::Up => super::excel_formula_xll_calc::ExcelRoundMode::Up,
        RoundMode::Down => super::excel_formula_xll_calc::ExcelRoundMode::Down,
    };
    super::excel_formula_xll_calc::excel_round_15_f64(val, digits, m).map_err(map_calc_err_fn)
}

fn fn_round(args: &[Option<Expr>], ctx: &EvalContext<'_>, mode: RoundMode) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let d =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match round_with_digits_f64(n, d, mode) {
        Ok(r) => CellValue::Number(r),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_int(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    fn_unary_num(args, ctx, |x| {
        super::excel_formula_xll_calc::excel_int(x).map_err(map_calc_err_fn)
    })
}

fn fn_trunc(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let d = if args.len() == 2 && args[1].is_some() {
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        0.0
    };
    match round_with_digits_f64(n, d, RoundMode::Down) {
        Ok(r) => CellValue::Number(r),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_mod(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let d =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_mod(n, d) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_fn(e)),
    }
}

fn fn_power(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let base =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    let exp =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_power(base, exp) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_fn(e)),
    }
}

fn fn_log(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if args.len() == 1 {
        return match super::excel_formula_xll_calc::excel_log10_f64(n) {
            Ok(v) => CellValue::Number(normalize_zero(v)),
            Err(_) => CellValue::Error(ExcelError::Num),
        };
    }
    let base =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    if n <= 0.0 || base <= 0.0 {
        return CellValue::Error(ExcelError::Num);
    }
    if base == 1.0 {
        return CellValue::Error(ExcelError::Div0);
    }
    let ln_n = match super::excel_formula_xll_calc::excel_ln_f64(n) {
        Ok(v) => v,
        Err(_) => return CellValue::Error(ExcelError::Num),
    };
    let ln_b = match super::excel_formula_xll_calc::excel_ln_f64(base) {
        Ok(v) => v,
        Err(_) => return CellValue::Error(ExcelError::Num),
    };
    match super::excel_formula_xll_calc::excel_div_f64(ln_n, ln_b) {
        Ok(v) => CellValue::Number(normalize_zero(v)),
        Err(_) => CellValue::Error(ExcelError::Num),
    }
}

fn fn_unary_num<F>(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: F) -> CellValue
where
    F: FnOnce(f64) -> Result<f64, ExcelError>,
{
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let n =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v,
            Err(e) => return CellValue::Error(e),
        };
    match op(n) {
        Ok(r) => CellValue::Number(r),
        Err(e) => CellValue::Error(e),
    }
}

// --- Criteria-based functions: COUNTIF / COUNTIFS / SUMIF / SUMIFS / AVERAGEIF ---

#[derive(Debug, Clone)]
pub(crate) enum CriteriaOp {
    Eq,
    Ne,
    Gt,
    Ge,
    Lt,
    Le,
}

#[derive(Debug, Clone)]
pub(crate) enum Criteria {
    Empty,
    EqEmpty,
    NeEmpty,
    NeverMatch,
    Number(CriteriaOp, f64, bool),
    Bool(CriteriaOp, bool),
    Error(CriteriaOp, ExcelError),
    TextPattern(CriteriaOp, String),
    DbPrefixLiteral(String),
}

fn parse_exact_error_literal(s: &str) -> Option<ExcelError> {
    if s.eq_ignore_ascii_case("#NULL!") {
        Some(ExcelError::Null)
    } else if s.eq_ignore_ascii_case("#DIV/0!") {
        Some(ExcelError::Div0)
    } else if s.eq_ignore_ascii_case("#VALUE!") {
        Some(ExcelError::Value)
    } else if s.eq_ignore_ascii_case("#REF!") {
        Some(ExcelError::Ref)
    } else if s.eq_ignore_ascii_case("#NAME?") {
        Some(ExcelError::Name)
    } else if s.eq_ignore_ascii_case("#NUM!") {
        Some(ExcelError::Num)
    } else if s.eq_ignore_ascii_case("#N/A") {
        Some(ExcelError::Na)
    } else {
        None
    }
}

fn excel_error_rank(e: ExcelError) -> u8 {
    match e {
        ExcelError::Null => 0,
        ExcelError::Div0 => 7,
        ExcelError::Value => 15,
        ExcelError::Ref => 23,
        ExcelError::Name => 29,
        ExcelError::Num => 36,
        ExcelError::Na => 42,
        ExcelError::Spill => 43,
        ExcelError::Calc => 44,
    }
}

impl Criteria {
    pub(crate) fn from_db_value(v: &CellValue, date_1904: bool) -> Result<Self, ExcelError> {
        Self::parse_inner(v, true, date_1904)
    }

    pub(crate) fn from_value(v: &CellValue, date_1904: bool) -> Result<Self, ExcelError> {
        Self::parse_inner(v, false, date_1904)
    }

    fn parse_inner(
        v: &CellValue,
        db_prefix_text: bool,
        date_1904: bool,
    ) -> Result<Self, ExcelError> {
        match v {
            CellValue::Empty => Ok(Criteria::Number(CriteriaOp::Eq, 0.0, date_1904)),
            CellValue::Number(n) => Ok(Criteria::Number(CriteriaOp::Eq, *n, date_1904)),
            CellValue::Bool(b) => Ok(Criteria::Bool(CriteriaOp::Eq, *b)),
            CellValue::Error(e) => Ok(Criteria::Error(CriteriaOp::Eq, *e)),
            CellValue::Text(s) => {
                if super::excel_formula_xll_calc::excel_check_legacy_str_len_255(s).is_err() {
                    return Err(ExcelError::Value);
                }
                if s.is_empty() {
                    return Ok(Criteria::Empty);
                }
                let (op, rest) = if let Some(r) = s.strip_prefix(">=") {
                    (Some(CriteriaOp::Ge), r)
                } else if let Some(r) = s.strip_prefix("<=") {
                    (Some(CriteriaOp::Le), r)
                } else if let Some(r) = s.strip_prefix("<>") {
                    (Some(CriteriaOp::Ne), r)
                } else if let Some(r) = s.strip_prefix('>') {
                    (Some(CriteriaOp::Gt), r)
                } else if let Some(r) = s.strip_prefix('<') {
                    (Some(CriteriaOp::Lt), r)
                } else if let Some(r) = s.strip_prefix('=') {
                    (Some(CriteriaOp::Eq), r)
                } else {
                    (None, s.as_str())
                };

                if let Some(op) = op {
                    if rest.is_empty() {
                        return match op {
                            CriteriaOp::Eq => Ok(Criteria::EqEmpty),
                            CriteriaOp::Ne => Ok(Criteria::NeEmpty),
                            _ => Ok(Criteria::NeverMatch),
                        };
                    }
                    if let Some(err) = parse_exact_error_literal(rest) {
                        return Ok(Criteria::Error(op, err));
                    }
                    if let Some(num) =
                        super::excel_formula_xll_calc::excel_coerce_text_to_number(rest)
                    {
                        if num.is_finite() {
                            return Ok(Criteria::Number(op, num, date_1904));
                        }
                    }
                    if let Ok(Some((serial, _, _))) =
                        super::functions_db_info::parse_datetime_text_f64(rest, date_1904)
                    {
                        if serial.is_finite() {
                            return Ok(Criteria::Number(op, serial, date_1904));
                        }
                    }
                    if rest.eq_ignore_ascii_case("TRUE") {
                        return Ok(Criteria::Bool(op, true));
                    }
                    if rest.eq_ignore_ascii_case("FALSE") {
                        return Ok(Criteria::Bool(op, false));
                    }
                    Ok(Criteria::TextPattern(op, rest.to_string()))
                } else {
                    if let Some(err) = parse_exact_error_literal(rest) {
                        return Ok(Criteria::Error(CriteriaOp::Eq, err));
                    }
                    if !contains_wildcards(rest) {
                        if let Some(num) =
                            super::excel_formula_xll_calc::excel_coerce_text_to_number(rest)
                        {
                            if num.is_finite() {
                                return Ok(Criteria::Number(CriteriaOp::Eq, num, date_1904));
                            }
                        }
                        if let Ok(Some((serial, _, _))) =
                            super::functions_db_info::parse_datetime_text_f64(rest, date_1904)
                        {
                            if serial.is_finite() {
                                return Ok(Criteria::Number(CriteriaOp::Eq, serial, date_1904));
                            }
                        }
                        if rest.eq_ignore_ascii_case("TRUE") {
                            return Ok(Criteria::Bool(CriteriaOp::Eq, true));
                        }
                        if rest.eq_ignore_ascii_case("FALSE") {
                            return Ok(Criteria::Bool(CriteriaOp::Eq, false));
                        }
                        // P36-T16: Database (`D*`) criteria without `*`/`?` perform a literal
                        // case-insensitive prefix match WITHOUT unescaping `~`!
                        if db_prefix_text {
                            return Ok(Criteria::DbPrefixLiteral(rest.to_string()));
                        }
                    }
                    let pat = if db_prefix_text && !rest.ends_with('*') {
                        format!("{rest}*")
                    } else {
                        rest.to_string()
                    };
                    Ok(Criteria::TextPattern(CriteriaOp::Eq, pat))
                }
            }
        }
    }

    pub(crate) fn matches(&self, cell: &CellValue) -> bool {
        match self {
            Criteria::Empty => {
                matches!(cell, CellValue::Empty)
                    || matches!(cell, CellValue::Text(t) if t.is_empty())
            }
            Criteria::EqEmpty => matches!(cell, CellValue::Empty),
            Criteria::NeEmpty => !matches!(cell, CellValue::Empty),
            Criteria::NeverMatch => false,
            Criteria::Number(op, target, date_1904) => {
                let lhs_num = match cell {
                    CellValue::Number(n) => Some(*n),
                    CellValue::Text(t) if matches!(op, CriteriaOp::Eq) => {
                        // P36-T17: Excel 16 numeric equality criteria (`COUNTIF`/`SUMIF`/`*IFS`/`D*`)
                        // coerce parseable date-text cells in the active workbook epoch.
                        super::excel_formula_xll_calc::excel_coerce_text_to_number(t).or_else(
                            || {
                                super::functions_db_info::parse_datetime_text_f64(t, *date_1904)
                                    .ok()
                                    .flatten()
                                    .map(|(serial, _, _)| serial)
                                    .filter(|s| s.is_finite())
                            },
                        )
                    }
                    _ => None,
                };
                match op {
                    CriteriaOp::Eq => lhs_num.is_some_and(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            == Ordering::Equal
                    }),
                    CriteriaOp::Ne => lhs_num.is_none_or(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            != Ordering::Equal
                    }),
                    CriteriaOp::Gt => lhs_num.is_some_and(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            == Ordering::Greater
                    }),
                    CriteriaOp::Ge => lhs_num.is_some_and(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            != Ordering::Less
                    }),
                    CriteriaOp::Lt => lhs_num.is_some_and(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            == Ordering::Less
                    }),
                    CriteriaOp::Le => lhs_num.is_some_and(|n| {
                        super::excel_formula_xll_calc::excel_compare_f64(n, *target)
                            != Ordering::Greater
                    }),
                }
            }
            Criteria::Bool(op, target) => match cell {
                CellValue::Bool(b) => match op {
                    CriteriaOp::Eq => b == target,
                    CriteriaOp::Ne => b != target,
                    CriteriaOp::Gt => b > target,
                    CriteriaOp::Ge => b >= target,
                    CriteriaOp::Lt => b < target,
                    CriteriaOp::Le => b <= target,
                },
                _ => matches!(op, CriteriaOp::Ne),
            },
            Criteria::Error(op, target) => match cell {
                CellValue::Error(e) => {
                    let ord = excel_error_rank(*e).cmp(&excel_error_rank(*target));
                    match op {
                        CriteriaOp::Eq => ord == Ordering::Equal,
                        CriteriaOp::Ne => ord != Ordering::Equal,
                        CriteriaOp::Gt => ord == Ordering::Greater,
                        CriteriaOp::Ge => ord != Ordering::Less,
                        CriteriaOp::Lt => ord == Ordering::Less,
                        CriteriaOp::Le => ord != Ordering::Greater,
                    }
                }
                _ => matches!(op, CriteriaOp::Ne),
            },
            Criteria::TextPattern(op, pat) => match cell {
                CellValue::Text(s) => match op {
                    CriteriaOp::Eq => {
                        if contains_wildcards(pat) {
                            wildcard_match_ci(pat, s)
                        } else {
                            super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                                == Ordering::Equal
                        }
                    }
                    CriteriaOp::Ne => {
                        if contains_wildcards(pat) {
                            !wildcard_match_ci(pat, s)
                        } else {
                            super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                                != Ordering::Equal
                        }
                    }
                    CriteriaOp::Gt => {
                        super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                            == Ordering::Greater
                    }
                    CriteriaOp::Ge => {
                        super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                            != Ordering::Less
                    }
                    CriteriaOp::Lt => {
                        super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                            == Ordering::Less
                    }
                    CriteriaOp::Le => {
                        super::excel_formula_xll_calc::excel_compare_text_ci(s, pat)
                            != Ordering::Greater
                    }
                },
                _ => matches!(op, CriteriaOp::Ne),
            },
            Criteria::DbPrefixLiteral(prefix) => match cell {
                CellValue::Text(s) => {
                    let s_low: Vec<char> = s.chars().flat_map(char::to_lowercase).collect();
                    let p_low: Vec<char> = prefix.chars().flat_map(char::to_lowercase).collect();
                    s_low.starts_with(&p_low)
                }
                _ => false,
            },
        }
    }
}

fn contains_wildcards(s: &str) -> bool {
    s.contains('*') || s.contains('?')
}

fn fn_countif_area(area: SheetArea, crit: &Criteria, ctx: &EvalContext<'_>) -> CellValue {
    ctx.check_area_self_cycle(
        area.sheet_indices[0],
        area.min_row,
        area.max_row,
        area.min_col,
        area.max_col,
    );
    let ws = ctx.wb.sheet_by_index(area.sheet_indices[0]);
    let mut non_empty_total = 0u64;
    let mut non_empty_matches = 0u64;
    let _ = ws.visit_range_non_empty(
        area.min_row,
        area.max_row,
        area.min_col,
        area.max_col,
        |_, rec| {
            let v = ctx.wb.resolve_value(&rec.value);
            if !matches!(v, CellValue::Empty) {
                non_empty_total += 1;
                if crit.matches(&v) {
                    non_empty_matches += 1;
                }
            }
            ControlFlow::<()>::Continue(())
        },
    );

    let mut total_matches = non_empty_matches;
    if crit.matches(&CellValue::Empty) {
        let area_cells =
            (area.max_row - area.min_row + 1) as u64 * (area.max_col - area.min_col + 1) as u64;
        total_matches += area_cells.saturating_sub(non_empty_total);
    }
    CellValue::Number(total_matches as f64)
}

fn fn_countif(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let crit_val = eval_arg_scalar(args[1].as_ref(), ctx);
    let crit = match Criteria::from_value(&crit_val, ctx.date_1904()) {
        Ok(c) => c,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if let Some(expr) = args[0].as_ref() {
        if let EvalValue::RefArray { rows, cols, items } = eval_expr(expr, ctx) {
            let mut grid = Vec::with_capacity(rows);
            for r in 0..rows {
                let mut row = Vec::with_capacity(cols);
                for c in 0..cols {
                    let cell = match items.get(r * cols + c) {
                        Some(Ok(rv))
                            if rv.areas.len() == 1 && rv.areas[0].sheet_indices.len() == 1 =>
                        {
                            fn_countif_area(rv.areas[0].clone(), &crit, ctx)
                        }
                        Some(Err(e)) => CellValue::Error(*e),
                        _ => CellValue::Error(ExcelError::Value),
                    };
                    row.push(cell);
                }
                grid.push(row);
            }
            return EvalValue::Array(grid);
        }
    }
    let area = match single_sheet_area(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    EvalValue::Scalar(fn_countif_area(area, &crit, ctx))
}

fn fn_countifs(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return CellValue::Error(ExcelError::Value);
    }
    let pairs = match parse_criteria_pairs(args, ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let ref_area = &pairs[0].0;
    let rows = ref_area.max_row - ref_area.min_row + 1;
    let cols = ref_area.max_col - ref_area.min_col + 1;

    for (area, _) in &pairs[1..] {
        if (area.max_row - area.min_row + 1) != rows || (area.max_col - area.min_col + 1) != cols {
            return CellValue::Error(ExcelError::Value);
        }
    }
    for (area, _) in &pairs {
        ctx.check_area_self_cycle(
            area.sheet_indices[0],
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
        );
    }

    let all_match_empty = pairs.iter().all(|(_, c)| c.matches(&CellValue::Empty));
    if !all_match_empty {
        // Scan non-empty cells of the first pair that rejects Empty
        let Some(driver_idx) = pairs
            .iter()
            .position(|(_, c)| !c.matches(&CellValue::Empty))
        else {
            return CellValue::Number(0.0);
        };
        let (driver_area, _) = &pairs[driver_idx];
        let driver_ws = ctx.wb.sheet_by_index(driver_area.sheet_indices[0]);
        let mut count = 0u64;
        let _ = driver_ws.visit_range_non_empty(
            driver_area.min_row,
            driver_area.max_row,
            driver_area.min_col,
            driver_area.max_col,
            |coord, _| {
                let dr = coord.row - driver_area.min_row;
                let dc = coord.col - driver_area.min_col;
                if pairs.iter().all(|(a, c)| {
                    c.matches(&resolve_cell(
                        ctx,
                        a.sheet_indices[0],
                        a.min_row + dr,
                        a.min_col + dc,
                    ))
                }) {
                    count += 1;
                }
                ControlFlow::<()>::Continue(())
            },
        );
        return CellValue::Number(count as f64);
    }

    // All criteria match Empty: iterate sparse non-empty union of coords, add pure-empty remainder
    let mut visited_offsets = std::collections::BTreeSet::new();
    let mut matched = 0u64;
    for (area, _) in &pairs {
        let ws = ctx.wb.sheet_by_index(area.sheet_indices[0]);
        let _ = ws.visit_range_non_empty(
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
            |coord, _| {
                let dr = coord.row - area.min_row;
                let dc = coord.col - area.min_col;
                if visited_offsets.insert((dr, dc))
                    && pairs.iter().all(|(a, c)| {
                        c.matches(&resolve_cell(
                            ctx,
                            a.sheet_indices[0],
                            a.min_row + dr,
                            a.min_col + dc,
                        ))
                    })
                {
                    matched += 1;
                }
                ControlFlow::<()>::Continue(())
            },
        );
    }
    let total_cells = rows as u64 * cols as u64;
    matched += total_cells.saturating_sub(visited_offsets.len() as u64);
    CellValue::Number(matched as f64)
}

fn fn_sumif(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() == 2 {
        if let Some(expr) = args[0].as_ref() {
            if let EvalValue::RefArray { rows, cols, items } = eval_expr(expr, ctx) {
                let mut child_ctx = EvalContext {
                    wb: ctx.wb,
                    origin_sheet_idx: ctx.origin_sheet_idx,
                    origin_coord: ctx.origin_coord,
                    locals: ctx.locals.clone(),
                    omitted_locals: ctx.omitted_locals.clone(),
                    active_names: ctx.active_names.clone(),
                    current_defined_name_key: ctx.current_defined_name_key.clone(),
                    recursion_depth: ctx.recursion_depth,
                    override_cell: ctx.override_cell.clone(),
                    compiled_vba: ctx.compiled_vba,
                    self_cycle_tracker: ctx.self_cycle_tracker.clone(),
                    scc_members: ctx.scc_members.clone(),
                    active_circular_cells: ctx.active_circular_cells.clone(),
                    downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
                    scc_peer_reads: ctx.scc_peer_reads.clone(),
                };
                let key = "__refarr_0".to_string();
                child_ctx.omitted_locals.remove(&key);
                let child_args = [Some(Expr::Name(key.clone())), args[1].clone()];
                let mut grid = Vec::with_capacity(rows);
                for r in 0..rows {
                    let mut row = Vec::with_capacity(cols);
                    for c in 0..cols {
                        let cell = match items.get(r * cols + c) {
                            Some(Ok(rv)) => {
                                child_ctx
                                    .locals
                                    .insert(key.clone(), EvalValue::Ref(rv.clone()));
                                match sum_or_avg_if(&child_args, &child_ctx) {
                                    Ok((sum, _)) => CellValue::Number(normalize_zero(sum)),
                                    Err(e) => CellValue::Error(e),
                                }
                            }
                            Some(Err(e)) => CellValue::Error(*e),
                            None => CellValue::Error(ExcelError::Value),
                        };
                        row.push(cell);
                    }
                    grid.push(row);
                }
                return EvalValue::Array(grid);
            }
        }
    }
    EvalValue::Scalar(match sum_or_avg_if(args, ctx) {
        Ok((sum, _)) => CellValue::Number(normalize_zero(sum)),
        Err(e) => CellValue::Error(e),
    })
}

fn fn_averageif(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() == 2 {
        if let Some(expr) = args[0].as_ref() {
            if let EvalValue::RefArray { rows, cols, items } = eval_expr(expr, ctx) {
                let mut child_ctx = EvalContext {
                    wb: ctx.wb,
                    origin_sheet_idx: ctx.origin_sheet_idx,
                    origin_coord: ctx.origin_coord,
                    locals: ctx.locals.clone(),
                    omitted_locals: ctx.omitted_locals.clone(),
                    active_names: ctx.active_names.clone(),
                    current_defined_name_key: ctx.current_defined_name_key.clone(),
                    recursion_depth: ctx.recursion_depth,
                    override_cell: ctx.override_cell.clone(),
                    compiled_vba: ctx.compiled_vba,
                    self_cycle_tracker: ctx.self_cycle_tracker.clone(),
                    scc_members: ctx.scc_members.clone(),
                    active_circular_cells: ctx.active_circular_cells.clone(),
                    downstream_cycle_abort: ctx.downstream_cycle_abort.clone(),
                    scc_peer_reads: ctx.scc_peer_reads.clone(),
                };
                let key = "__refarr_0".to_string();
                child_ctx.omitted_locals.remove(&key);
                let child_args = [Some(Expr::Name(key.clone())), args[1].clone()];
                let mut grid = Vec::with_capacity(rows);
                for r in 0..rows {
                    let mut row = Vec::with_capacity(cols);
                    for c in 0..cols {
                        let cell = match items.get(r * cols + c) {
                            Some(Ok(rv)) => {
                                child_ctx
                                    .locals
                                    .insert(key.clone(), EvalValue::Ref(rv.clone()));
                                match sum_or_avg_if(&child_args, &child_ctx) {
                                    Ok((_, 0)) => CellValue::Error(ExcelError::Div0),
                                    Ok((sum, count)) => {
                                        match super::excel_formula_xll_calc::excel_div_f64(
                                            sum,
                                            count as f64,
                                        ) {
                                            Ok(v) if v.is_finite() => {
                                                CellValue::Number(normalize_zero(v))
                                            }
                                            _ => CellValue::Error(ExcelError::Num),
                                        }
                                    }
                                    Err(e) => CellValue::Error(e),
                                }
                            }
                            Some(Err(e)) => CellValue::Error(*e),
                            None => CellValue::Error(ExcelError::Value),
                        };
                        row.push(cell);
                    }
                    grid.push(row);
                }
                return EvalValue::Array(grid);
            }
        }
    }
    EvalValue::Scalar(match sum_or_avg_if(args, ctx) {
        Ok((sum, count)) => {
            if count == 0 {
                CellValue::Error(ExcelError::Div0)
            } else {
                match super::excel_formula_xll_calc::excel_div_f64(sum, count as f64) {
                    Ok(v) if v.is_finite() => CellValue::Number(normalize_zero(v)),
                    _ => CellValue::Error(ExcelError::Num),
                }
            }
        }
        Err(e) => CellValue::Error(e),
    })
}

fn sum_or_avg_if(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<(f64, u64), ExcelError> {
    if args.len() < 2 || args.len() > 3 {
        return Err(ExcelError::Value);
    }
    let crit_area = single_sheet_area(args[0].as_ref(), ctx)?;
    let crit_val = eval_arg_scalar(args[1].as_ref(), ctx);
    let crit = Criteria::from_value(&crit_val, ctx.date_1904())?;

    let sum_area = if args.len() == 3 && args[2].is_some() {
        let sa = single_sheet_area(args[2].as_ref(), ctx)?;
        let rows = crit_area.max_row - crit_area.min_row;
        let cols = crit_area.max_col - crit_area.min_col;
        SheetArea {
            sheet_indices: sa.sheet_indices,
            missing_sheet_key: sa.missing_sheet_key,
            min_row: sa.min_row,
            max_row: sa.min_row.saturating_add(rows).min(MAX_ROWS - 1),
            min_col: sa.min_col,
            max_col: sa.min_col.saturating_add(cols).min(MAX_COLS - 1),
        }
    } else {
        crit_area.clone()
    };

    ctx.check_area_self_cycle(
        crit_area.sheet_indices[0],
        crit_area.min_row,
        crit_area.max_row,
        crit_area.min_col,
        crit_area.max_col,
    );
    ctx.check_area_self_cycle(
        sum_area.sheet_indices[0],
        sum_area.min_row,
        sum_area.max_row,
        sum_area.min_col,
        sum_area.max_col,
    );
    let sum_ws = ctx.wb.sheet_by_index(sum_area.sheet_indices[0]);
    let mut sum = 0.0;
    let mut count = 0u64;
    let flow = sum_ws.visit_range_non_empty(
        sum_area.min_row,
        sum_area.max_row,
        sum_area.min_col,
        sum_area.max_col,
        |coord, rec| {
            let dr = coord.row - sum_area.min_row;
            let dc = coord.col - sum_area.min_col;
            let crit_cell = resolve_cell(
                ctx,
                crit_area.sheet_indices[0],
                crit_area.min_row + dr,
                crit_area.min_col + dc,
            );
            if crit.matches(&crit_cell) {
                match ctx.wb.resolve_value(&rec.value) {
                    CellValue::Number(n) => {
                        sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
                        count += 1;
                    }
                    CellValue::Error(e) => return ControlFlow::Break(e),
                    _ => {}
                }
            }
            ControlFlow::Continue(())
        },
    );
    if let ControlFlow::Break(e) = flow {
        return Err(e);
    }
    if !sum.is_finite() {
        return Err(ExcelError::Num);
    }

    Ok((sum, count))
}

fn fn_sumifs(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len().is_multiple_of(2) {
        return CellValue::Error(ExcelError::Value);
    }
    let sum_area = match single_sheet_area(args[0].as_ref(), ctx) {
        Ok(a) => a,
        Err(e) => return CellValue::Error(e),
    };
    let pairs = match parse_criteria_pairs(&args[1..], ctx) {
        Ok(p) => p,
        Err(e) => return CellValue::Error(e),
    };
    let rows = sum_area.max_row - sum_area.min_row + 1;
    let cols = sum_area.max_col - sum_area.min_col + 1;
    for (area, _) in &pairs {
        if (area.max_row - area.min_row + 1) != rows || (area.max_col - area.min_col + 1) != cols {
            return CellValue::Error(ExcelError::Value);
        }
    }

    ctx.check_area_self_cycle(
        sum_area.sheet_indices[0],
        sum_area.min_row,
        sum_area.max_row,
        sum_area.min_col,
        sum_area.max_col,
    );
    for (area, _) in &pairs {
        ctx.check_area_self_cycle(
            area.sheet_indices[0],
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
        );
    }
    let sum_ws = ctx.wb.sheet_by_index(sum_area.sheet_indices[0]);
    let mut sum = 0.0;
    let flow = sum_ws.visit_range_non_empty(
        sum_area.min_row,
        sum_area.max_row,
        sum_area.min_col,
        sum_area.max_col,
        |coord, rec| {
            let val = ctx.wb.resolve_value(&rec.value);
            if matches!(val, CellValue::Number(_) | CellValue::Error(_)) {
                let dr = coord.row - sum_area.min_row;
                let dc = coord.col - sum_area.min_col;
                if pairs.iter().all(|(a, c)| {
                    c.matches(&resolve_cell(
                        ctx,
                        a.sheet_indices[0],
                        a.min_row + dr,
                        a.min_col + dc,
                    ))
                }) {
                    match val {
                        CellValue::Number(n) => {
                            sum = super::excel_formula_xll_calc::excel_add_f64_x87(sum, n);
                        }
                        CellValue::Error(e) => return ControlFlow::Break(e),
                        _ => {}
                    }
                }
            }
            ControlFlow::Continue(())
        },
    );
    if let ControlFlow::Break(e) = flow {
        return CellValue::Error(e);
    }
    if !sum.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    CellValue::Number(normalize_zero(sum))
}

pub(crate) fn parse_criteria_pairs(
    args: &[Option<Expr>],
    ctx: &EvalContext<'_>,
) -> Result<Vec<(SheetArea, Criteria)>, ExcelError> {
    let (chunks, _) = args.as_chunks::<2>();
    let mut pairs = Vec::with_capacity(chunks.len());
    for chunk in chunks {
        let area = single_sheet_area(chunk[0].as_ref(), ctx)?;
        let crit_val = eval_arg_scalar(chunk[1].as_ref(), ctx);
        let crit = Criteria::from_value(&crit_val, ctx.date_1904())?;
        pairs.push((area, crit));
    }
    Ok(pairs)
}

// ============================================================================
// Logic Functions
// ============================================================================

fn fn_if(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let cond_ev = match args[0].as_ref() {
        Some(expr) => eval_expr(expr, ctx),
        None => EvalValue::Scalar(CellValue::Empty),
    };
    if !eval_value_triggers_branch_lift(&cond_ev) {
        let cond_scalar = eval_value_to_scalar(cond_ev, ctx);
        let cond = match coerce_to_bool(&cond_scalar) {
            Ok(b) => b,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        };
        return if cond {
            match args[1].as_ref() {
                Some(expr) => eval_expr(expr, ctx),
                None => EvalValue::Missing,
            }
        } else if args.len() == 3 {
            match args[2].as_ref() {
                Some(expr) => eval_expr(expr, ctx),
                None => EvalValue::Missing,
            }
        } else {
            EvalValue::Scalar(CellValue::Bool(false))
        };
    }

    let cond_grid = match eval_value_to_lift_grid(cond_ev, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let then_ev = match args[1].as_ref() {
        Some(expr) => eval_expr(expr, ctx),
        None => EvalValue::Scalar(CellValue::Empty),
    };
    let else_ev = if args.len() == 3 {
        match args[2].as_ref() {
            Some(expr) => eval_expr(expr, ctx),
            None => EvalValue::Scalar(CellValue::Empty),
        }
    } else {
        EvalValue::Scalar(CellValue::Bool(false))
    };
    let then_grid = match eval_value_to_lift_grid(then_ev, ctx) {
        Ok(g) => g,
        Err(e) => vec![vec![CellValue::Error(e)]],
    };
    let else_grid = match eval_value_to_lift_grid(else_ev, ctx) {
        Ok(g) => g,
        Err(e) => vec![vec![CellValue::Error(e)]],
    };

    let out_r = cond_grid.len().max(then_grid.len()).max(else_grid.len());
    let out_c = cond_grid[0]
        .len()
        .max(then_grid[0].len())
        .max(else_grid[0].len());
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    let mut out = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row_out = Vec::with_capacity(out_c);
        for c in 0..out_c {
            let cv = broadcast_grid_cell(&cond_grid, r, c);
            let cell = match coerce_to_bool(cv) {
                Ok(true) => match broadcast_grid_cell(&then_grid, r, c) {
                    CellValue::Empty => CellValue::Number(0.0),
                    other => other.clone(),
                },
                Ok(false) => match broadcast_grid_cell(&else_grid, r, c) {
                    CellValue::Empty => CellValue::Number(0.0),
                    other => other.clone(),
                },
                Err(e) => CellValue::Error(e),
            };
            row_out.push(cell);
        }
        out.push(row_out);
    }
    EvalValue::Array(out)
}

fn fn_ifs(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || !args.len().is_multiple_of(2) {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (pairs, _) = args.as_chunks::<2>();
    for (start_idx, pair) in pairs.iter().enumerate() {
        let cond_ev = match pair[0].as_ref() {
            Some(expr) => eval_expr(expr, ctx),
            None => EvalValue::Scalar(CellValue::Empty),
        };
        if !eval_value_triggers_branch_lift(&cond_ev) {
            let cond_scalar = eval_value_to_scalar(cond_ev, ctx);
            let cond = match coerce_to_bool(&cond_scalar) {
                Ok(b) => b,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
            if cond {
                return match pair[1].as_ref() {
                    Some(expr) => match eval_expr(expr, ctx) {
                        EvalValue::Missing => EvalValue::Scalar(CellValue::Empty),
                        other => other,
                    },
                    None => EvalValue::Scalar(CellValue::Number(0.0)),
                };
            }
            continue;
        }

        let mut cond_grids = Vec::with_capacity(pairs.len() - start_idx);
        let mut val_grids = Vec::with_capacity(pairs.len() - start_idx);
        let mut out_r = 1usize;
        let mut out_c = 1usize;
        for (offset, p) in pairs[start_idx..].iter().enumerate() {
            let ce = if offset == 0 {
                cond_ev.clone()
            } else {
                match p[0].as_ref() {
                    Some(expr) => eval_expr(expr, ctx),
                    None => EvalValue::Scalar(CellValue::Empty),
                }
            };
            let cg = match eval_value_to_lift_grid(ce, ctx) {
                Ok(g) => g,
                Err(e) => vec![vec![CellValue::Error(e)]],
            };
            let ve = match p[1].as_ref() {
                Some(expr) => eval_expr(expr, ctx),
                None => EvalValue::Scalar(CellValue::Number(0.0)),
            };
            let vg = match eval_value_to_lift_grid(ve, ctx) {
                Ok(g) => g,
                Err(e) => vec![vec![CellValue::Error(e)]],
            };
            out_r = out_r.max(cg.len()).max(vg.len());
            out_c = out_c.max(cg[0].len()).max(vg[0].len());
            cond_grids.push(cg);
            val_grids.push(vg);
        }
        if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
        }
        let mut out = Vec::with_capacity(out_r);
        for r in 0..out_r {
            let mut row_out = Vec::with_capacity(out_c);
            for c in 0..out_c {
                let mut picked = CellValue::Error(ExcelError::Na);
                for (cg, vg) in cond_grids.iter().zip(&val_grids) {
                    let cv = broadcast_grid_cell(cg, r, c);
                    match coerce_to_bool(cv) {
                        Ok(true) => {
                            picked = match broadcast_grid_cell(vg, r, c) {
                                CellValue::Empty => CellValue::Number(0.0),
                                other => other.clone(),
                            };
                            break;
                        }
                        Ok(false) => {}
                        Err(e) => {
                            picked = CellValue::Error(e);
                            break;
                        }
                    }
                }
                row_out.push(picked);
            }
            out.push(row_out);
        }
        return EvalValue::Array(out);
    }
    EvalValue::Scalar(CellValue::Error(ExcelError::Na))
}

fn eval_if_err_kind(args: &[Option<Expr>], ctx: &EvalContext<'_>, only_na: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let matches_err = |v: &CellValue| -> bool {
        if only_na {
            matches!(v, CellValue::Error(ExcelError::Na))
        } else {
            matches!(v, CellValue::Error(_))
        }
    };
    let deref_if_err_val = |v: EvalValue| -> EvalValue {
        match v {
            EvalValue::Ref(r) => {
                if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
                }
                if r.areas.len() != 1 {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                let a = &r.areas[0];
                if a.sheet_indices.is_empty() {
                    if a.min_row == a.max_row && a.min_col == a.max_col {
                        EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
                    } else {
                        match super::eval::materialize_sheet_area(a, ctx) {
                            Ok(grid) => EvalValue::Array(grid),
                            Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                        }
                    }
                } else if a.min_row == a.max_row && a.min_col == a.max_col {
                    EvalValue::Scalar(ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col))
                } else {
                    match super::eval::materialize_sheet_area(a, ctx) {
                        Ok(grid) => EvalValue::Array(grid),
                        Err(e) => EvalValue::Scalar(CellValue::Error(e)),
                    }
                }
            }
            EvalValue::RefArray { rows, cols, items } => {
                EvalValue::Array(super::eval::ref_array_to_error_grid(rows, cols, &items))
            }
            other => other,
        }
    };
    let eval_fallback = || match args[1].as_ref() {
        Some(expr) => deref_if_err_val(eval_expr(expr, ctx)),
        None => EvalValue::Missing,
    };

    let Some(first_expr) = args[0].as_ref() else {
        return EvalValue::Missing;
    };
    let primary = eval_expr(first_expr, ctx);

    let arr = match primary {
        EvalValue::Missing => return EvalValue::Missing,
        EvalValue::Scalar(ref v) => {
            return if matches_err(v) {
                eval_fallback()
            } else {
                primary
            };
        }
        EvalValue::Lambda(_) => {
            return if only_na { primary } else { eval_fallback() };
        }
        EvalValue::RefArray { rows, cols, items } => {
            super::eval::ref_array_to_error_grid(rows, cols, &items)
        }
        EvalValue::Ref(ref r) => {
            if r.areas.iter().any(|a| a.sheet_indices.len() > 1) {
                return if only_na {
                    EvalValue::Scalar(CellValue::Error(ExcelError::Ref))
                } else {
                    eval_fallback()
                };
            }
            if r.areas.len() != 1 {
                return if only_na {
                    EvalValue::Scalar(CellValue::Error(ExcelError::Value))
                } else {
                    eval_fallback()
                };
            }
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                let scalar = if a.sheet_indices.is_empty() {
                    CellValue::Error(ExcelError::Ref)
                } else {
                    ctx.get_cell_value(a.sheet_indices[0], a.min_row, a.min_col)
                };
                return if matches_err(&scalar) {
                    eval_fallback()
                } else {
                    EvalValue::Scalar(scalar)
                };
            }
            match super::eval::materialize_sheet_area(a, ctx) {
                Ok(grid) => grid,
                Err(e) => {
                    let err_val = CellValue::Error(e);
                    return if matches_err(&err_val) {
                        eval_fallback()
                    } else {
                        EvalValue::Scalar(err_val)
                    };
                }
            }
        }
        EvalValue::Array(grid) => grid,
    };

    let fb_eval = eval_fallback();
    let fb_arr: Vec<Vec<CellValue>> = match eval_value_to_lift_grid(fb_eval, ctx) {
        Ok(g) => g,
        Err(e) => vec![vec![CellValue::Error(e)]],
    };

    let r1 = arr.len();
    let c1 = arr[0].len();
    let r2 = fb_arr.len();
    let c2 = fb_arr[0].len();
    let out_r = r1.max(r2);
    let out_c = c1.max(c2);
    if (out_r as u64) * (out_c as u64) > super::eval::MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    let mut out = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row_out = Vec::with_capacity(out_c);
        for c in 0..out_c {
            let v = broadcast_grid_cell(&arr, r, c);
            let picked = if matches_err(v) {
                broadcast_grid_cell(&fb_arr, r, c)
            } else {
                v
            };
            row_out.push(match picked {
                CellValue::Empty => CellValue::Number(0.0),
                other => other.clone(),
            });
        }
        out.push(row_out);
    }
    EvalValue::Array(out)
}

fn fn_iferror(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    eval_if_err_kind(args, ctx, false)
}

fn fn_ifna(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    eval_if_err_kind(args, ctx, true)
}

fn fn_switch(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 3 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let target_ev = match args[0].as_ref() {
        Some(expr) => eval_expr(expr, ctx),
        None => EvalValue::Scalar(CellValue::Empty),
    };
    let rest = &args[1..];
    let pair_count = rest.len() / 2;
    let mut pre_cands: Vec<EvalValue> = Vec::new();
    let mut enter_lifted = eval_value_triggers_branch_lift(&target_ev);

    if !enter_lifted {
        let target = eval_value_to_scalar(target_ev.clone(), ctx);
        if let CellValue::Error(e) = target {
            return EvalValue::Scalar(CellValue::Error(e));
        }
        for idx in 0..pair_count {
            let cand_ev = match rest[idx * 2].as_ref() {
                Some(expr) => eval_expr(expr, ctx),
                None => EvalValue::Scalar(CellValue::Empty),
            };
            if eval_value_triggers_branch_lift(&cand_ev) {
                pre_cands.push(cand_ev);
                enter_lifted = true;
                break;
            }
            let candidate = eval_value_to_scalar(cand_ev.clone(), ctx);
            // Exact EXCEL.EXE `0x01480ac2` (`SWITCH`): errors in match values propagate immediately.
            if let CellValue::Error(e) = candidate {
                return EvalValue::Scalar(CellValue::Error(e));
            }
            if matches!(excel_compare(&target, &candidate), Ok(Ordering::Equal)) {
                return match rest[idx * 2 + 1].as_ref() {
                    Some(expr) => match eval_expr(expr, ctx) {
                        EvalValue::Missing => EvalValue::Scalar(CellValue::Empty),
                        other => other,
                    },
                    None => EvalValue::Scalar(CellValue::Number(0.0)),
                };
            }
            pre_cands.push(cand_ev);
        }
        if !enter_lifted {
            return if rest.len() % 2 == 1 {
                match rest.last().and_then(|opt| opt.as_ref()) {
                    Some(expr) => match eval_expr(expr, ctx) {
                        EvalValue::Missing => EvalValue::Scalar(CellValue::Empty),
                        other => other,
                    },
                    None => EvalValue::Scalar(CellValue::Number(0.0)),
                }
            } else {
                EvalValue::Scalar(CellValue::Error(ExcelError::Na))
            };
        }
    }

    let target_grid = match eval_value_to_lift_grid(target_ev, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut cand_grids = Vec::with_capacity(pair_count);
    let mut val_grids = Vec::with_capacity(pair_count);
    let mut out_r = target_grid.len();
    let mut out_c = target_grid[0].len();
    let mut pre_iter = pre_cands.into_iter();
    for idx in 0..pair_count {
        let ce = match pre_iter.next() {
            Some(v) => v,
            None => match rest[idx * 2].as_ref() {
                Some(expr) => eval_expr(expr, ctx),
                None => EvalValue::Scalar(CellValue::Empty),
            },
        };
        let cg = match eval_value_to_lift_grid(ce, ctx) {
            Ok(g) => g,
            Err(e) => vec![vec![CellValue::Error(e)]],
        };
        let ve = match rest[idx * 2 + 1].as_ref() {
            Some(expr) => eval_expr(expr, ctx),
            None => EvalValue::Scalar(CellValue::Number(0.0)),
        };
        let vg = match eval_value_to_lift_grid(ve, ctx) {
            Ok(g) => g,
            Err(e) => vec![vec![CellValue::Error(e)]],
        };
        out_r = out_r.max(cg.len()).max(vg.len());
        out_c = out_c.max(cg[0].len()).max(vg[0].len());
        cand_grids.push(cg);
        val_grids.push(vg);
    }
    let default_grid = if rest.len() % 2 == 1 {
        let de = match rest.last().and_then(|opt| opt.as_ref()) {
            Some(expr) => eval_expr(expr, ctx),
            None => EvalValue::Scalar(CellValue::Number(0.0)),
        };
        let dg = match eval_value_to_lift_grid(de, ctx) {
            Ok(g) => g,
            Err(e) => vec![vec![CellValue::Error(e)]],
        };
        out_r = out_r.max(dg.len());
        out_c = out_c.max(dg[0].len());
        Some(dg)
    } else {
        None
    };
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    let mut out = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row_out = Vec::with_capacity(out_c);
        for c in 0..out_c {
            let tv = broadcast_grid_cell(&target_grid, r, c);
            if let CellValue::Error(e) = tv {
                row_out.push(CellValue::Error(*e));
                continue;
            }
            let mut matched = None;
            for (cg, vg) in cand_grids.iter().zip(&val_grids) {
                let cv = broadcast_grid_cell(cg, r, c);
                if let CellValue::Error(e) = cv {
                    matched = Some(CellValue::Error(*e));
                    break;
                }
                if matches!(excel_compare(tv, cv), Ok(Ordering::Equal)) {
                    matched = Some(match broadcast_grid_cell(vg, r, c) {
                        CellValue::Empty => CellValue::Number(0.0),
                        other => other.clone(),
                    });
                    break;
                }
            }
            let cell = match matched {
                Some(v) => v,
                None => match &default_grid {
                    Some(dg) => match broadcast_grid_cell(dg, r, c) {
                        CellValue::Empty => CellValue::Number(0.0),
                        other => other.clone(),
                    },
                    None => CellValue::Error(ExcelError::Na),
                },
            };
            row_out.push(cell);
        }
        out.push(row_out);
    }
    EvalValue::Array(out)
}

#[derive(Clone, Copy)]
enum LogicOp {
    And,
    Or,
    Xor,
}

fn fn_and_or(args: &[Option<Expr>], ctx: &EvalContext<'_>, op: LogicOp) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut any_logical = false;
    let mut acc = match op {
        LogicOp::And => true,
        LogicOp::Or | LogicOp::Xor => false,
    };

    for arg in args {
        // Exact EXCEL.EXE `0x00b1e9f5` (`AND`/`OR`/`XOR`): omitted comma slots evaluate as `0`/`FALSE`.
        let Some(expr) = arg else {
            any_logical = true;
            match op {
                LogicOp::And => acc &= false,
                LogicOp::Or => acc |= false,
                LogicOp::Xor => acc ^= false,
            }
            continue;
        };
        match eval_expr(expr, ctx) {
            EvalValue::Missing => continue,
            EvalValue::Scalar(v) => match v {
                CellValue::Empty => continue,
                CellValue::Error(e) => return CellValue::Error(e),
                CellValue::Bool(b) => {
                    any_logical = true;
                    match op {
                        LogicOp::And => acc &= b,
                        LogicOp::Or => acc |= b,
                        LogicOp::Xor => acc ^= b,
                    }
                }
                CellValue::Number(n) => {
                    any_logical = true;
                    let b = n != 0.0;
                    match op {
                        LogicOp::And => acc &= b,
                        LogicOp::Or => acc |= b,
                        LogicOp::Xor => acc ^= b,
                    }
                }
                CellValue::Text(ref s) => {
                    // Exact EXCEL.EXE `0x00b1e9f5` / `0x00b1e87c` / `0x00b1eb6b`:
                    // direct scalar `"TRUE"`/`"FALSE"` (case-insensitive, NO spaces) contributes;
                    // any other direct text is ignored (returning `#VALUE!` only if zero logical
                    // values remain across all arguments).
                    let opt_b = if s.eq_ignore_ascii_case("TRUE") {
                        Some(true)
                    } else if s.eq_ignore_ascii_case("FALSE") {
                        Some(false)
                    } else {
                        None
                    };
                    if let Some(b) = opt_b {
                        any_logical = true;
                        match op {
                            LogicOp::And => acc &= b,
                            LogicOp::Or => acc |= b,
                            LogicOp::Xor => acc ^= b,
                        }
                    }
                }
            },
            EvalValue::Ref(r) => {
                for area in r.areas {
                    if area.sheet_indices.is_empty() {
                        return CellValue::Error(ExcelError::Ref);
                    }
                    for &s_idx in &area.sheet_indices {
                        let ws = ctx.wb.sheet_by_index(s_idx);
                        let flow = ws.visit_range_non_empty(
                            area.min_row,
                            area.max_row,
                            area.min_col,
                            area.max_col,
                            |_, rec| {
                                match ctx.wb.resolve_value(&rec.value) {
                                    CellValue::Bool(b) => {
                                        any_logical = true;
                                        match op {
                                            LogicOp::And => acc &= b,
                                            LogicOp::Or => acc |= b,
                                            LogicOp::Xor => acc ^= b,
                                        }
                                    }
                                    CellValue::Number(n) => {
                                        any_logical = true;
                                        let b = n != 0.0;
                                        match op {
                                            LogicOp::And => acc &= b,
                                            LogicOp::Or => acc |= b,
                                            LogicOp::Xor => acc ^= b,
                                        }
                                    }
                                    CellValue::Error(e) => return ControlFlow::Break(e),
                                    _ => {}
                                }
                                ControlFlow::Continue(())
                            },
                        );
                        if let ControlFlow::Break(e) = flow {
                            return CellValue::Error(e);
                        }
                    }
                }
            }
            EvalValue::Array(rows) => {
                for row in rows {
                    for cell in row {
                        match cell {
                            CellValue::Bool(b) => {
                                any_logical = true;
                                match op {
                                    LogicOp::And => acc &= b,
                                    LogicOp::Or => acc |= b,
                                    LogicOp::Xor => acc ^= b,
                                }
                            }
                            CellValue::Number(n) => {
                                any_logical = true;
                                let b = n != 0.0;
                                match op {
                                    LogicOp::And => acc &= b,
                                    LogicOp::Or => acc |= b,
                                    LogicOp::Xor => acc ^= b,
                                }
                            }
                            CellValue::Error(e) => return CellValue::Error(e),
                            _ => {}
                        }
                    }
                }
            }
            EvalValue::RefArray { .. } => {
                return CellValue::Error(ExcelError::Na);
            }
            EvalValue::Lambda(_) => {
                return CellValue::Error(ExcelError::Value);
            }
        }
    }

    if !any_logical {
        CellValue::Error(ExcelError::Value)
    } else {
        CellValue::Bool(acc)
    }
}

fn fn_not(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_bool(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(b) => CellValue::Bool(!b),
        Err(e) => CellValue::Error(e),
    }
}

// ============================================================================
// Lookup & Reference Functions
// ============================================================================

fn lookup_exact_match(needle: &CellValue, candidate: &CellValue) -> bool {
    match (needle, candidate) {
        (CellValue::Text(pat), CellValue::Text(s)) => wildcard_match_ci(pat, s),
        (CellValue::Number(a), CellValue::Number(b)) => *a == *b,
        (CellValue::Bool(a), CellValue::Bool(b)) => a == b,
        (CellValue::Empty, CellValue::Number(n)) => *n == 0.0,
        _ => false,
    }
}

pub(crate) fn excel_approx_binary_search_with<F>(
    len: usize,
    get: F,
    needle: &CellValue,
    descending: bool,
) -> Option<usize>
where
    F: Fn(usize) -> CellValue,
{
    excel_approx_binary_search_sparse(len, None, get, needle, descending)
}

/// P58-T08 & P59-T06 (`EXCEL.EXE 20468` `0x00b224fd..0x00b25236`):
/// Exact Excel 16 approximate search for `MATCH(..., 1|-1)`, `LOOKUP`, `VLOOKUP(..., TRUE)`, and
/// `HLOOKUP(..., TRUE)`.
/// - When `descending == false` (`0x00b24b4a..0x00b24f03`):
///   1. Binary-searches full `raw_len` without truncating sparse trailing blanks (`P59-T06B`);
///      optional `non_empty_offsets` accelerates right/left blank-skipping in O(log M).
///   2. On wrong-type/blank at `probe = mid` (outside `exact_hit_mode`), scans RIGHT `mid+1..=hi`
///      for the first same-type cell; if none exists, sets `hi = mid - 1` (`0x00b24e41..0x00b24e62`).
///   3. On `Ordering::Equal` at `probe`, enters `exact_hit_mode` (`0x00b24e64..0x00b24e96`) and
///      advances linearly `probe + 1, probe + 2, ...` ONLY while consecutive elements compare
///      `Ordering::Equal`; the first non-equal / wrong-type / blank cell terminates and returns
///      the last contiguous exact match (`0x00b24ed0..0x00b24efb`, `P59-T06A`).
///   4. When `lo > hi` after `Ordering::Greater` (outside `exact_hit_mode`), steps left from
///      `probe - 1` down to `0` (`0x00b24ede..0x00b24ef6`) returning the first same-type element
///      `<= needle` (or `None` -> `#N/A`).
/// - When `descending == true` (`0x00b24f08..0x00b25236`): left-to-right linear scan returning the
///   first exact match or breaking on the first `< needle`.
pub(crate) fn excel_approx_binary_search_sparse<F>(
    len: usize,
    non_empty_offsets: Option<&[usize]>,
    get: F,
    needle: &CellValue,
    descending: bool,
) -> Option<usize>
where
    F: Fn(usize) -> CellValue,
{
    if len == 0 {
        return None;
    }
    let cmp_same_type = |cand: &CellValue| -> Option<Ordering> {
        match (cand, needle) {
            (CellValue::Number(x), CellValue::Number(y)) => x.partial_cmp(y),
            (CellValue::Text(x), CellValue::Text(y)) => {
                Some(super::excel_formula_xll_calc::excel_compare_text_ci(x, y))
            }
            (CellValue::Bool(x), CellValue::Bool(y)) => Some(x.cmp(y)),
            _ => None,
        }
    };
    if descending {
        // P58-T08 (`EXCEL.EXE 20468` `rgfn[64] 0x02cc9268` `ev_55c12131d4c126b7cb598fef37c1da40ea4a09f20dc93d1384054c78c0974f3f`,
        // `0x00b224fd`/`0x00b225c3` `ev_303759e182f8bf6809f69d227277f5808049508c78624737cfe13c3e751008e3`
        // -> `0x00b23ab6` `ev_4c334ca914925939d23f3960d347a237e03a80b58819173280ebeae0f0722377`
        // -> `0x00b24f08` `ev_6bd904357df3905ceed75e902f379419f5b133f3252f79ae8f6c9a3ca8b719d7`
        // -> `0x00b25236` `ev_4d08ad325f623ba76e3e04b0de2949b337585eb9a880e38b4561a6505d881a09`):
        // `MATCH(..., -1)` runs a left-to-right linear scan over non-empty cells: skip non-matching
        // types, return first exact match immediately, break on first `< needle`.
        let mut best: Option<usize> = None;
        if let Some(offsets) = non_empty_offsets {
            for &i in offsets {
                if i >= len {
                    break;
                }
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    match ord {
                        Ordering::Equal => return Some(i),
                        Ordering::Greater => best = Some(i),
                        Ordering::Less => break,
                    }
                }
            }
        } else {
            for i in 0..len {
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    match ord {
                        Ordering::Equal => return Some(i),
                        Ordering::Greater => best = Some(i),
                        Ordering::Less => break,
                    }
                }
            }
        }
        return best;
    }

    let find_right_same_type = |start: usize, end: usize| -> Option<(usize, Ordering)> {
        if start > end {
            return None;
        }
        if let Some(offsets) = non_empty_offsets {
            let pos = offsets.partition_point(|&x| x < start);
            for &i in &offsets[pos..] {
                if i > end {
                    break;
                }
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    return Some((i, ord));
                }
            }
            None
        } else {
            for i in start..=end {
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    return Some((i, ord));
                }
            }
            None
        }
    };

    let find_left_same_type = |upper: usize| -> Option<(usize, Ordering)> {
        if let Some(offsets) = non_empty_offsets {
            let pos = offsets.partition_point(|&x| x <= upper);
            for &i in offsets[..pos].iter().rev() {
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    return Some((i, ord));
                }
            }
            None
        } else {
            for i in (0..=upper).rev() {
                let v = get(i);
                if let Some(ord) = cmp_same_type(&v) {
                    return Some((i, ord));
                }
            }
            None
        }
    };

    // P59-T06A (`EXCEL.EXE 20468` `0x00b24b00..0x00b24f08`:
    // `ev_77c3f1c05f0ffc5810c12ef0686e11c9a16233fec2e8178614078e5ae3ac9e4a`,
    // `ev_5cc5f080379c782c5a42dae83396e4a85870010965b3e30fa6221e8afa705cab`,
    // `ev_819e074b4701e3d484035d2a8f1cf48aa83b546cd3ad9f6cb395b4fe79050ea4`):
    // Ascending binary search for MATCH(...,1)/LOOKUP/VLOOKUP(...,TRUE)/HLOOKUP(...,TRUE):
    // right-scan on blank/wrong-type at `mid`, linear right-scan `exact_hit_mode` on `Equal`,
    // and step-left recovery on `Greater` when `lo > hi`.
    let mut lo: isize = 0;
    let mut hi: isize = (len - 1) as isize;
    let mut probe: isize = (lo + hi) / 2;
    let mut exact_hit_mode = false;

    loop {
        let p_u = probe as usize;
        let v = get(p_u);
        let (eff_p, ord) = if let Some(o) = cmp_same_type(&v) {
            (probe, o)
        } else if exact_hit_mode {
            // `0x00b24e64..0x00b24efb`: in exact-hit right-scan mode, any wrong-type/blank
            // terminates and returns `probe - 1` (the last contiguous exact match).
            return probe
                .checked_sub(1)
                .and_then(|idx| usize::try_from(idx).ok());
        } else if lo == hi {
            // Step-left recovery (`0x00b24ede..0x00b24ef6`): jump left directly to the nearest
            // preceding same-type cell in O(log M) for sparse ranges, updating `lo = hi = prev_idx`
            // to match Excel's per-step `[ebp-0x220] = [ebp-0x224] = eax` invariant.
            if p_u == 0 {
                return None;
            }
            let (prev_idx, prev_ord) = find_left_same_type(p_u - 1)?;
            lo = prev_idx as isize;
            hi = prev_idx as isize;
            (prev_idx as isize, prev_ord)
        } else if let Some((right_idx, right_ord)) = find_right_same_type(p_u + 1, hi as usize) {
            (right_idx as isize, right_ord)
        } else {
            // `0x00b24e41..0x00b24e62`: no same-type cell in `mid..=hi` -> set `probe = (lo+hi)/2`
            // and treat as `Greater` (`hi = probe - 1`).
            ((lo + hi) / 2, Ordering::Greater)
        };

        probe = eff_p;
        match ord {
            Ordering::Equal => {
                if probe >= (len - 1) as isize {
                    return Some(probe as usize);
                }
                exact_hit_mode = true;
                probe += 1;
                lo = probe;
                hi = probe;
            }
            Ordering::Less => {
                lo = probe + 1;
                if lo <= hi {
                    probe = (lo + hi) / 2;
                } else if exact_hit_mode {
                    return probe
                        .checked_sub(1)
                        .and_then(|idx| usize::try_from(idx).ok());
                } else {
                    return Some(probe as usize);
                }
            }
            Ordering::Greater => {
                hi = probe - 1;
                if lo <= hi {
                    probe = (lo + hi) / 2;
                } else if exact_hit_mode {
                    return probe
                        .checked_sub(1)
                        .and_then(|idx| usize::try_from(idx).ok());
                } else {
                    probe -= 1;
                    if probe < 0 {
                        return None;
                    }
                    lo = probe;
                    hi = probe;
                }
            }
        }
    }
}

fn fn_vlookup(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let needle = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = needle {
        return CellValue::Error(e);
    }
    if let CellValue::Text(ref s) = needle {
        if super::excel_formula_xll_calc::excel_check_legacy_str_len_255(s).is_err() {
            return CellValue::Error(ExcelError::Value);
        }
    }
    let Some(table_expr) = args[1].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let table_eval = eval_expr(table_expr, ctx);
    let col_idx =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n.trunc() as i64,
            Err(e) => return CellValue::Error(e),
        };
    if matches!(&table_eval, EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty())
    {
        return CellValue::Error(ExcelError::Na);
    }
    if col_idx < 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let range_lookup = if args.len() == 4 {
        match coerce_to_bool(&eval_arg_scalar(args[3].as_ref(), ctx)) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        true
    };

    if let EvalValue::Array(arr) = table_eval {
        if arr.is_empty() || arr[0].is_empty() {
            return CellValue::Error(ExcelError::Value);
        }
        if col_idx > arr[0].len() as i64 {
            return CellValue::Error(ExcelError::Ref);
        }
        let target_c = col_idx as usize - 1;
        let matched_row = if !range_lookup {
            arr.iter()
                .enumerate()
                .find(|(_, row)| lookup_exact_match(&needle, &row[0]))
                .map(|(r_idx, _)| r_idx)
        } else {
            excel_approx_binary_search_with(arr.len(), |i| arr[i][0].clone(), &needle, false)
        };
        return match matched_row {
            Some(r) => arr[r][target_c].clone(),
            None => CellValue::Error(ExcelError::Na),
        };
    }

    let area = match table_eval {
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            match r.areas.into_iter().next() {
                Some(a) => a,
                None => return CellValue::Error(ExcelError::Value),
            }
        }
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty() => {
            return CellValue::Error(ExcelError::Na);
        }
        EvalValue::Scalar(CellValue::Error(e)) => return CellValue::Error(e),
        EvalValue::RefArray { .. } => return CellValue::Error(ExcelError::Na),
        _ => return CellValue::Error(ExcelError::Value),
    };
    let table_cols = (area.max_col - area.min_col + 1) as i64;
    if col_idx > table_cols {
        return CellValue::Error(ExcelError::Ref);
    }

    let sheet_idx = area.sheet_indices[0];
    let ws = ctx.wb.sheet_by_index(sheet_idx);
    let target_col = area.min_col + (col_idx as u16 - 1);

    let mut matched_row: Option<u32> = None;
    if !range_lookup {
        let flow = ws.visit_range_non_empty(
            area.min_row,
            area.max_row,
            area.min_col,
            area.min_col,
            |coord, rec| {
                let val = ctx.wb.resolve_value(&rec.value);
                if lookup_exact_match(&needle, &val) {
                    return ControlFlow::Break(coord.row);
                }
                ControlFlow::Continue(())
            },
        );
        if let ControlFlow::Break(row) = flow {
            matched_row = Some(row);
        }
    } else {
        let raw_len = (area.max_row - area.min_row + 1) as usize;
        let sparse_offsets: Option<Vec<usize>> = if raw_len > 4096 {
            let mut offs = Vec::new();
            let _ = ws.visit_range_non_empty(
                area.min_row,
                area.max_row,
                area.min_col,
                area.min_col,
                |coord, _| {
                    offs.push((coord.row - area.min_row) as usize);
                    ControlFlow::<()>::Continue(())
                },
            );
            offs.sort_unstable();
            offs.dedup();
            Some(offs)
        } else {
            None
        };
        if let Some(idx) = excel_approx_binary_search_sparse(
            raw_len,
            sparse_offsets.as_deref(),
            |i| resolve_cell(ctx, sheet_idx, area.min_row + i as u32, area.min_col),
            &needle,
            false,
        ) {
            matched_row = Some(area.min_row + idx as u32);
        }
    }

    match matched_row {
        Some(r) => resolve_cell(ctx, sheet_idx, r, target_col),
        None => CellValue::Error(ExcelError::Na),
    }
}

fn fn_hlookup(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let needle = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = needle {
        return CellValue::Error(e);
    }
    if let CellValue::Text(ref s) = needle {
        if super::excel_formula_xll_calc::excel_check_legacy_str_len_255(s).is_err() {
            return CellValue::Error(ExcelError::Value);
        }
    }
    let Some(table_expr) = args[1].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let table_eval = eval_expr(table_expr, ctx);
    let row_idx =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n.trunc() as i64,
            Err(e) => return CellValue::Error(e),
        };
    if matches!(&table_eval, EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty())
    {
        return CellValue::Error(ExcelError::Na);
    }
    if row_idx < 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let range_lookup = if args.len() == 4 {
        match coerce_to_bool(&eval_arg_scalar(args[3].as_ref(), ctx)) {
            Ok(b) => b,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        true
    };

    if let EvalValue::Array(arr) = table_eval {
        if arr.is_empty() || arr[0].is_empty() {
            return CellValue::Error(ExcelError::Value);
        }
        if row_idx > arr.len() as i64 {
            return CellValue::Error(ExcelError::Ref);
        }
        let target_r = row_idx as usize - 1;
        let matched_col = if !range_lookup {
            arr[0]
                .iter()
                .enumerate()
                .find(|(_, val)| lookup_exact_match(&needle, val))
                .map(|(c_idx, _)| c_idx)
        } else {
            excel_approx_binary_search_with(arr[0].len(), |i| arr[0][i].clone(), &needle, false)
        };
        return match matched_col {
            Some(c) => arr[target_r][c].clone(),
            None => CellValue::Error(ExcelError::Na),
        };
    }

    let area = match table_eval {
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            match r.areas.into_iter().next() {
                Some(a) => a,
                None => return CellValue::Error(ExcelError::Value),
            }
        }
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty() => {
            return CellValue::Error(ExcelError::Na);
        }
        EvalValue::Scalar(CellValue::Error(e)) => return CellValue::Error(e),
        EvalValue::RefArray { .. } => return CellValue::Error(ExcelError::Na),
        _ => return CellValue::Error(ExcelError::Value),
    };
    let table_rows = (area.max_row - area.min_row + 1) as i64;
    if row_idx > table_rows {
        return CellValue::Error(ExcelError::Ref);
    }

    let sheet_idx = area.sheet_indices[0];
    let ws = ctx.wb.sheet_by_index(sheet_idx);
    let target_row = area.min_row + (row_idx as u32 - 1);

    let mut matched_col: Option<u16> = None;
    if !range_lookup {
        let flow = ws.visit_range_non_empty(
            area.min_row,
            area.min_row,
            area.min_col,
            area.max_col,
            |coord, rec| {
                let val = ctx.wb.resolve_value(&rec.value);
                if lookup_exact_match(&needle, &val) {
                    return ControlFlow::Break(coord.col);
                }
                ControlFlow::Continue(())
            },
        );
        if let ControlFlow::Break(col) = flow {
            matched_col = Some(col);
        }
    } else {
        let raw_len = (area.max_col - area.min_col + 1) as usize;
        let sparse_offsets: Option<Vec<usize>> = if raw_len > 4096 {
            let mut offs = Vec::new();
            let _ = ws.visit_range_non_empty(
                area.min_row,
                area.min_row,
                area.min_col,
                area.max_col,
                |coord, _| {
                    offs.push((coord.col - area.min_col) as usize);
                    ControlFlow::<()>::Continue(())
                },
            );
            offs.sort_unstable();
            offs.dedup();
            Some(offs)
        } else {
            None
        };
        if let Some(idx) = excel_approx_binary_search_sparse(
            raw_len,
            sparse_offsets.as_deref(),
            |i| resolve_cell(ctx, sheet_idx, area.min_row, area.min_col + i as u16),
            &needle,
            false,
        ) {
            matched_col = Some(area.min_col + idx as u16);
        }
    }

    match matched_col {
        Some(c) => resolve_cell(ctx, sheet_idx, target_row, c),
        None => CellValue::Error(ExcelError::Na),
    }
}

fn fn_index(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 || args.len() > 4 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let Some(first_expr) = args[0].as_ref() else {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    };
    let arg1_ev = args[1].as_ref().map(|e| eval_expr(e, ctx));
    let arg2_ev = if args.len() >= 3 {
        args[2].as_ref().map(|e| eval_expr(e, ctx))
    } else {
        None
    };
    let arg3_ev = if args.len() == 4 {
        Some(
            args[3]
                .as_ref()
                .map_or(EvalValue::Scalar(CellValue::Empty), |e| eval_expr(e, ctx)),
        )
    } else {
        None
    };
    // P39-T01: `INDEX` lifts on ANY `EvalValue::Array` (including 1x1 `{2}`, `{1}`) or multi-cell
    // ref in `row_num`/`col_num`/`area_num`, returning `EvalValue::Array` (`TYPE=64, ISREF=FALSE`)
    // while keeping `CellValue::Empty` for blank target cells.
    let lift_indices = arg1_ev
        .as_ref()
        .is_some_and(eval_value_triggers_branch_lift)
        || arg2_ev
            .as_ref()
            .is_some_and(eval_value_triggers_branch_lift)
        || arg3_ev
            .as_ref()
            .is_some_and(eval_value_triggers_branch_lift);

    let first_val = eval_expr(first_expr, ctx);
    if lift_indices {
        let g1_opt = match arg1_ev {
            Some(ev) => match eval_value_to_lift_grid(ev, ctx) {
                Ok(g) => Some(g),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            },
            None => None,
        };
        let g2_opt = match arg2_ev {
            Some(ev) => match eval_value_to_lift_grid(ev, ctx) {
                Ok(g) => Some(g),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            },
            None => None,
        };
        let g3_opt = match arg3_ev {
            Some(ev) => match eval_value_to_lift_grid(ev, ctx) {
                Ok(g) => Some(g),
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            },
            None => None,
        };
        let out_r = g1_opt
            .as_ref()
            .map_or(1, Vec::len)
            .max(g2_opt.as_ref().map_or(1, Vec::len))
            .max(g3_opt.as_ref().map_or(1, Vec::len));
        let out_c = g1_opt
            .as_ref()
            .map_or(1, |g| g[0].len())
            .max(g2_opt.as_ref().map_or(1, |g| g[0].len()))
            .max(g3_opt.as_ref().map_or(1, |g| g[0].len()));
        if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
        }

        enum IndexSource {
            Array(Vec<Vec<CellValue>>),
            Areas(Vec<SheetArea>),
        }
        let src = match first_val {
            EvalValue::Scalar(CellValue::Error(e)) => {
                return EvalValue::Scalar(CellValue::Error(e));
            }
            EvalValue::RefArray { rows, cols, items } => {
                IndexSource::Array(super::eval::ref_array_to_error_grid(rows, cols, &items))
            }
            EvalValue::Lambda(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Value)),
            EvalValue::Missing => IndexSource::Array(vec![vec![CellValue::Empty]]),
            EvalValue::Scalar(v) => IndexSource::Array(vec![vec![v]]),
            EvalValue::Array(a) => IndexSource::Array(a),
            EvalValue::Ref(r) => IndexSource::Areas(r.areas),
        };

        let date_1904 = ctx.date_1904();
        let parse_idx_cell = |v: &CellValue| -> Result<i64, ExcelError> {
            let n = coerce_to_number_in_epoch(v, date_1904)?;
            if !n.is_finite() {
                return Err(ExcelError::Num);
            }
            if n < 0.0 {
                return Err(ExcelError::Value);
            }
            Ok(n.trunc() as i64)
        };

        let mut out = Vec::with_capacity(out_r);
        for r in 0..out_r {
            let mut row_out = Vec::with_capacity(out_c);
            for c in 0..out_c {
                let area_num = match &g3_opt {
                    Some(g) => match parse_idx_cell(broadcast_grid_cell(g, r, c)) {
                        Ok(v) if v < 1 => {
                            row_out.push(CellValue::Error(ExcelError::Value));
                            continue;
                        }
                        Ok(v) => v as usize,
                        Err(e) => {
                            row_out.push(CellValue::Error(e));
                            continue;
                        }
                    },
                    None => 1usize,
                };
                let (rows, cols, area_ref): (i64, i64, Option<&SheetArea>) = match &src {
                    IndexSource::Array(a) => {
                        if area_num > 1 {
                            row_out.push(CellValue::Error(ExcelError::Ref));
                            continue;
                        }
                        (a.len() as i64, a.first().map_or(0, Vec::len) as i64, None)
                    }
                    IndexSource::Areas(areas) => {
                        if area_num > areas.len() {
                            row_out.push(CellValue::Error(ExcelError::Ref));
                            continue;
                        }
                        let area = &areas[area_num - 1];
                        if area.sheet_indices.len() > 1 {
                            row_out.push(CellValue::Error(ExcelError::Value));
                            continue;
                        }
                        (
                            (area.max_row - area.min_row + 1) as i64,
                            (area.max_col - area.min_col + 1) as i64,
                            Some(area),
                        )
                    }
                };
                let a1 = match &g1_opt {
                    Some(g) => match parse_idx_cell(broadcast_grid_cell(g, r, c)) {
                        Ok(v) => Some(v),
                        Err(e) => {
                            row_out.push(CellValue::Error(e));
                            continue;
                        }
                    },
                    None => None,
                };
                let a2 = match &g2_opt {
                    Some(g) => match parse_idx_cell(broadcast_grid_cell(g, r, c)) {
                        Ok(v) => Some(v),
                        Err(e) => {
                            row_out.push(CellValue::Error(e));
                            continue;
                        }
                    },
                    None if args.len() >= 3 => Some(0),
                    None => None,
                };
                if area_ref.is_some() && a2.is_none() && rows > 1 && cols > 1 {
                    // P48-T10 (`EXCEL.EXE 20468` `0x00b3c3c4..0x00b3c86d`,
                    // `ev_50e78264266c59b9be9fc7a4f8573db25abfd2fd24d173cdd29d31533067bd49`,
                    // `ev_67e33b6907a29c5c7a77db4edb7bf60072a8e4bc8a66182f107660145d4821cb`):
                    // Reference-form 2-arg `INDEX(ref, row_num)` on a 2D area (`rows > 1 && cols > 1`)
                    // returns `#REF!`, whereas array-form `INDEX(arr, row_num)` slices the row.
                    row_out.push(CellValue::Error(ExcelError::Ref));
                    continue;
                }
                let (mut row_num, mut col_num) = if a2.is_none() && rows == 1 {
                    (1, a1.unwrap_or(0))
                } else if a2.is_none() && cols == 1 {
                    (a1.unwrap_or(0), 1)
                } else {
                    (a1.unwrap_or(0), a2.unwrap_or(0))
                };
                // In lifted INDEX, a 0 axis selects an entire row/col slice, which array-of-arrays
                // implicit intersection collapses to its first element (index 1).
                if row_num == 0 {
                    row_num = 1;
                }
                if col_num == 0 {
                    col_num = 1;
                }
                if row_num > rows || col_num > cols {
                    row_out.push(CellValue::Error(ExcelError::Ref));
                    continue;
                }
                let cell = match (&src, area_ref) {
                    (IndexSource::Array(a), None) => {
                        a[row_num as usize - 1][col_num as usize - 1].clone()
                    }
                    (_, Some(a)) => {
                        if a.sheet_indices.is_empty() {
                            CellValue::Error(ExcelError::Ref)
                        } else {
                            resolve_cell(
                                ctx,
                                a.sheet_indices[0],
                                a.min_row + (row_num as u32 - 1),
                                a.min_col + (col_num as u16 - 1),
                            )
                        }
                    }
                    _ => CellValue::Error(ExcelError::Value),
                };
                row_out.push(cell);
            }
            out.push(row_out);
        }
        return EvalValue::Array(out);
    }

    let areas = match first_val {
        EvalValue::Ref(r) => r.areas,
        EvalValue::Scalar(CellValue::Error(e)) => return EvalValue::Scalar(CellValue::Error(e)),
        EvalValue::RefArray { rows, cols, items } => {
            // P35-T07 + P36-T07 + P36-T10: Excel 16 `INDEX(RefArray, row_num, [col_num], [area_num])`:
            // - explicit empty 4th arg (`area_num`) coerces `Empty` to `0` -> `#VALUE!`.
            // - explicit empty 3rd arg (`INDEX(ra, 1,)`) coerces `col_num` to `0` (NOT omitted!).
            // - `0` axis slices `RefArray` to `[R, C]` / `[1, C]` / `[R, 1]` and spills `#VALUE!` across that exact shape.
            if args.len() == 4 {
                match coerce_to_number_in_epoch(
                    &eval_arg_scalar(args[3].as_ref(), ctx),
                    ctx.date_1904(),
                ) {
                    Ok(n) if n.trunc() as i64 == 1 => {}
                    Ok(n) if (n.trunc() as i64) < 1 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            }
            let r_len = rows as i64;
            let c_len = cols as i64;
            let arg1 = if let Some(ev) = arg1_ev {
                match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
                    Ok(n) if !n.is_finite() => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
                    }
                    Ok(n) if n < 0.0 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(n) => Some(n.trunc() as i64),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            } else {
                None
            };
            let arg2 = if let Some(ev) = arg2_ev {
                match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
                    Ok(n) if !n.is_finite() => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
                    }
                    Ok(n) if n < 0.0 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(n) => Some(n.trunc() as i64),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            } else if args.len() >= 3 {
                Some(0)
            } else {
                None
            };
            if arg2.is_none() && r_len > 1 && c_len > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let (row_num, col_num) = if arg2.is_none() && r_len == 1 {
                (1, arg1.unwrap_or(0))
            } else if arg2.is_none() && c_len == 1 {
                (arg1.unwrap_or(0), 1)
            } else {
                (arg1.unwrap_or(0), arg2.unwrap_or(0))
            };
            if row_num < 0 || col_num < 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            if row_num > r_len || col_num > c_len {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            if row_num == 0 || col_num == 0 {
                let out_r = if row_num == 0 { rows } else { 1 };
                let out_c = if col_num == 0 { cols } else { 1 };
                if out_r <= 1 && out_c <= 1 {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
                return EvalValue::Array(vec![
                    vec![CellValue::Error(ExcelError::Value); out_c];
                    out_r
                ]);
            }
            let idx = (row_num as usize - 1) * cols + (col_num as usize - 1);
            return match items.get(idx) {
                Some(Ok(rv)) => EvalValue::Ref(rv.clone()),
                Some(Err(e)) => EvalValue::Scalar(CellValue::Error(*e)),
                None => EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
            };
        }
        EvalValue::Lambda(_) => {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        val => {
            let arr = match val {
                EvalValue::Array(a) => a,
                EvalValue::Scalar(v) => vec![vec![v]],
                EvalValue::Missing => vec![vec![CellValue::Empty]],
                EvalValue::Ref(_) | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
                    return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                }
            };
            if args.len() == 4 {
                match coerce_to_number_in_epoch(
                    &eval_arg_scalar(args[3].as_ref(), ctx),
                    ctx.date_1904(),
                ) {
                    Ok(n) if n.trunc() as i64 == 1 => {}
                    Ok(n) if (n.trunc() as i64) < 1 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(_) => return EvalValue::Scalar(CellValue::Error(ExcelError::Ref)),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            }
            let rows = arr.len() as i64;
            let cols = arr.first().map_or(0, Vec::len) as i64;
            let arg1 = if let Some(ev) = arg1_ev {
                match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
                    Ok(n) if !n.is_finite() => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
                    }
                    Ok(n) if n < 0.0 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(n) => Some(n.trunc() as i64),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            } else {
                None
            };
            let arg2 = if let Some(ev) = arg2_ev {
                match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
                    Ok(n) if !n.is_finite() => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
                    }
                    Ok(n) if n < 0.0 => {
                        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
                    }
                    Ok(n) => Some(n.trunc() as i64),
                    Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
                }
            } else if args.len() >= 3 {
                Some(0)
            } else {
                None
            };
            let (row_num, col_num) = if arg2.is_none() && rows == 1 {
                (1, arg1.unwrap_or(0))
            } else if arg2.is_none() && cols == 1 {
                (arg1.unwrap_or(0), 1)
            } else {
                (arg1.unwrap_or(0), arg2.unwrap_or(0))
            };
            if row_num < 0 || col_num < 0 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            if row_num > rows || col_num > cols {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let r_slice = if row_num == 0 {
                0..arr.len()
            } else {
                (row_num as usize - 1)..(row_num as usize)
            };
            let c_slice = if col_num == 0 {
                0..(cols as usize)
            } else {
                (col_num as usize - 1)..(col_num as usize)
            };
            if r_slice.len() == 1 && c_slice.len() == 1 {
                return EvalValue::Scalar(arr[r_slice.start][c_slice.start].clone());
            }
            let sliced = arr[r_slice]
                .iter()
                .map(|r| r[c_slice.clone()].to_vec())
                .collect();
            return EvalValue::Array(sliced);
        }
    };
    let area_num = if args.len() == 4 {
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[3].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n.trunc() as i64,
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        1
    };
    if area_num < 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if (area_num as usize) > areas.len() {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }
    let area = &areas[area_num as usize - 1];
    if area.sheet_indices.len() > 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }

    let rows = (area.max_row - area.min_row + 1) as i64;
    let cols = (area.max_col - area.min_col + 1) as i64;

    let arg1 = if let Some(ev) = arg1_ev {
        match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
            Ok(n) if !n.is_finite() => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
            }
            Ok(n) if n < 0.0 => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            Ok(n) => Some(n.trunc() as i64),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else {
        None
    };
    let arg2 = if let Some(ev) = arg2_ev {
        match coerce_to_number_in_epoch(&eval_value_to_scalar(ev, ctx), ctx.date_1904()) {
            Ok(n) if !n.is_finite() => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
            }
            Ok(n) if n < 0.0 => {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            Ok(n) => Some(n.trunc() as i64),
            Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
        }
    } else if args.len() >= 3 {
        Some(0)
    } else {
        None
    };

    if arg2.is_none() && rows > 1 && cols > 1 {
        // P48-T10 (`EXCEL.EXE 20468` `0x00b3c3c4..0x00b3c86d`,
        // `ev_50e78264266c59b9be9fc7a4f8573db25abfd2fd24d173cdd29d31533067bd49`,
        // `ev_67e33b6907a29c5c7a77db4edb7bf60072a8e4bc8a66182f107660145d4821cb`):
        // Reference-form 2-arg `INDEX(ref, row_num)` on a 2D area (`rows > 1 && cols > 1`)
        // returns `#REF!`, whereas 3-arg `INDEX(ref, row_num, )` (`arg2 == Some(0)`) slices the row.
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }

    let (row_num, col_num) = if arg2.is_none() && rows == 1 {
        (1, arg1.unwrap_or(0))
    } else if arg2.is_none() && cols == 1 {
        (arg1.unwrap_or(0), 1)
    } else {
        (arg1.unwrap_or(0), arg2.unwrap_or(0))
    };

    if row_num < 0 || col_num < 0 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    if row_num > rows || col_num > cols {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
    }

    let r_start = if row_num == 0 {
        area.min_row
    } else {
        area.min_row + (row_num as u32 - 1)
    };
    let r_end = if row_num == 0 { area.max_row } else { r_start };
    let c_start = if col_num == 0 {
        area.min_col
    } else {
        area.min_col + (col_num as u16 - 1)
    };
    let c_end = if col_num == 0 { area.max_col } else { c_start };

    EvalValue::Ref(super::eval::RefValue {
        areas: vec![SheetArea {
            sheet_indices: area.sheet_indices.clone(),
            missing_sheet_key: area.missing_sheet_key.clone(),
            min_row: r_start,
            max_row: r_end,
            min_col: c_start,
            max_col: c_end,
        }],
    })
}

fn fn_match(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let needle = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = needle {
        return CellValue::Error(e);
    }
    if let CellValue::Text(ref s) = needle {
        if super::excel_formula_xll_calc::excel_check_legacy_str_len_255(s).is_err() {
            return CellValue::Error(ExcelError::Value);
        }
    }
    let Some(lookup_expr) = args[1].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    let lookup_eval = eval_expr(lookup_expr, ctx);
    let match_type = if args.len() == 3 {
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) if n.is_finite() => n,
            Ok(_) => return CellValue::Error(ExcelError::Num),
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1.0
    };

    if let EvalValue::Array(arr) = lookup_eval {
        if arr.is_empty() || arr[0].is_empty() {
            return CellValue::Error(ExcelError::Na);
        }
        let is_single_col = arr[0].len() == 1;
        let is_single_row = arr.len() == 1;
        if !is_single_col && !is_single_row {
            return CellValue::Error(ExcelError::Na);
        }
        let len = if is_single_col {
            arr.len()
        } else {
            arr[0].len()
        };
        let matched = if match_type == 0.0 {
            (0..len).find(|&i| {
                let val = if is_single_col {
                    &arr[i][0]
                } else {
                    &arr[0][i]
                };
                lookup_exact_match(&needle, val)
            })
        } else {
            excel_approx_binary_search_with(
                len,
                |i| {
                    if is_single_col {
                        arr[i][0].clone()
                    } else {
                        arr[0][i].clone()
                    }
                },
                &needle,
                match_type < 0.0,
            )
        };
        return match matched {
            Some(idx) => CellValue::Number((idx + 1) as f64),
            None => CellValue::Error(ExcelError::Na),
        };
    }

    let area = match lookup_eval {
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            match r.areas.into_iter().next() {
                Some(a) => a,
                None => return CellValue::Error(ExcelError::Value),
            }
        }
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.is_empty() => {
            return CellValue::Error(ExcelError::Na);
        }
        EvalValue::Scalar(CellValue::Error(e)) => return CellValue::Error(e),
        EvalValue::RefArray { .. } => return CellValue::Error(ExcelError::Na),
        _ => return CellValue::Error(ExcelError::Value),
    };

    let is_single_col = area.min_col == area.max_col;
    let is_single_row = area.min_row == area.max_row;
    if !is_single_col && !is_single_row {
        return CellValue::Error(ExcelError::Na);
    }

    let sheet_idx = area.sheet_indices[0];
    let ws = ctx.wb.sheet_by_index(sheet_idx);

    if match_type == 0.0 {
        let flow = ws.visit_range_non_empty(
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
            |coord, rec| {
                let pos = if is_single_col {
                    coord.row - area.min_row + 1
                } else {
                    (coord.col - area.min_col) as u32 + 1
                };
                let val = ctx.wb.resolve_value(&rec.value);
                if lookup_exact_match(&needle, &val) {
                    return ControlFlow::Break(pos);
                }
                ControlFlow::Continue(())
            },
        );
        return match flow {
            ControlFlow::Break(pos) => CellValue::Number(pos as f64),
            ControlFlow::Continue(()) => CellValue::Error(ExcelError::Na),
        };
    }

    let raw_len = if is_single_col {
        (area.max_row - area.min_row + 1) as usize
    } else {
        (area.max_col - area.min_col + 1) as usize
    };
    let sparse_offsets: Option<Vec<usize>> = if raw_len > 4096 {
        let mut offs = Vec::new();
        let _ = ws.visit_range_non_empty(
            area.min_row,
            area.max_row,
            area.min_col,
            area.max_col,
            |coord, _| {
                let off = if is_single_col {
                    (coord.row - area.min_row) as usize
                } else {
                    (coord.col - area.min_col) as usize
                };
                offs.push(off);
                ControlFlow::<()>::Continue(())
            },
        );
        offs.sort_unstable();
        offs.dedup();
        Some(offs)
    } else {
        None
    };
    let matched = excel_approx_binary_search_sparse(
        raw_len,
        sparse_offsets.as_deref(),
        |i| {
            if is_single_col {
                resolve_cell(ctx, sheet_idx, area.min_row + i as u32, area.min_col)
            } else {
                resolve_cell(ctx, sheet_idx, area.min_row, area.min_col + i as u16)
            }
        },
        &needle,
        match_type < 0.0,
    );
    match matched {
        Some(idx) => CellValue::Number((idx + 1) as f64),
        None => CellValue::Error(ExcelError::Na),
    }
}

fn fn_choose(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let idx_ev = match args[0].as_ref() {
        Some(expr) => eval_expr(expr, ctx),
        None => EvalValue::Scalar(CellValue::Empty),
    };
    if !eval_value_triggers_branch_lift(&idx_ev) {
        let idx =
            match coerce_to_number_in_epoch(&eval_value_to_scalar(idx_ev, ctx), ctx.date_1904()) {
                Ok(n) => n.trunc() as i64,
                Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
            };
        if idx < 1 || (idx as usize) >= args.len() {
            return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
        }
        return match args[idx as usize].as_ref() {
            Some(expr) => eval_expr(expr, ctx),
            None => EvalValue::Missing,
        };
    }

    let idx_grid = match eval_value_to_lift_grid(idx_ev, ctx) {
        Ok(g) => g,
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    let mut branch_grids: Vec<Option<Vec<Vec<CellValue>>>> = vec![None; args.len()];
    let mut out_r = idx_grid.len();
    let mut out_c = idx_grid[0].len();
    for row in &idx_grid {
        for cell in row {
            if let Ok(n) = coerce_to_number_in_epoch(cell, ctx.date_1904()) {
                let idx = n.trunc() as i64;
                if idx >= 1 && (idx as usize) < args.len() {
                    let ui = idx as usize;
                    if branch_grids[ui].is_none() {
                        let ev = match args[ui].as_ref() {
                            Some(expr) => eval_expr(expr, ctx),
                            None => EvalValue::Scalar(CellValue::Empty),
                        };
                        let bg = match eval_value_to_lift_grid(ev, ctx) {
                            Ok(g) => g,
                            Err(e) => vec![vec![CellValue::Error(e)]],
                        };
                        out_r = out_r.max(bg.len());
                        out_c = out_c.max(bg[0].len());
                        branch_grids[ui] = Some(bg);
                    }
                }
            }
        }
    }
    if (out_r as u64) * (out_c as u64) > MAX_ARRAY_CELLS as u64 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }

    let mut out = Vec::with_capacity(out_r);
    for r in 0..out_r {
        let mut row_out = Vec::with_capacity(out_c);
        for c in 0..out_c {
            let cv = broadcast_grid_cell(&idx_grid, r, c);
            let cell = match coerce_to_number_in_epoch(cv, ctx.date_1904()) {
                Ok(n) => {
                    let idx = n.trunc() as i64;
                    if idx < 1 || (idx as usize) >= args.len() {
                        CellValue::Error(ExcelError::Value)
                    } else if let Some(ref bg) = branch_grids[idx as usize] {
                        match broadcast_grid_cell(bg, r, c) {
                            CellValue::Empty => CellValue::Number(0.0),
                            other => other.clone(),
                        }
                    } else {
                        CellValue::Error(ExcelError::Value)
                    }
                }
                Err(e) => CellValue::Error(e),
            };
            row_out.push(cell);
        }
        out.push(row_out);
    }
    EvalValue::Array(out)
}

fn fn_row(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args[0].is_none() {
        return EvalValue::Scalar(CellValue::Number((ctx.origin_coord.row + 1) as f64));
    }
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (min_row, max_row) = match eval_arg_ref(args[0].as_ref(), ctx) {
        Ok(areas) => {
            if areas.is_empty() || areas.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let area = &areas[0];
            if area.sheet_indices.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            (area.min_row, area.max_row)
        }
        Err(ExcelError::Ref) => {
            if let Some((r0, r1, _, _)) = args[0]
                .as_ref()
                .and_then(|e| super::eval::missing_single_sheet_ref_bounds(e, ctx))
            {
                (r0, r1)
            } else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
        }
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if min_row == max_row {
        return EvalValue::Scalar(CellValue::Number((min_row + 1) as f64));
    }
    let count = (max_row - min_row + 1) as usize;
    if count > super::eval::MAX_ARRAY_CELLS {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Num));
    }
    let grid = (min_row..=max_row)
        .map(|r| vec![CellValue::Number((r + 1) as f64)])
        .collect();
    EvalValue::Array(grid)
}

fn fn_column(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> EvalValue {
    if args.is_empty() || args[0].is_none() {
        return EvalValue::Scalar(CellValue::Number((ctx.origin_coord.col + 1) as f64));
    }
    if args.len() != 1 {
        return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
    }
    let (min_col, max_col) = match eval_arg_ref(args[0].as_ref(), ctx) {
        Ok(areas) => {
            if areas.is_empty() || areas.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
            let area = &areas[0];
            if area.sheet_indices.len() > 1 {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Value));
            }
            (area.min_col, area.max_col)
        }
        Err(ExcelError::Ref) => {
            if let Some((_, _, c0, c1)) = args[0]
                .as_ref()
                .and_then(|e| super::eval::missing_single_sheet_ref_bounds(e, ctx))
            {
                (c0, c1)
            } else {
                return EvalValue::Scalar(CellValue::Error(ExcelError::Ref));
            }
        }
        Err(e) => return EvalValue::Scalar(CellValue::Error(e)),
    };
    if min_col == max_col {
        return EvalValue::Scalar(CellValue::Number((min_col + 1) as f64));
    }
    let row_vec = (min_col..=max_col)
        .map(|c| CellValue::Number((c + 1) as f64))
        .collect();
    EvalValue::Array(vec![row_vec])
}

fn fn_rows(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Error(ExcelError::Value),
        EvalValue::Ref(r) => {
            if r.areas.len() > 1 {
                CellValue::Error(ExcelError::Ref)
            } else if r.areas.is_empty() || r.areas[0].sheet_indices.len() > 1 {
                CellValue::Error(ExcelError::Value)
            } else {
                let a = &r.areas[0];
                CellValue::Number((a.max_row - a.min_row + 1) as f64)
            }
        }
        EvalValue::Array(rows) => CellValue::Number(rows.len() as f64),
        EvalValue::RefArray { rows, .. } => CellValue::Number(rows as f64),
        EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref)) => {
            if let Some((r0, r1, _, _)) = super::eval::missing_single_sheet_ref_bounds(expr, ctx) {
                CellValue::Number((r1 - r0 + 1) as f64)
            } else {
                CellValue::Error(ExcelError::Ref)
            }
        }
        EvalValue::Scalar(CellValue::Error(e)) => CellValue::Error(e),
        EvalValue::Scalar(_) => CellValue::Number(1.0),
    }
}

fn fn_columns(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = args[0].as_ref() else {
        return CellValue::Error(ExcelError::Value);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Error(ExcelError::Value),
        EvalValue::Ref(r) => {
            if r.areas.len() > 1 {
                CellValue::Error(ExcelError::Ref)
            } else if r.areas.is_empty() || r.areas[0].sheet_indices.len() > 1 {
                CellValue::Error(ExcelError::Value)
            } else {
                let a = &r.areas[0];
                CellValue::Number((a.max_col - a.min_col + 1) as f64)
            }
        }
        EvalValue::Array(rows) => CellValue::Number(rows.first().map_or(0, Vec::len) as f64),
        EvalValue::RefArray { cols, .. } => CellValue::Number(cols as f64),
        EvalValue::Lambda(_) => CellValue::Error(ExcelError::Value),
        EvalValue::Scalar(CellValue::Error(ExcelError::Ref)) => {
            if let Some((_, _, c0, c1)) = super::eval::missing_single_sheet_ref_bounds(expr, ctx) {
                CellValue::Number((c1 - c0 + 1) as f64)
            } else {
                CellValue::Error(ExcelError::Ref)
            }
        }
        EvalValue::Scalar(CellValue::Error(e)) => CellValue::Error(e),
        EvalValue::Scalar(_) => CellValue::Number(1.0),
    }
}

// ============================================================================
// Text Functions
// ============================================================================

fn fn_left(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let count = if args.len() == 2 {
        let n = match coerce_to_number_in_epoch(
            &eval_arg_scalar(args[1].as_ref(), ctx),
            ctx.date_1904(),
        ) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
        if !n.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        if n < 0.0 {
            return CellValue::Error(ExcelError::Value);
        }
        super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(n)
    } else {
        1
    };
    if count < 0 {
        return CellValue::Error(ExcelError::Value);
    }
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let mut pos = 0usize;
    let mut taken = 0usize;
    let target = count as usize;
    while pos < units.len() && taken < target {
        if (0xD800..=0xDBFF).contains(&units[pos])
            && pos + 1 < units.len()
            && (0xDC00..=0xDFFF).contains(&units[pos + 1])
        {
            pos += 2;
        } else {
            pos += 1;
        }
        taken += 1;
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(
        &units[..pos],
    ))
}

fn fn_right(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let count = if args.len() == 2 {
        let n = match coerce_to_number_in_epoch(
            &eval_arg_scalar(args[1].as_ref(), ctx),
            ctx.date_1904(),
        ) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
        if !n.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        if n < 0.0 {
            return CellValue::Error(ExcelError::Value);
        }
        super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(n)
    } else {
        1
    };
    if count < 0 {
        return CellValue::Error(ExcelError::Value);
    }
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let mut pos = units.len();
    let mut taken = 0usize;
    let target = count as usize;
    while pos > 0 && taken < target {
        if pos >= 2
            && (0xDC00..=0xDFFF).contains(&units[pos - 1])
            && (0xD800..=0xDBFF).contains(&units[pos - 2])
        {
            pos -= 2;
        } else {
            pos -= 1;
        }
        taken += 1;
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(
        &units[pos..],
    ))
}

fn fn_mid(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let start_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    if !start_f.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    let start_t = start_f.trunc();
    if !(1.0..=2_147_483_647.0).contains(&start_t) {
        return CellValue::Error(ExcelError::Value);
    }
    let count_f =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    if !count_f.is_finite() {
        return CellValue::Error(ExcelError::Num);
    }
    if count_f < 0.0 {
        return CellValue::Error(ExcelError::Value);
    }
    let count_t = count_f.trunc();
    if !(0.0..=2_147_483_647.0).contains(&count_t) {
        return CellValue::Error(ExcelError::Value);
    }
    let skip = (start_t as u64 - 1) as usize;
    let take = count_t as usize;
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    if skip >= units.len() || take == 0 {
        return CellValue::Text(String::new());
    }
    let end = skip.saturating_add(take).min(units.len());
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(
        &units[skip..end],
    ))
}

fn fn_len(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => {
            CellValue::Number(super::excel_formula_xll_calc::excel_str_to_utf16(&s).len() as f64)
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_trim(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => {
            let units = super::excel_formula_xll_calc::excel_str_to_utf16(&s);
            let mut start = 0usize;
            while start < units.len() && units[start] == 0x0020 {
                start += 1;
            }
            let mut end = units.len();
            while end > start && units[end - 1] == 0x0020 {
                end -= 1;
            }
            let mut out = Vec::with_capacity(end - start);
            let mut prev_space = false;
            for &u in &units[start..end] {
                if u == 0x0020 {
                    if !prev_space {
                        out.push(0x0020);
                        prev_space = true;
                    }
                } else {
                    out.push(u);
                    prev_space = false;
                }
            }
            CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out))
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_clean(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => {
            let units = super::excel_formula_xll_calc::excel_str_to_utf16(&s);
            let out: Vec<u16> = units
                .into_iter()
                .filter(|&u| u >= 32 && !(0x80..=0x9F).contains(&u))
                .collect();
            CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out))
        }
        Err(e) => CellValue::Error(e),
    }
}

fn fn_upper(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => CellValue::Text(super::excel_formula_xll_calc::excel_upper_str(&s)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_lower(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => CellValue::Text(super::excel_formula_xll_calc::excel_lower_str(&s)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_proper(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => CellValue::Text(super::excel_formula_xll_calc::excel_proper_str(&s)),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_concat(args: &[Option<Expr>], ctx: &EvalContext<'_>, allow_ranges: bool) -> CellValue {
    if args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    let mut out_u16: Vec<u16> = Vec::new();
    let push_part = |out_u16: &mut Vec<u16>, s: &str| -> Result<(), ExcelError> {
        let units = super::excel_formula_xll_calc::excel_str_to_utf16(s);
        if allow_ranges {
            if out_u16.len().saturating_add(units.len()) > 32_767 {
                return Err(ExcelError::Calc);
            }
            out_u16.extend_from_slice(&units);
        } else if out_u16.len() < 32_767 {
            let take = (32_767 - out_u16.len()).min(units.len());
            out_u16.extend_from_slice(&units[..take]);
        }
        Ok(())
    };
    for arg in args {
        let Some(expr) = arg else {
            continue;
        };
        if allow_ranges {
            match eval_expr(expr, ctx) {
                EvalValue::Missing => {}
                EvalValue::Scalar(v) => match coerce_to_text(&v) {
                    Ok(s) => {
                        if let Err(e) = push_part(&mut out_u16, &s) {
                            return CellValue::Error(e);
                        }
                    }
                    Err(e) => return CellValue::Error(e),
                },
                EvalValue::Ref(r) => {
                    for area in r.areas {
                        if area.sheet_indices.is_empty() {
                            return CellValue::Error(ExcelError::Ref);
                        }
                        for &s_idx in &area.sheet_indices {
                            let ws = ctx.wb.sheet_by_index(s_idx);
                            let flow = ws.visit_range_non_empty(
                                area.min_row,
                                area.max_row,
                                area.min_col,
                                area.max_col,
                                |_, rec| {
                                    let val = ctx.wb.resolve_value(&rec.value);
                                    match coerce_to_text(&val) {
                                        Ok(s) => match push_part(&mut out_u16, &s) {
                                            Ok(()) => ControlFlow::Continue(()),
                                            Err(e) => ControlFlow::Break(e),
                                        },
                                        Err(e) => ControlFlow::Break(e),
                                    }
                                },
                            );
                            if let ControlFlow::Break(e) = flow {
                                return CellValue::Error(e);
                            }
                        }
                    }
                }
                EvalValue::Array(rows) => {
                    for row in rows {
                        for cell in row {
                            match coerce_to_text(&cell) {
                                Ok(s) => {
                                    if let Err(e) = push_part(&mut out_u16, &s) {
                                        return CellValue::Error(e);
                                    }
                                }
                                Err(e) => return CellValue::Error(e),
                            }
                        }
                    }
                }
                EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
                    return CellValue::Error(ExcelError::Value)
                }
            }
        } else {
            let val = eval_to_scalar(expr, ctx);
            match coerce_to_text(&val) {
                Ok(s) => {
                    if let Err(e) = push_part(&mut out_u16, &s) {
                        return CellValue::Error(e);
                    }
                }
                Err(e) => return CellValue::Error(e),
            }
        }
    }
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16))
}

fn fn_text(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    if let CellValue::Error(e) = val {
        return CellValue::Error(e);
    }
    let fmt = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let date_1904 = ctx.date_1904();

    let target_val = match val {
        CellValue::Empty => CellValue::Number(0.0),
        CellValue::Text(s) => {
            let coerced =
                super::eval::coerce_to_number_in_epoch(&CellValue::Text(s.clone()), date_1904);
            if let Ok(n) = coerced {
                if n.is_finite() {
                    CellValue::Number(normalize_zero(n))
                } else {
                    CellValue::Text(s)
                }
            } else {
                CellValue::Text(s)
            }
        }
        other => other,
    };

    match format_text_function_value(&target_val, &fmt, date_1904) {
        Ok(formatted) => CellValue::Text(formatted.text),
        Err(_) => CellValue::Error(ExcelError::Value),
    }
}

fn fn_value(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    match val {
        CellValue::Number(n) => CellValue::Number(normalize_zero(n)),
        CellValue::Empty => CellValue::Number(0.0),
        CellValue::Error(e) => CellValue::Error(e),
        CellValue::Bool(_) => CellValue::Error(ExcelError::Value),
        CellValue::Text(s) => {
            // `EXCEL.EXE 20468` `0x00bac5e6..=0x00bac5f4` strips leading ASCII spaces `' '`
            // before invoking `ParseDateTime` (`0x02301bfd`) for `VALUE`/`DATEVALUE`/`TIMEVALUE`.
            if let Some(n) = super::excel_formula_xll_calc::excel_coerce_text_to_number(&s) {
                CellValue::Number(normalize_zero(n))
            } else {
                match super::functions_db_info::parse_datetime_text_f64(
                    s.trim_start_matches(' '),
                    ctx.date_1904(),
                ) {
                    Ok(Some((full, _, _))) => CellValue::Number(normalize_zero(full)),
                    Ok(None) => CellValue::Error(ExcelError::Value),
                    Err(e) => CellValue::Error(e),
                }
            }
        }
    }
}

fn fn_find(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let needle = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let haystack = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let start_num = if args.len() == 3 {
        let n = match coerce_to_number_in_epoch(
            &eval_arg_scalar(args[2].as_ref(), ctx),
            ctx.date_1904(),
        ) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
        if !n.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(n)
    } else {
        1
    };
    let hay_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&haystack);
    if start_num < 1 || (start_num as usize) > hay_u16.len().saturating_add(1) {
        return CellValue::Error(ExcelError::Value);
    }
    if needle.is_empty() {
        return CellValue::Number(start_num as f64);
    }
    let needle_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&needle);
    let start_idx = (start_num - 1) as usize;
    if needle_u16.len() + start_idx > hay_u16.len() {
        return CellValue::Error(ExcelError::Value);
    }
    for i in start_idx..=(hay_u16.len() - needle_u16.len()) {
        if hay_u16[i..i + needle_u16.len()] == needle_u16[..] {
            return CellValue::Number((i + 1) as f64);
        }
    }
    CellValue::Error(ExcelError::Value)
}

fn fn_search(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 2 || args.len() > 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let pattern = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let haystack = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let start_num = if args.len() == 3 {
        let n = match coerce_to_number_in_epoch(
            &eval_arg_scalar(args[2].as_ref(), ctx),
            ctx.date_1904(),
        ) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
        if !n.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(n)
    } else {
        1
    };
    let hay_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&haystack);
    if start_num < 1 || (start_num as usize) > hay_u16.len() {
        return CellValue::Error(ExcelError::Value);
    }
    if pattern.is_empty() {
        return CellValue::Number(start_num as f64);
    }
    let start_idx = (start_num - 1) as usize;
    let pat_tokens = parse_wildcard_tokens(&pattern);
    for i in start_idx..=hay_u16.len() {
        if wildcard_prefix_match_ci(&pat_tokens, &hay_u16[i..]) {
            return CellValue::Number((i + 1) as f64);
        }
    }
    CellValue::Error(ExcelError::Value)
}

fn fn_substitute(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() < 3 || args.len() > 4 {
        return CellValue::Error(ExcelError::Value);
    }
    let text = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let old_text = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let new_text = match coerce_to_text(&eval_arg_scalar(args[2].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let target_instance: Option<i32> = if args.len() == 4 {
        let v4 = eval_arg_scalar(args[3].as_ref(), ctx);
        // P43-T01: `EXCEL.EXE 20468` `SUBSTITUTE` (`0x00bad662`, `iftab 120` `ptype[3]` numeric-no-bool)
        // rejects direct or cell-referenced booleans (`TRUE`/`FALSE`) with `#VALUE!`.
        if matches!(v4, CellValue::Bool(_)) {
            return CellValue::Error(ExcelError::Value);
        }
        let n = match coerce_to_number_in_epoch(&v4, ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
        if !n.is_finite() {
            return CellValue::Error(ExcelError::Num);
        }
        let instance = super::excel_formula_xll_calc::excel_f64_to_i32_legacy_bias(n);
        if !(1..=2_147_483_646).contains(&instance) {
            return CellValue::Error(ExcelError::Value);
        }
        Some(instance)
    } else {
        None
    };

    let text_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&text);
    let old_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&old_text);
    let new_u16 = super::excel_formula_xll_calc::excel_str_to_utf16(&new_text);

    if old_u16.is_empty() {
        return CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&text_u16));
    }

    // P42-T01: `EXCEL.EXE 20468` `SUBSTITUTE` (`0x00bad662..=0x00bada41`,
    // `ev_e8fc7e5100694bfe655f3bf099449c54800f491cd26abc19ad3d219a33de6e5a`,
    // `ev_ec900bda6e53ef654a85ee964c82b57c1c5425afe36f88d003f243932a81618b`):
    // when `instance_num` is present (`Some(inst)`), skipped occurrences advance by 1 UTF-16 code
    // unit (`0x00bad776..=0x00bad77f` -> `0x00bad9d5`, overlapping scan: `"aaaa"/"aa"` hits 0, 1, 2);
    // when omitted (`None`), replacements advance past the matched `old_u16.len()` non-overlappingly.
    if let Some(inst) = target_instance {
        let mut scan = 0usize;
        let mut occ = 0i32;
        while scan + old_u16.len() <= text_u16.len() {
            if let Some(rel) = text_u16[scan..]
                .windows(old_u16.len())
                .position(|w| w == old_u16.as_slice())
            {
                let hit = scan + rel;
                occ += 1;
                if occ == inst {
                    let final_len = text_u16
                        .len()
                        .saturating_sub(old_u16.len())
                        .saturating_add(new_u16.len());
                    if final_len > 32_767 {
                        return CellValue::Error(ExcelError::Value);
                    }
                    let mut out_u16: Vec<u16> = Vec::with_capacity(final_len);
                    out_u16.extend_from_slice(&text_u16[..hit]);
                    out_u16.extend_from_slice(&new_u16);
                    out_u16.extend_from_slice(&text_u16[hit + old_u16.len()..]);
                    return CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(
                        &out_u16,
                    ));
                }
                scan = hit + 1;
            } else {
                break;
            }
        }
        return CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&text_u16));
    }

    let mut out_u16: Vec<u16> = Vec::with_capacity(text_u16.len());
    let mut pos = 0usize;
    while pos + old_u16.len() <= text_u16.len() {
        if let Some(rel) = text_u16[pos..]
            .windows(old_u16.len())
            .position(|w| w == old_u16.as_slice())
        {
            let hit = pos + rel;
            if out_u16.len().saturating_add(hit - pos) > 32_767 {
                return CellValue::Error(ExcelError::Value);
            }
            out_u16.extend_from_slice(&text_u16[pos..hit]);
            if out_u16.len().saturating_add(new_u16.len()) > 32_767 {
                return CellValue::Error(ExcelError::Value);
            }
            out_u16.extend_from_slice(&new_u16);
            pos = hit + old_u16.len();
        } else {
            break;
        }
    }
    let tail_len = text_u16.len() - pos;
    if out_u16.len().saturating_add(tail_len) > 32_767 {
        return CellValue::Error(ExcelError::Value);
    }
    out_u16.extend_from_slice(&text_u16[pos..]);
    CellValue::Text(super::excel_formula_xll_calc::excel_utf16_to_str(&out_u16))
}

fn fn_exact(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let a = match coerce_to_text(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    let b = match coerce_to_text(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(s) => s,
        Err(e) => return CellValue::Error(e),
    };
    CellValue::Bool(
        super::excel_formula_xll_calc::excel_str_to_utf16(&a)
            == super::excel_formula_xll_calc::excel_str_to_utf16(&b),
    )
}

// --- Wildcard Matching (UTF-16 Code Units & Win32 CompareStringW Collation Equality) ---

#[derive(Clone)]
pub(crate) enum WildTok {
    AnyMany,
    AnyOne,
    Lit(Vec<u16>),
}

pub(crate) fn parse_wildcard_tokens(pattern: &str) -> Vec<WildTok> {
    let units = super::excel_formula_xll_calc::excel_str_to_utf16(pattern);
    let mut toks: Vec<WildTok> = Vec::new();
    let mut lit: Vec<u16> = Vec::new();
    let mut i = 0usize;
    while i < units.len() {
        match units[i] {
            0x007E => {
                // '~' escape
                if i + 1 < units.len() {
                    lit.push(units[i + 1]);
                    i += 2;
                } else {
                    i += 1;
                }
            }
            0x002A => {
                // '*'
                if !lit.is_empty() {
                    toks.push(WildTok::Lit(std::mem::take(&mut lit)));
                }
                if !matches!(toks.last(), Some(WildTok::AnyMany)) {
                    toks.push(WildTok::AnyMany);
                }
                i += 1;
            }
            0x003F => {
                // '?'
                if !lit.is_empty() {
                    toks.push(WildTok::Lit(std::mem::take(&mut lit)));
                }
                toks.push(WildTok::AnyOne);
                i += 1;
            }
            other => {
                lit.push(other);
                i += 1;
            }
        }
    }
    if !lit.is_empty() {
        toks.push(WildTok::Lit(lit));
    }
    toks
}

pub(crate) fn eq_char_ci(a: char, b: char) -> bool {
    a == b || a.to_lowercase().eq(b.to_lowercase())
}

pub(crate) fn wildcard_match_ci(pattern: &str, text: &str) -> bool {
    let p = parse_wildcard_tokens(pattern);
    let t = super::excel_formula_xll_calc::excel_str_to_utf16(text);
    wildcard_match_tokens(&p, &t, true)
}

pub(crate) fn wildcard_prefix_match_ci(pattern_tokens: &[WildTok], text_slice: &[u16]) -> bool {
    wildcard_match_tokens(pattern_tokens, text_slice, false)
}

fn wildcard_match_tokens(p: &[WildTok], t: &[u16], full_match: bool) -> bool {
    let mut pi = 0usize;
    let mut ti = 0usize;
    let mut star_pi: Option<usize> = None;
    let mut star_ti = 0usize;

    loop {
        if !full_match && pi == p.len() {
            return true;
        }
        if pi < p.len() {
            match &p[pi] {
                WildTok::AnyMany => {
                    star_pi = Some(pi);
                    star_ti = ti;
                    pi += 1;
                    continue;
                }
                WildTok::AnyOne if ti < t.len() => {
                    pi += 1;
                    ti += 1;
                    continue;
                }
                WildTok::Lit(run)
                    if ti + run.len() <= t.len()
                        && super::excel_formula_xll_calc::excel_compare_text_ci_u16(
                            run,
                            &t[ti..ti + run.len()],
                        ) == Ordering::Equal =>
                {
                    pi += 1;
                    ti += run.len();
                    continue;
                }
                _ => {}
            }
        } else if ti == t.len() {
            return true;
        }

        if let Some(sp) = star_pi {
            if star_ti < t.len() {
                star_ti += 1;
                ti = star_ti;
                pi = sp + 1;
                continue;
            }
        }
        return false;
    }
}

// ============================================================================
// Pure Integer 1900 / 1904 Date / Time Functions (shared via crate::format)
// ============================================================================

fn fn_today(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if !args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    CellValue::Number(today_serial(ctx.date_1904()) as f64)
}

fn fn_now(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if !args.is_empty() {
        return CellValue::Error(ExcelError::Value);
    }
    CellValue::Number(now_serial(ctx.date_1904()))
}

fn fn_date(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    // Exact `Excel_DATE` (`0x00af0c8c`, `ev_d1c36ed989a74`): coerces `(y, m, d)` via `excel_coerce_i32_2p31` (`floor`).
    let coerce_part = |arg: Option<&Expr>| -> Result<i64, ExcelError> {
        let raw = coerce_to_number_in_epoch(&eval_arg_scalar(arg, ctx), ctx.date_1904())?;
        if !raw.is_finite() || !(-2_147_483_648.0..2_147_483_648.0).contains(&raw) {
            return Err(ExcelError::Num);
        }
        Ok(super::excel_formula_xll_calc::excel_coerce_i32_2p31(raw) as i64)
    };
    let y = match coerce_part(args[0].as_ref()) {
        Ok(n) => n,
        Err(e) => return CellValue::Error(e),
    };
    let m = match coerce_part(args[1].as_ref()) {
        Ok(n) => n,
        Err(e) => return CellValue::Error(e),
    };
    let d = match coerce_part(args[2].as_ref()) {
        Ok(n) => n,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_date_serial(y, m, d, ctx.date_1904()) {
        Ok(s) => CellValue::Number(s as f64),
        Err(e) => CellValue::Error(map_calc_err_fn(e)),
    }
}

fn fn_datedif(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let date_1904 = ctx.date_1904();
    let coerce_datedif_arg = |val: &CellValue| -> Result<i64, ExcelError> {
        match val {
            CellValue::Bool(b) => Ok(if *b { 1 } else { 0 }),
            _ => super::functions_db_info::coerce_to_date_serial(val, date_1904),
        }
    };
    let start_s = match coerce_datedif_arg(&eval_arg_scalar(args[0].as_ref(), ctx)) {
        Ok(n) => n,
        Err(e) => return CellValue::Error(e),
    };
    let end_s = match coerce_datedif_arg(&eval_arg_scalar(args[1].as_ref(), ctx)) {
        Ok(n) => n,
        Err(e) => return CellValue::Error(e),
    };
    let unit = match coerce_to_text(&eval_arg_scalar(args[2].as_ref(), ctx)) {
        Ok(u) => u,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_datedif(start_s, end_s, &unit, date_1904) {
        Ok(v) => CellValue::Number(v as f64),
        Err(e) => CellValue::Error(map_calc_err_fn(e)),
    }
}

fn fn_time(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 3 {
        return CellValue::Error(ExcelError::Value);
    }
    let h =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[0].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    let m =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    let s =
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[2].as_ref(), ctx), ctx.date_1904()) {
            Ok(n) => n,
            Err(e) => return CellValue::Error(e),
        };
    match super::excel_formula_xll_calc::excel_time_f64(h, m, s) {
        Ok(v) => CellValue::Number(v),
        Err(e) => CellValue::Error(map_calc_err_fn(e)),
    }
}

fn fn_datevalue(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    let s = match val {
        CellValue::Text(t) => t,
        CellValue::Error(e) => return CellValue::Error(e),
        _ => return CellValue::Error(ExcelError::Value),
    };
    // Exact EXCEL.EXE 0x00babf00 / 20468 `0x00bac5e6..=0x00bac5f4` -> `0x02301bfd` -> `0x006bd0f7`
    match super::functions_db_info::parse_datetime_text_f64(
        s.trim_start_matches(' '),
        ctx.date_1904(),
    ) {
        Ok(Some((full, _, _))) => CellValue::Number(normalize_zero(full.floor())),
        Ok(None) => CellValue::Error(ExcelError::Value),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_timevalue(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    let s = match val {
        CellValue::Text(t) => t,
        CellValue::Error(e) => return CellValue::Error(e),
        _ => return CellValue::Error(ExcelError::Value),
    };
    // Exact EXCEL.EXE 0x00babf00 / 20468 `0x00bac5e6..=0x00bac5f4` -> `0x02301bfd` -> `0x00754c00`
    match super::functions_db_info::parse_datetime_text_f64(
        s.trim_start_matches(' '),
        ctx.date_1904(),
    ) {
        Ok(Some((full, _, _))) => {
            let frac = super::excel_formula_xll_calc::excel_sub_f64_x87(full, full.floor());
            CellValue::Number(normalize_zero(frac))
        }
        Ok(None) => CellValue::Error(ExcelError::Value),
        Err(e) => CellValue::Error(e),
    }
}

fn eval_serial_int(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> Result<i64, ExcelError> {
    if args.len() != 1 {
        return Err(ExcelError::Value);
    }
    let n = super::functions_db_info::coerce_to_datetime_serial_f64(
        &eval_arg_scalar(args[0].as_ref(), ctx),
        ctx.date_1904(),
    )?;
    let max_serial = max_serial_for_epoch(ctx.date_1904());
    if !n.is_finite() || n < 0.0 || n >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    Ok(n.floor() as i64)
}

fn fn_year(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    match eval_serial_int(args, ctx).and_then(|s| serial_to_date(s, ctx.date_1904())) {
        Ok((y, _, _)) => CellValue::Number(y as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_month(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    match eval_serial_int(args, ctx).and_then(|s| serial_to_date(s, ctx.date_1904())) {
        Ok((_, m, _)) => CellValue::Number(m as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_day(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    match eval_serial_int(args, ctx).and_then(|s| serial_to_date(s, ctx.date_1904())) {
        Ok((_, _, d)) => CellValue::Number(d as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_hour(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match super::functions_db_info::coerce_to_datetime_serial_f64(
        &eval_arg_scalar(args[0].as_ref(), ctx),
        ctx.date_1904(),
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match serial_to_hms(n, ctx.date_1904()) {
        Ok((h, _, _)) => CellValue::Number(h as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_minute(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match super::functions_db_info::coerce_to_datetime_serial_f64(
        &eval_arg_scalar(args[0].as_ref(), ctx),
        ctx.date_1904(),
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match serial_to_hms(n, ctx.date_1904()) {
        Ok((_, m, _)) => CellValue::Number(m as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_second(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match super::functions_db_info::coerce_to_datetime_serial_f64(
        &eval_arg_scalar(args[0].as_ref(), ctx),
        ctx.date_1904(),
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match serial_to_hms(n, ctx.date_1904()) {
        Ok((_, _, s)) => CellValue::Number(s as f64),
        Err(e) => CellValue::Error(e),
    }
}

fn fn_weekday(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    if args.is_empty() || args.len() > 2 {
        return CellValue::Error(ExcelError::Value);
    }
    let n = match super::functions_db_info::coerce_to_datetime_serial_f64(
        &eval_arg_scalar(args[0].as_ref(), ctx),
        ctx.date_1904(),
    ) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    let date_1904 = ctx.date_1904();
    let max_serial = max_serial_for_epoch(date_1904);
    if !n.is_finite() || n < 0.0 || n >= (max_serial + 1) as f64 {
        return CellValue::Error(ExcelError::Num);
    }
    let serial = n.floor() as i64;
    let ret_type = if args.len() == 2 {
        match coerce_to_number_in_epoch(&eval_arg_scalar(args[1].as_ref(), ctx), ctx.date_1904()) {
            Ok(v) => v.trunc() as i64,
            Err(e) => return CellValue::Error(e),
        }
    } else {
        1
    };

    let sun0 = match weekday_sun0(serial, date_1904) {
        Ok(w) => w,
        Err(e) => return CellValue::Error(e),
    };
    let out = match ret_type {
        1 | 17 => sun0 + 1,
        2 | 11 => ((sun0 + 6) % 7) + 1,
        3 => (sun0 + 6) % 7,
        12 => ((sun0 + 5) % 7) + 1,
        13 => ((sun0 + 4) % 7) + 1,
        14 => ((sun0 + 3) % 7) + 1,
        15 => ((sun0 + 2) % 7) + 1,
        16 => ((sun0 + 1) % 7) + 1,
        _ => return CellValue::Error(ExcelError::Num),
    };
    CellValue::Number(out as f64)
}

fn fn_edate(args: &[Option<Expr>], ctx: &EvalContext<'_>, end_of_month: bool) -> CellValue {
    if args.len() != 2 {
        return CellValue::Error(ExcelError::Value);
    }
    // P46-T03, P48-T08, P49-T07 (`EXCEL.EXE 20468` `ATP_ArgCoerce` `0x00eb19c4`, `0x00eb1a94`,
    // `ev_2104b94c74328299f34d3e0f4aa30fdbfe5caa13031399a1b08350c761ba8809`,
    // `ev_2f3dbaef704830a0854dfe0eba7763c35d2306ee1dcf969cce55ab93036bc0e2`):
    // evaluate & check omission strictly left-to-right so `EDATE(1/0,)` -> `#DIV/0!`.
    let (start_val, start_is_text) =
        super::functions_db_info::eval_atp_date_arg(args[0].as_ref(), ctx);
    let start_serial =
        match super::functions_db_info::coerce_to_date_serial(&start_val, ctx.date_1904()) {
            Ok(s) => s as f64,
            Err(e) => return CellValue::Error(e),
        };
    let months_val = match super::eval::eval_atp_req_scalar(args[1].as_ref(), ctx) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    if matches!(months_val, CellValue::Bool(_)) {
        return CellValue::Error(ExcelError::Value);
    }
    let months = match coerce_to_number_in_epoch(&months_val, ctx.date_1904()) {
        Ok(v) => v,
        Err(e) => return CellValue::Error(e),
    };
    match super::excel_formula_xll_calc::excel_edate_eomonth_with_text(
        start_serial,
        months,
        end_of_month,
        ctx.date_1904(),
        start_is_text,
    ) {
        Ok(s) => CellValue::Number(s),
        Err(e) => CellValue::Error(match e {
            super::excel_formula_xll_calc::CalcError::Div0 => ExcelError::Div0,
            super::excel_formula_xll_calc::CalcError::Value => ExcelError::Value,
            super::excel_formula_xll_calc::CalcError::Ref => ExcelError::Ref,
            super::excel_formula_xll_calc::CalcError::Name => ExcelError::Name,
            super::excel_formula_xll_calc::CalcError::Na => ExcelError::Na,
            super::excel_formula_xll_calc::CalcError::Null => ExcelError::Null,
            _ => ExcelError::Num,
        }),
    }
}

// ============================================================================
// Info Functions
// ============================================================================

#[derive(Clone, Copy)]
enum InfoKind {
    Number,
    Text,
    Logical,
    Error,
    Na,
}

fn fn_isblank(args: &[Option<Expr>], ctx: &EvalContext<'_>) -> CellValue {
    let Ok(arg_opt) = require_arg(args, 0) else {
        return CellValue::Error(ExcelError::Value);
    };
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let Some(expr) = arg_opt else {
        return CellValue::Bool(true);
    };
    match eval_expr(expr, ctx) {
        EvalValue::Missing => CellValue::Bool(true),
        EvalValue::Ref(r) if r.areas.len() == 1 && r.areas[0].sheet_indices.len() == 1 => {
            let a = &r.areas[0];
            if a.min_row == a.max_row && a.min_col == a.max_col {
                let val = resolve_cell(ctx, a.sheet_indices[0], a.min_row, a.min_col);
                CellValue::Bool(matches!(val, CellValue::Empty))
            } else {
                let scalar = eval_to_scalar(expr, ctx);
                CellValue::Bool(matches!(scalar, CellValue::Empty))
            }
        }
        EvalValue::Ref(_) => CellValue::Bool(false),
        // P39-T01: A 1x1 dynamic array containing `CellValue::Empty` (e.g. `INDEX(A4:A6,{2})`,
        // `XLOOKUP({"sigma39"},A1:A4,A5:A8)`) evaluates `ISBLANK(...) = TRUE`, whereas multi-cell
        // arrays and `RefArray` evaluate to `FALSE`.
        EvalValue::Array(rows) if rows.len() == 1 && rows[0].len() == 1 => {
            CellValue::Bool(matches!(rows[0][0], CellValue::Empty))
        }
        EvalValue::Array(_) | EvalValue::RefArray { .. } | EvalValue::Lambda(_) => {
            CellValue::Bool(false)
        }
        EvalValue::Scalar(v) => CellValue::Bool(matches!(v, CellValue::Empty)),
    }
}

fn fn_is_type(args: &[Option<Expr>], ctx: &EvalContext<'_>, kind: InfoKind) -> CellValue {
    if args.len() != 1 {
        return CellValue::Error(ExcelError::Value);
    }
    let val = eval_arg_scalar(args[0].as_ref(), ctx);
    let matched = match kind {
        InfoKind::Number => matches!(val, CellValue::Number(_)),
        InfoKind::Text => matches!(val, CellValue::Text(_)),
        InfoKind::Logical => matches!(val, CellValue::Bool(_)),
        InfoKind::Error => matches!(val, CellValue::Error(_)),
        InfoKind::Na => matches!(val, CellValue::Error(ExcelError::Na)),
    };
    CellValue::Bool(matched)
}
