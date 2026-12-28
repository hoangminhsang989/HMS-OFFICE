//! How Excel files say whether a formula works on whole ranges.
//!
//! HMS-ECELL always works out formulas the way Excel does since 2020: `=SUM(A1:A5*2)` takes all
//! five cells. A file keeps that only when the formula is marked as an array formula. Without the
//! mark Excel takes one cell of the range and shows `=SUM(@A1:A5*2)`.

use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::sync::OnceLock;

use super::ast::{
    BinaryOp, Expr, PostfixOp, SheetRefTarget, StructuredRefSection, StructuredRefSpec, UnaryOp,
};
use super::eval::{
    format_r1c1_axis_str, format_r1c1_coord_str, format_ref_coord_str, format_sheet_target_prefix,
};
use super::parser::{format_structured_ref, parse_formula};
use crate::grid::{CellCoord, Workbook};

/// What a place in a formula takes: a reference, one value, or an array.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Class {
    Ref,
    Value,
    Array,
}

/// Where an expression stands. `op_array`: a calculation here works on whole ranges.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Want {
    pub class: Class,
    pub op_array: bool,
}

impl Want {
    pub(crate) const VALUE: Want = Want {
        class: Class::Value,
        op_array: false,
    };
    pub(crate) const REF: Want = Want {
        class: Class::Ref,
        op_array: false,
    };
    pub(crate) const ARRAY: Want = Want {
        class: Class::Array,
        op_array: true,
    };

    /// What the operands of a calculation standing here take.
    pub(crate) fn operand(self, array_formula: bool) -> Want {
        if array_formula || self.op_array || self.class == Class::Array {
            Want::ARRAY
        } else {
            Want::VALUE
        }
    }
}

/// Classes of arguments and result as Excel 365 writes them, read from files it saved. One letter
/// per argument (`R`, `V`, `A`), the last two repeat: arguments of an ordinary formula, the same
/// for a calculation in that place, arguments inside an array, result, functions.
type Row = (&'static str, &'static str, &'static str, char, &'static str);

#[rustfmt::skip]
const CLASSES: &[Row] = &[
    ("V", "V", "A", 'V', "ABS ACOS ACOSH ACOT ACOTH ADDRESS ARABIC ASC ASIN ASINH ATAN ATAN2 ATANH BAHTTEXT \
         BASE BETA.DIST BETA.INV BETADIST BETAINV BINOM.DIST BINOM.DIST.RANGE BINOM.INV \
         BINOMDIST BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING CEILING.MATH \
         CEILING.PRECISE CHAR CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT \
         CLEAN CODE COMBIN COMBINA CONCATENATE CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T COS \
         COSH COT COTH CRITBINOM CSC CSCH DATE DATEDIF DATESTRING DATEVALUE DAY DAYS DAYS360 \
         DB DBCS DDB DECIMAL DEGREES DOLLAR ECMA.CEILING ENCODEURL ERROR.TYPE EVEN EXACT EXP \
         EXPON.DIST EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT FACT FDIST FIND FINDB FINV \
         FISHER FISHERINV FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FV GAMMA GAMMA.DIST GAMMA.INV \
         GAMMADIST GAMMAINV GAMMALN GAMMALN.PRECISE GAUSS HOUR HYPGEOM.DIST HYPGEOMDIST INFO \
         INT IPMT ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING \
         ISOWEEKNUM ISPMT ISTEXT ISTHAIDIGIT LEFT LEFTB LEN LENB LN LOG LOG10 LOGINV \
         LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOWER MID MIDB MINUTE MOD MONTH NEGBINOM.DIST \
         NEGBINOMDIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST NORMINV NORMSDIST \
         NORMSINV NOT NPER NUMBERSTRING NUMBERVALUE ODD PDURATION PERMUT PERMUTATIONA PHI PMT \
         POISSON POISSON.DIST POWER PPMT PROPER PV RADIANS RATE REPLACE REPLACEB REPT RIGHT \
         RIGHTB ROMAN ROUND ROUNDBAHTDOWN ROUNDBAHTUP ROUNDDOWN ROUNDUP RRI SEARCH SEARCHB \
         SEC SECH SECOND SIGN SIN SINH SLN SQRT STANDARDIZE SUBSTITUTE SYD T.DIST T.DIST.2T \
         T.DIST.RT T.INV T.INV.2T TAN TANH TDIST TEXT THAIDAYOFWEEK THAIDIGIT THAIMONTHOFYEAR \
         THAINUMSOUND THAINUMSTRING THAISTRINGLENGTH THAIYEAR TIME TIMEVALUE TINV TRIM TRUNC \
         TYPE UNICHAR UNICODE UPPER USDOLLAR VALUE VALUETOTEXT VDB WEEKDAY WEIBULL \
         WEIBULL.DIST YEAR"),
    ("R", "V", "R", 'V', "ACCRINT ACCRINTM AMORDEGRC AMORLINC AND AREAS AVEDEV AVERAGE AVERAGEA BESSELI \
         BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT COLUMN COMPLEX CONCAT CONVERT COUNT \
         COUNTA COUNTBLANK COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT \
         CUMPRINC DAVERAGE DCOUNT DCOUNTA DEC2BIN DEC2HEX DEC2OCT DELTA DEVSQ DGET DISC DMAX \
         DMIN DOLLARDE DOLLARFR DPRODUCT DSTDEV DSTDEVP DSUM DURATION DVAR DVARP EDATE EFFECT \
         EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE FACTDOUBLE FORMULATEXT FVSCHEDULE GCD \
         GEOMEAN GESTEP HARMEAN HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMARGUMENT \
         IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER \
         IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM IMTAN INTRATE ISEVEN \
         ISFORMULA ISODD ISREF KURT LCM MAX MAXA MDURATION MEDIAN MIN MINA MROUND MULTINOMIAL \
         N NETWORKDAYS NOMINAL OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE \
         ODDLYIELD OR PHONETIC PRICE PRICEDISC PRICEMAT PRODUCT QUOTIENT RANDBETWEEN RECEIVED \
         ROW SERIESSUM SHEET SKEW SKEW.P SQRTPI STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA \
         SUM SUMSQ T TBILLEQ TBILLPRICE TBILLYIELD VAR VAR.P VAR.S VARA VARP VARPA WEEKNUM \
         WORKDAY XIRR XNPV XOR YEARFRAC YIELD YIELDDISC YIELDMAT"),
    ("A", "A", "A", 'V', "CHISQ.TEST CHITEST CORREL COVAR COVARIANCE.P COVARIANCE.S F.TEST FTEST INTERCEPT \
         MDETERM MODE MODE.SNGL PEARSON RSQ SLOPE STEYX SUMPRODUCT SUMX2MY2 SUMX2PY2 SUMXMY2"),
    ("RV", "V", "RA", 'V', "AVERAGEIF COUNTIF COUNTIFS LARGE PERCENTILE PERCENTILE.EXC PERCENTILE.INC QUARTILE \
         QUARTILE.EXC QUARTILE.INC SMALL SUMIF TRIMMEAN"),
    ("", "", "", 'V', "FALSE NA NOW PI RAND TODAY TRUE"),
    ("RRV", "V", "RRA", 'V', "AVERAGEIFS MAXIFS MINIFS NETWORKDAYS.INTL SUMIFS WORKDAY.INTL"),
    ("RVV", "V", "RAA", 'V', "PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC Z.TEST ZTEST"),
    ("V", "V", "V", 'A', "FIELDVALUE MUNIT RANDARRAY SEQUENCE STOCKHISTORY"),
    ("VR", "V", "AR", 'V', "IFNA RANK RANK.AVG RANK.EQ"),
    ("", "", "", 'R', "COUNTER RECURSE TESTFUNCTIONBEGIN"),
    ("A", "A", "A", 'A', "MINVERSE MMULT MODE.MULT"),
    ("AAVV", "AAVV", "A", 'V', "PROB T.TEST TTEST"),
    ("R", "A", "R", 'V', "COLUMNS ROWS SHEETS"),
    ("VRR", "V", "ARR", 'V', "MATCH NPV SUBTOTAL"),
    ("R", "AAAV", "R", 'A', "GROWTH TREND"),
    ("R", "AAVV", "R", 'A', "LINEST LOGEST"),
    ("RRVV", "AAVV", "RRAA", 'V', "FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT"),
    ("VAA", "VAA", "A", 'V', "FORECAST FORECAST.LINEAR"),
    ("VR", "V", "VR", 'V', "CELL IFERROR"),
    ("VRR", "V", "VRR", 'R', "CHOOSE IF"),
    ("VRRV", "V", "VRRV", 'V', "HLOOKUP VLOOKUP"),
    ("VRRVV", "VAAVV", "ARRAA", 'V', "FORECAST.ETS FORECAST.ETS.CONFINT"),
    ("AAAV", "AAAV", "AAAV", 'A', "SORT"),
    ("AAV", "AAV", "AAV", 'A', "SORTBY"),
    ("AV", "AV", "A", 'V', "ARRAYTOTEXT"),
    ("AVV", "AVV", "AVV", 'A', "UNIQUE"),
    ("R", "A", "R", 'A', "FREQUENCY"),
    ("R", "R", "R", 'R', "SINGLE"),
    ("RRV", "AAV", "RRA", 'A', "FILTER"),
    ("RRVV", "V", "RRAA", 'V', "GETPIVOTDATA"),
    ("RV", "AV", "RA", 'V', "IRR"),
    ("RVRR", "V", "RARR", 'V', "TEXTJOIN"),
    ("RVV", "AVV", "RAA", 'V', "MIRR"),
    ("RVV", "AVV", "RVV", 'R', "INDEX"),
    ("RVV", "V", "RAA", 'R', "OFFSET"),
    ("V", "V", "A", 'A', "TRANSPOSE"),
    ("V", "V", "A", 'R', "INDIRECT"),
    ("V", "V", "V", 'V', "FILTERXML"),
    ("V", "V", "VA", 'V', "HYPERLINK"),
    ("VR", "V", "AR", 'R', "IFS"),
    ("VRR", "VAA", "ARR", 'V', "LOOKUP"),
    ("VRRRVV", "VAAVV", "VRRRVV", 'R', "XLOOKUP"),
    ("VRVV", "VAVV", "ARAA", 'V', "XMATCH"),
    ("VVRR", "V", "AARR", 'V', "AGGREGATE"),
    ("VVRVRVRR", "V", "AARARARR", 'R', "SWITCH"),
];

/// Newer functions whose result is a whole range, all of them with reference arguments.
const RANGE_RESULT: &str =
    "BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND GROUPBY HSTACK MAKEARRAY \
    MAP PIVOTBY REGEXEXTRACT SCAN TAKE TEXTSPLIT TOCOL TOROW TRIMRANGE VSTACK WRAPCOLS WRAPROWS";

/// Functions of the Analysis ToolPak: `.xls` calls them by name, as those of an add-in.
const TOOLPAK: &str =
    "ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX \
    BIN2OCT COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT \
    CUMPRINC DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT \
    EOMONTH ERF ERFC FACTDOUBLE FVSCHEDULE GCD GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS \
    IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT \
    IMREAL IMSIN IMSQRT IMSUB IMSUM INTRATE ISEVEN ISODD LCM MDURATION MROUND MULTINOMIAL \
    NETWORKDAYS NOMINAL OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD \
    PRICE PRICEDISC PRICEMAT QUOTIENT RANDBETWEEN RECEIVED SERIESSUM SQRTPI TBILLEQ \
    TBILLPRICE TBILLYIELD WEEKNUM WORKDAY XIRR XNPV YEARFRAC YIELD YIELDDISC YIELDMAT";

/// Functions that Excel works out again on every change.
const VOLATILE: &str =
    "CELL FORMULATEXT INDIRECT INFO NOW OFFSET RAND RANDARRAY RANDBETWEEN SHEET SHEETS TODAY";

fn listed(list: &str, upper: &str) -> bool {
    list.split_ascii_whitespace().any(|n| n == upper)
}

pub(crate) fn is_toolpak_function(upper: &str) -> bool {
    listed(TOOLPAK, upper)
}

/// Name without `_xlfn.` and the like, in capitals.
fn bare_upper(name: &str) -> String {
    name.rsplit("_xlfn.")
        .next()
        .unwrap_or(name)
        .trim_start_matches("_xlws.")
        .to_ascii_uppercase()
}

#[derive(Clone, Copy)]
pub(crate) struct Signature {
    ordinary: &'static str,
    calculation: &'static str,
    in_array: &'static str,
    result: Class,
}

fn class_of(letter: u8) -> Class {
    match letter {
        b'V' => Class::Value,
        b'A' => Class::Array,
        _ => Class::Ref,
    }
}

fn letter_at(pattern: &str, idx: usize) -> u8 {
    let p = pattern.as_bytes();
    match p.len() {
        0 => b'R',
        n if idx < n => p[idx],
        1 => p[0],
        n => p[n - 2 + (idx - n) % 2],
    }
}

pub(crate) fn signature(upper: &str) -> Signature {
    static TABLE: OnceLock<HashMap<&'static str, Signature>> = OnceLock::new();
    let table = TABLE.get_or_init(|| {
        let mut map = HashMap::new();
        for &(ordinary, calculation, in_array, result, names) in CLASSES {
            for name in names.split_ascii_whitespace() {
                map.insert(
                    name,
                    Signature {
                        ordinary,
                        calculation,
                        in_array,
                        result: class_of(result as u8),
                    },
                );
            }
        }
        map
    });
    table.get(upper).copied().unwrap_or(Signature {
        ordinary: "R",
        calculation: "V",
        in_array: "R",
        result: Class::Ref,
    })
}

impl Signature {
    /// Whether the arguments of a call standing at `want` are those of an array formula.
    fn uses_array_args(&self, want: Want, array_formula: bool) -> bool {
        array_formula
            || (self.result == Class::Value && (want.class == Class::Array || want.op_array))
    }

    pub(crate) fn arg(
        &self,
        upper: &str,
        idx: usize,
        count: usize,
        want: Want,
        array_formula: bool,
    ) -> Want {
        // The unpaired last argument of SWITCH is a result
        if upper == "SWITCH" && idx > 1 && idx + 1 == count && count.is_multiple_of(2) {
            return Want {
                class: Class::Ref,
                op_array: array_formula,
            };
        }
        let in_array = self.uses_array_args(want, array_formula);
        let letters = if in_array {
            self.in_array
        } else {
            self.ordinary
        };
        let class = class_of(letter_at(letters, idx));
        Want {
            class,
            op_array: in_array
                || class == Class::Array
                || (class == Class::Ref && letter_at(self.calculation, idx) == b'A'),
        }
    }

    /// Class of the result of a call standing at `want`.
    pub(crate) fn result_at(&self, want: Want, array_formula: bool) -> Class {
        match (want.class, self.result) {
            (Class::Ref, Class::Value) if array_formula || want.op_array => Class::Array,
            (Class::Ref, own) => own,
            (class, _) => class,
        }
    }
}

/// Workbook names that stand for more than one cell, in lower case.
pub(crate) type RangeNames = HashSet<String>;

pub(crate) fn range_names(wb: &Workbook) -> RangeNames {
    let mut found = RangeNames::new();
    // Twice, for a name that stands for another name
    for _ in 0..2 {
        for name in wb.defined_names() {
            let body = name.formula_or_ref.trim();
            if let Ok(expr) = parse_formula(body.strip_prefix('=').unwrap_or(body)) {
                if is_range(&expr, &found) || needs_array(&expr, &found) {
                    found.insert(name.name.to_lowercase());
                }
            }
        }
    }
    found
}

fn is_one_cell_of_table(spec: &StructuredRefSpec) -> bool {
    match spec.sections.as_slice() {
        [StructuredRefSection::ThisRow] => spec.col_end.is_none() || spec.col_end == spec.col_start,
        [StructuredRefSection::Headers | StructuredRefSection::Totals] => {
            spec.col_start.is_some() && (spec.col_end.is_none() || spec.col_end == spec.col_start)
        }
        _ => false,
    }
}

fn is_literal(arg: Option<&Option<Expr>>, value: f64) -> bool {
    matches!(arg, Some(Some(Expr::Number(n))) if *n == value)
}

/// Whether the expression can stand for more than one cell.
fn is_range(expr: &Expr, names: &RangeNames) -> bool {
    let any = |args: &[Option<Expr>]| args.iter().flatten().any(|a| is_range(a, names));
    match expr {
        Expr::RangeRef { start, end, .. } => start.row != end.row || start.col != end.col,
        Expr::ColRange { .. }
        | Expr::RowRange { .. }
        | Expr::R1C1Range { .. }
        | Expr::R1C1ColRange { .. }
        | Expr::R1C1RowRange { .. }
        | Expr::Intersect(..)
        | Expr::Range(..) => true,
        Expr::StructuredRef { spec, .. } => !is_one_cell_of_table(spec),
        Expr::Name(name) | Expr::ScopedName { name, .. } => names.contains(&name.to_lowercase()),
        Expr::Paren(inner) => is_range(inner, names),
        Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        } => true,
        Expr::Call { name, args } => {
            let up = bare_upper(name);
            match up.as_str() {
                "INDEX" => {
                    is_literal(args.get(1), 0.0)
                        || is_literal(args.get(2), 0.0)
                        || matches!(args.get(1), Some(None))
                        || matches!(args.get(2), Some(None))
                }
                "OFFSET" => match (args.get(3), args.get(4)) {
                    (None, None) => args[..1].iter().flatten().any(|a| is_range(a, names)),
                    _ => !(is_literal(args.get(3), 1.0) && is_literal(args.get(4), 1.0)),
                },
                "INDIRECT" => true,
                "IF" => any(args.get(1..).unwrap_or_default()),
                "CHOOSE" => any(args.get(1..).unwrap_or_default()),
                "IFS" => args
                    .iter()
                    .skip(1)
                    .step_by(2)
                    .flatten()
                    .any(|a| is_range(a, names)),
                "SWITCH" => any(args.get(2..).unwrap_or_default()),
                "XLOOKUP" => match args.get(2) {
                    Some(Some(Expr::RangeRef { start, end, .. })) => {
                        start.row != end.row && start.col != end.col
                    }
                    _ => false,
                },
                "ROW" | "COLUMN" => any(args),
                "LET" => args.last().is_some_and(|a| any(std::slice::from_ref(a))),
                _ => signature(&up).result == Class::Array || listed(RANGE_RESULT, &up),
            }
        }
        _ => false,
    }
}

/// Names declared by `LET`/`LAMBDA` that can stand for a range, added to the known names.
fn with_declared<'n>(
    upper: &str,
    args: &[Option<Expr>],
    names: &'n RangeNames,
) -> Cow<'n, RangeNames> {
    let mut all = Cow::Borrowed(names);
    let last = args.len().saturating_sub(1);
    match upper {
        "LET" => {
            for pair in args[..last].chunks(2) {
                if let [Some(Expr::Name(name)), Some(value)] = pair {
                    if is_range(value, &all) || has_range_operand(value, &all) {
                        all.to_mut().insert(name.to_lowercase());
                    }
                }
            }
        }
        "LAMBDA" => {
            for arg in &args[..last] {
                if let Some(Expr::Name(name)) = arg {
                    all.to_mut().insert(name.to_lowercase());
                }
            }
        }
        _ => {}
    }
    all
}

fn has_range_operand(expr: &Expr, names: &RangeNames) -> bool {
    match expr {
        Expr::Paren(e) | Expr::Unary { expr: e, .. } => {
            is_range(e, names) || has_range_operand(e, names)
        }
        Expr::Binary { left, right, .. } => [left, right]
            .into_iter()
            .any(|e| is_range(e, names) || has_range_operand(e, names)),
        _ => false,
    }
}

/// Calls `at` for every part that stands where one value is taken, in an ordinary formula, and
/// puts there what it returns.
fn visit_values(
    expr: &mut Expr,
    want: Want,
    names: &RangeNames,
    at: &mut dyn FnMut(&mut Expr, &RangeNames),
) {
    if let Expr::Paren(inner) = expr {
        return visit_values(inner, want, names, at);
    }
    let operand = want.operand(false);
    match expr {
        Expr::Unary {
            op: UnaryOp::ImplicitIntersect,
            expr: inner,
        } => visit_values(inner, Want::REF, names, at),
        Expr::Unary { expr: inner, .. }
        | Expr::Postfix {
            op: PostfixOp::Percent,
            expr: inner,
        } => visit_values(inner, operand, names, at),
        Expr::Postfix { expr: inner, .. } => visit_values(inner, Want::REF, names, at),
        Expr::Binary { left, right, .. } => {
            visit_values(left, operand, names, at);
            visit_values(right, operand, names, at);
        }
        Expr::Intersect(l, r) | Expr::Range(l, r) => {
            visit_values(l, Want::REF, names, at);
            visit_values(r, Want::REF, names, at);
        }
        Expr::Union(items) => {
            for item in items {
                visit_values(item, Want::REF, names, at);
            }
        }
        Expr::Call { name, args } => {
            let up = bare_upper(name);
            let sig = signature(&up);
            let count = args.len();
            let declared = matches!(up.as_str(), "LET" | "LAMBDA")
                .then(|| with_declared(&up, args, names).into_owned());
            let inner = declared.as_ref().unwrap_or(names);
            for (i, arg) in args.iter_mut().enumerate() {
                if let Some(arg) = arg {
                    visit_values(arg, sig.arg(&up, i, count, want, false), inner, at);
                }
            }
        }
        Expr::DynamicCall { callee, args } => {
            visit_values(callee, Want::REF, names, at);
            for arg in args.iter_mut().flatten() {
                visit_values(arg, Want::REF, names, at);
            }
        }
        _ => {}
    }
    let takes_one = match expr {
        // These give one value unless they stand in an array
        Expr::Call { name, .. } if matches!(bare_upper(name).as_str(), "ROW" | "COLUMN") => {
            want.class != Class::Array && !want.op_array
        }
        _ => want.class == Class::Value,
    };
    if takes_one {
        at(expr, names);
    }
}

/// Whether Excel must be told that the formula works on whole ranges.
pub(crate) fn needs_array(expr: &Expr, names: &RangeNames) -> bool {
    let mut found = false;
    visit_values(&mut expr.clone(), Want::VALUE, names, &mut |e, names| {
        found |= is_range(e, names);
    });
    found
}

/// A formula as a file should hold it: `true` when it is an array formula. In an ordinary formula
/// an `@` that Excel would show anyway is left out, as Excel does.
pub(crate) fn for_file(expr: &Expr, names: &RangeNames) -> (Expr, bool) {
    let mut expr = expr.clone();
    if needs_array(&expr, names) {
        return (expr, true);
    }
    visit_values(&mut expr, Want::VALUE, names, &mut |e, _| {
        if let Expr::Unary {
            op: UnaryOp::ImplicitIntersect,
            expr: inner,
        } = e
        {
            *e = std::mem::replace(inner, Expr::Bool(false));
        }
    });
    (expr, false)
}

/// Text of an ordinary formula from a file, with `@` wherever Excel takes one cell of a range.
/// `None`: nothing to mark.
pub(crate) fn mark_intersections(formula: &str, names: &RangeNames) -> Option<String> {
    if names.is_empty() && !formula.contains([':', '[']) {
        return None;
    }
    let mut expr = parse_formula(formula).ok()?;
    let mut changed = false;
    visit_values(&mut expr, Want::VALUE, names, &mut |e, names| {
        let certain = match e {
            Expr::RangeRef { .. }
            | Expr::ColRange { .. }
            | Expr::RowRange { .. }
            | Expr::StructuredRef { .. }
            | Expr::Name(_)
            | Expr::ScopedName { .. } => is_range(e, names),
            Expr::Call { name, args } => {
                let up = bare_upper(name);
                match up.as_str() {
                    "ROW" | "COLUMN" => is_range(e, names),
                    // Single unless it is given an array
                    "MUNIT" | "FIELDVALUE" | "STOCKHISTORY" => false,
                    _ => !args.is_empty() && signature(&up).result == Class::Array,
                }
            }
            _ => false,
        };
        if certain {
            let inner = std::mem::replace(e, Expr::Bool(false));
            *e = Expr::Unary {
                op: UnaryOp::ImplicitIntersect,
                expr: Box::new(inner),
            };
            changed = true;
        }
    });
    changed.then(|| format!("={}", formula_text(&expr, false)))
}

/// Marks the ordinary formulas of a workbook just read. An array formula has its cells noted.
pub(crate) fn mark_loaded_formulas(wb: &mut Workbook) {
    let names = range_names(wb);
    for ws in wb.sheets_mut() {
        let marked: Vec<(CellCoord, String)> = ws
            .iter_records()
            .filter(|(coord, _)| ws.spill_bounds(*coord).is_none())
            .filter_map(|(coord, rec)| {
                Some((coord, mark_intersections(rec.formula.as_deref()?, &names)?))
            })
            .collect();
        for (coord, formula) in marked {
            if let Some(mut rec) = ws.get_record(coord).cloned() {
                rec.formula = Some(formula);
                ws.set_record(coord, Some(rec));
            }
        }
    }
}

/// Text for an `.xlsx` file, and whether it is an array formula. `@x` and `x#` have no sign of
/// their own there: Excel refuses to open a file that holds them.
pub(crate) fn ooxml_text(formula: &str, names: &RangeNames) -> Option<(Option<String>, bool)> {
    if names.is_empty() && !formula.contains([':', '[', '@', '#', '(']) {
        return None;
    }
    let expr = parse_formula(formula).ok()?;
    let (expr, array) = for_file(&expr, names);
    let text = (formula.contains(['@', '#']) && has_sign(&parse_formula(formula).ok()?))
        .then(|| format!("={}", formula_text(&expr, true)));
    Some((text, array))
}

/// The text with `@x` and `x#` as the calls an `.xlsx` file has, for names and rules.
pub(crate) fn signs_as_calls(formula: &str) -> Cow<'_, str> {
    if !formula.contains(['@', '#']) {
        return Cow::Borrowed(formula);
    }
    let eq = if formula.trim_start().starts_with('=') {
        "="
    } else {
        ""
    };
    match parse_formula(formula) {
        Ok(expr) if has_sign(&expr) => Cow::Owned(format!("{eq}{}", formula_text(&expr, true))),
        _ => Cow::Borrowed(formula),
    }
}

/// Whether `@` in front of the text holds for all of it.
pub(crate) fn is_single_operand(text: &str) -> bool {
    !matches!(
        parse_formula(text),
        Err(_)
            | Ok(Expr::Binary { .. }
                | Expr::Unary { .. }
                | Expr::Union(_)
                | Expr::Postfix {
                    op: PostfixOp::Percent,
                    ..
                })
    )
}

fn has_sign(expr: &Expr) -> bool {
    let any = |args: &[Option<Expr>]| args.iter().flatten().any(has_sign);
    match expr {
        Expr::Unary {
            op: UnaryOp::ImplicitIntersect,
            ..
        }
        | Expr::Postfix {
            op: PostfixOp::SpillRange,
            ..
        } => true,
        Expr::Unary { expr, .. } | Expr::Postfix { expr, .. } | Expr::Paren(expr) => has_sign(expr),
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => has_sign(left) || has_sign(right),
        Expr::Union(items) => items.iter().any(has_sign),
        Expr::Call { args, .. } => any(args),
        Expr::DynamicCall { callee, args } => has_sign(callee) || any(args),
        _ => false,
    }
}

pub(crate) fn is_volatile(expr: &Expr) -> bool {
    let any = |args: &[Option<Expr>]| args.iter().flatten().any(is_volatile);
    match expr {
        Expr::Unary { expr, .. } | Expr::Postfix { expr, .. } | Expr::Paren(expr) => {
            is_volatile(expr)
        }
        Expr::Binary { left, right, .. }
        | Expr::Intersect(left, right)
        | Expr::Range(left, right) => is_volatile(left) || is_volatile(right),
        Expr::Union(items) => items.iter().any(is_volatile),
        Expr::Call { name, args } => listed(VOLATILE, &bare_upper(name)) || any(args),
        Expr::DynamicCall { callee, args } => is_volatile(callee) || any(args),
        _ => false,
    }
}

/// Text of a formula, without `=`. `ooxml`: `@x` and `x#` as the calls an `.xlsx` file has.
pub(crate) fn formula_text(expr: &Expr, ooxml: bool) -> String {
    let mut out = String::new();
    write_expr(expr, ooxml, &mut out);
    out
}

fn write_number(n: f64, out: &mut String) {
    let size = n.abs();
    let _ = if n == 0.0 || (1e-5..1e15).contains(&size) {
        write!(out, "{n}")
    } else {
        write!(out, "{n:E}")
    };
}

fn write_args(args: &[Option<Expr>], ooxml: bool, out: &mut String) {
    out.push('(');
    for (i, arg) in args.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        if let Some(arg) = arg {
            write_expr(arg, ooxml, out);
        }
    }
    out.push(')');
}

fn write_col(col: u16, abs: bool, out: &mut String) {
    if abs {
        out.push('$');
    }
    out.push_str(&crate::biff::formula_rpn::col_to_letters(col as u32));
}

fn write_row(row: u32, abs: bool, out: &mut String) {
    if abs {
        out.push('$');
    }
    let _ = write!(out, "{}", row + 1);
}

fn write_expr(expr: &Expr, ooxml: bool, out: &mut String) {
    let sheet_prefix = |sheet: &SheetRefTarget| format_sheet_target_prefix(sheet);
    match expr {
        Expr::Number(n) => write_number(*n, out),
        Expr::Text(s) => {
            let _ = write!(out, "\"{}\"", s.replace('"', "\"\""));
        }
        Expr::Bool(b) => out.push_str(if *b { "TRUE" } else { "FALSE" }),
        Expr::Error(e) => out.push_str(e.as_str()),
        Expr::Name(name) => out.push_str(name),
        Expr::ScopedName { sheet, name } => {
            out.push_str(&sheet_prefix(sheet));
            out.push_str(name);
        }
        Expr::ArrayLit(rows) => {
            out.push('{');
            for (r, row) in rows.iter().enumerate() {
                if r > 0 {
                    out.push(';');
                }
                for (c, item) in row.iter().enumerate() {
                    if c > 0 {
                        out.push(',');
                    }
                    write_expr(item, ooxml, out);
                }
            }
            out.push('}');
        }
        Expr::CellRef { sheet, coord } => {
            out.push_str(&sheet_prefix(sheet));
            out.push_str(&format_ref_coord_str(*coord));
        }
        Expr::RangeRef { sheet, start, end } => {
            out.push_str(&sheet_prefix(sheet));
            out.push_str(&format_ref_coord_str(*start));
            out.push(':');
            out.push_str(&format_ref_coord_str(*end));
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            abs_start,
            abs_end,
        } => {
            out.push_str(&sheet_prefix(sheet));
            write_col(*start_col, *abs_start, out);
            out.push(':');
            write_col(*end_col, *abs_end, out);
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            abs_start,
            abs_end,
        } => {
            out.push_str(&sheet_prefix(sheet));
            write_row(*start_row, *abs_start, out);
            out.push(':');
            write_row(*end_row, *abs_end, out);
        }
        Expr::R1C1Ref { sheet, coord } => {
            out.push_str(&sheet_prefix(sheet));
            out.push_str(&format_r1c1_coord_str(*coord));
        }
        Expr::R1C1Range { sheet, start, end } => {
            out.push_str(&sheet_prefix(sheet));
            out.push_str(&format_r1c1_coord_str(*start));
            out.push(':');
            out.push_str(&format_r1c1_coord_str(*end));
        }
        Expr::R1C1ColRange { sheet, start, end } | Expr::R1C1RowRange { sheet, start, end } => {
            let tag = if matches!(expr, Expr::R1C1ColRange { .. }) {
                'C'
            } else {
                'R'
            };
            out.push_str(&sheet_prefix(sheet));
            out.push_str(&format_r1c1_axis_str(tag, *start));
            if start != end {
                out.push(':');
                out.push_str(&format_r1c1_axis_str(tag, *end));
            }
        }
        Expr::StructuredRef { sheet, table, spec } => {
            out.push_str(&format_structured_ref(sheet, table.as_deref(), spec));
        }
        Expr::Paren(inner) => {
            // A union brings its own parentheses
            let own = !matches!(**inner, Expr::Union(_));
            if own {
                out.push('(');
            }
            write_expr(inner, ooxml, out);
            if own {
                out.push(')');
            }
        }
        Expr::Unary { op, expr } => match op {
            UnaryOp::Plus => {
                out.push('+');
                write_expr(expr, ooxml, out);
            }
            UnaryOp::Minus => {
                out.push('-');
                write_expr(expr, ooxml, out);
            }
            UnaryOp::ImplicitIntersect if ooxml => {
                out.push_str("_xlfn.SINGLE(");
                write_expr(expr, ooxml, out);
                out.push(')');
            }
            UnaryOp::ImplicitIntersect => {
                out.push('@');
                write_expr(expr, ooxml, out);
            }
        },
        Expr::Postfix { op, expr } => match op {
            PostfixOp::Percent => {
                write_expr(expr, ooxml, out);
                out.push('%');
            }
            PostfixOp::SpillRange if ooxml => {
                out.push_str("_xlfn.ANCHORARRAY(");
                write_expr(expr, ooxml, out);
                out.push(')');
            }
            PostfixOp::SpillRange => {
                write_expr(expr, ooxml, out);
                out.push('#');
            }
        },
        Expr::Binary { op, left, right } => {
            write_expr(left, ooxml, out);
            out.push_str(match op {
                BinaryOp::Power => "^",
                BinaryOp::Mul => "*",
                BinaryOp::Div => "/",
                BinaryOp::Add => "+",
                BinaryOp::Sub => "-",
                BinaryOp::Concat => "&",
                BinaryOp::Eq => "=",
                BinaryOp::Ne => "<>",
                BinaryOp::Lt => "<",
                BinaryOp::Le => "<=",
                BinaryOp::Gt => ">",
                BinaryOp::Ge => ">=",
            });
            write_expr(right, ooxml, out);
        }
        Expr::Intersect(l, r) => {
            write_expr(l, ooxml, out);
            out.push(' ');
            write_expr(r, ooxml, out);
        }
        Expr::Range(l, r) => {
            write_expr(l, ooxml, out);
            out.push(':');
            write_expr(r, ooxml, out);
        }
        Expr::Union(items) => {
            out.push('(');
            for (i, item) in items.iter().enumerate() {
                if i > 0 {
                    out.push(',');
                }
                write_expr(item, ooxml, out);
            }
            out.push(')');
        }
        Expr::Call { name, args } => {
            out.push_str(name);
            write_args(args, ooxml, out);
        }
        Expr::DynamicCall { callee, args } => {
            write_expr(callee, ooxml, out);
            write_args(args, ooxml, out);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn needs(formula: &str) -> bool {
        let names: RangeNames = ["vung".to_string()].into();
        needs_array(&parse_formula(formula).unwrap(), &names)
    }

    #[test]
    fn array_formulas_are_told_from_ordinary_ones() {
        for f in [
            "=SUM(A1:A5*2)",
            "=SUM(IF(A1:A5>2,A1:A5))",
            "=SUM(--(LEN(A1:A5)=3))",
            "=A1:A3",
            "=vung*2",
            "=ROUND(MINVERSE(A1:B2),2)",
            "=INDEX(A1:B5,0,1)*2",
            "=SUM(ROW(A1:A5))",
            "=LET(x,A1:A5,SUM(x*2))",
            "=C1#*2",
            "=SUM(COUNTIF(A1:A5,B1:B3))",
        ] {
            assert!(needs(f), "{f}");
        }
        for f in [
            "=SUM(A1:A5)",
            "=SUMPRODUCT((A1:A5>2)*LEN(B1:B5))",
            "=LOOKUP(2,1/(ABS(A1:A5)=1),B1:B5)",
            "=INDEX(A1:A5,MATCH(3,B1:B5,0))*2",
            "=VLOOKUP(A1,B1:C5,2,FALSE)",
            "=IF(A1>0,B1,C1)",
            "=SUM(@A1:A5*2)",
            "=SUM(vung)",
            "=ROW()+1",
            "=SUMIFS(A1:A5,B1:B5,C1,D1:D5,\">2\")",
        ] {
            assert!(!needs(f), "{f}");
        }
    }

    #[test]
    fn ranges_read_as_one_cell_get_the_sign() {
        let names = RangeNames::new();
        let mark = |f: &str| mark_intersections(f, &names);
        assert_eq!(mark("=SUM(A1:A5*2)").as_deref(), Some("=SUM(@A1:A5*2)"));
        assert_eq!(mark("=A:A+1").as_deref(), Some("=@A:A+1"));
        assert_eq!(
            mark("=TRANSPOSE(A1:A3)").as_deref(),
            Some("=@TRANSPOSE(@A1:A3)")
        );
        assert_eq!(mark("=SUM(A1:A5)"), None);
        assert_eq!(mark("=INDEX(A1:A5,2)"), None);
        assert_eq!(mark("=SUM(@A1:A5*2)"), None);
    }

    #[test]
    fn formula_text_gives_the_same_formula_again() {
        for f in [
            "=(A1+$B$1)*-2%^2",
            "=SUM(A1:B4,'Sales Q1'!$C$2:D5,,\"a\"\"b\")",
            "=AREAS((A1,B2:C3))",
            "={1,2;\"x\",FALSE}",
            "=1.5E-07*123456789012",
            "=SUM($A:B,3:$4)",
            "=@A1:A5+C1#",
            "=SUM(A1:B5 B2:C9)",
        ] {
            let expr = parse_formula(f).unwrap();
            let text = formula_text(&expr, false);
            assert_eq!(parse_formula(&text).unwrap(), expr, "{f} -> {text}");
        }
    }
}
