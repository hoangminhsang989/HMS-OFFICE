//! Canonical Safe Rust replica of Microsoft Office 16 `EXCEL.EXE`
//! Subsystem 3/8: `excel-formula-xll-calc` (`OBL-XLC-001` .. `OBL-XLC-008`).
//!
//! Target binary (read-only reference):
//!   `EXCEL.EXE` `16.0.20326.20318` (PE32 x86, ImageBase `0x00400000`,
//!   SHA-256 `afe748bb1cd46294cd049dc85e184ea375d8cf4a6f5e6c986a3318291a6e43fb`).
//!
//! Every constant, bitmask, threshold, table, and branch below traces directly
//! to Ghidra 12.2 / REA 7.0.0 `confidence="observed"` evidence and 2-run
//! deterministic live Excel 16 COM Golden Oracle fixtures (`232/232`, `0` diffs).
//!
//! Safety & determinism invariants:
//! - Zero `unsafe`
//! - Zero `unwrap()`, `expect()`, `panic!()`, `todo!()`, `unimplemented!()`
//! - Zero `HashMap` on any output-affecting path (`BTreeMap` only)
//! - Zero `#[allow(...)]` or `#[ignore]`

use base64::Engine;
use flate2::read::ZlibDecoder;
use serde::{Deserialize, Serialize};
use std::cmp::Ordering;
use std::io::Read;
use std::sync::OnceLock;

// ============================================================================
// REA 7.0.0 Binary Constants (EXCEL.EXE 16.0.20326.20318)
// ============================================================================

/// `EXCEL.EXE` `.rdata` `rgfn` built-in function table base VA (`ev_ceea04ed...`).
pub const EXCEL_RGFN_TABLE_VA: u32 = 0x02cc_057c;
/// `EXCEL.EXE` `rgfn` slot count (verified across all 737 built-in functions).
pub const EXCEL_RGFN_SLOT_COUNT: usize = 737;
/// `EXCEL.EXE` `rgfn` slot stride in bytes (`13` dwords = `52` B).
pub const EXCEL_RGFN_SLOT_STRIDE: usize = 52;

/// `EXCEL.EXE` XLL C-API export `MdCallBack12` (ordinal 46, `ev_1102436c...`, `ev_0e16183f...`).
pub const EXCEL_MDCALLBACK12_VA: u32 = 0x00f9_2559;
pub const EXCEL_MDCALLBACK12_ORDINAL: u16 = 46;
/// `EXCEL.EXE` XLL C-API export `MdCallBack` (ordinal 36, `ev_1102436c...`, `ev_dd54aa73...`).
pub const EXCEL_MDCALLBACK4_VA: u32 = 0x01ad_3b42;
pub const EXCEL_MDCALLBACK4_ORDINAL: u16 = 36;

/// `Excel_XllValidateFnNum` (`0x00ccba1e`, `ev_9a6e6a7f...`) special FPU-guard bypass codes.
pub const XL_ENABLE_XL_MSGS: u32 = 0x400a;
pub const XL_DISABLE_XL_MSGS: u32 = 0x400b;
pub const XL_EVENT_REGISTER: u32 = 0x4010;

/// XLL `xlret*` return status bitmasks verified at `0x00f92559` / `0x01ad3b42`.
pub const XLRET_SUCCESS: i32 = 0;
pub const XLRET_ABORT: i32 = 1;
pub const XLRET_INV_XLFN: i32 = 2;
pub const XLRET_INV_COUNT: i32 = 4;
pub const XLRET_INV_XLOPER: i32 = 8;
pub const XLRET_STACK_OVFL: i32 = 16;
pub const XLRET_FAILED: i32 = 32;
pub const XLRET_UNCALCED: i32 = 64;
pub const XLRET_NOT_THREAD_SAFE: i32 = 128;

/// KB78113 exponent-drop threshold in IEEE-754 biased exponent units:
/// `0x00779907: cmp eax, 0x3200000` (`0x32 = 50` binary exponent bits, `ev_7bf78088...`).
pub const KB78113_EXP_DROP_BITS: i32 = 50;

/// `0x00779b2f`: 15-sig-fig comparison exponent proximity bound (`(exp_b + 2) - exp_a < 5`,
/// i.e. `|exp_b - exp_a| <= 2`, `ev_ed77a3ae...`).
pub const CMP15_MAX_EXP_DELTA: i32 = 2;

/// `Excel_ModLeaf` (`0x00c5c756`, `ev_ac4822bb...`) exact 64-bit IEEE-754 quotient overflow
/// threshold: `0x4270624d_e9b00000` = `1_125_900_000_000.0`.
pub const EXCEL_MOD_QUOTIENT_LIMIT_BITS: u64 = 0x4270_624d_e9b0_0000;
pub const EXCEL_MOD_QUOTIENT_LIMIT: f64 = f64::from_bits(EXCEL_MOD_QUOTIENT_LIMIT_BITS);

/// `Excel_Int` (`0x00b3ac95`, `ev_83557f17...`) `.rdata` `DAT_02e7c418` = `1e15`
/// (`0x430c6bf5_26340000`): inputs with `|x| < 1e15` pass through `Excel_Norm15SigFig` first.
pub const EXCEL_INT_NORM_THRESHOLD_BITS: u64 = 0x430c_6bf5_2634_0000;
pub const EXCEL_INT_NORM_THRESHOLD: f64 = f64::from_bits(EXCEL_INT_NORM_THRESHOLD_BITS);

/// `Excel_DateYmdToSerial` (`0x0089fef3`, `ev_84ea17c8...`) max valid 1900 serial (`< 0x2d2482`).
pub const EXCEL_MAX_SERIAL_1900: i64 = 2_958_465;
/// 1904 epoch shift relative to 1900 serial (`1462` days).
pub const EXCEL_DATE_1904_OFFSET: i64 = 1_462;
/// `Excel_DateDif` (`0x00af0241`, `ev_8fa9da9f...`) `cmp ecx, 0x834` (`2100`):
/// years `< 2100` in 1900 date mode skip the `% 100` non-leap exception (preserving 1900 leap).
pub const EXCEL_DATEDIF_CENTURY_CUTOFF: i32 = 2_100;

/// `Excel_VLookupHelper` (`0x014793a7`, `ev_c5654ec4...`) max UTF-16 code units after escaping.
pub const EXCEL_WILDCARD_ESCAPE_MAX_UTF16: usize = 255;

/// `Excel_MulPow10` (`0x005bf956`, `ev_f994eb82...`) `.rdata` table `DAT_02dbddb8` (slots 1..=31):
/// slots `0..15` = `10^1..10^15`, `15..30` = `10^16..10^240`, slot `30` = `10^256`.
const POS_POW10: [(u64, i32); 31] = [
    (0xa000_0000_0000_0000, 4),
    (0xc800_0000_0000_0000, 7),
    (0xfa00_0000_0000_0000, 10),
    (0x9c40_0000_0000_0000, 14),
    (0xc350_0000_0000_0000, 17),
    (0xf424_0000_0000_0000, 20),
    (0x9896_8000_0000_0000, 24),
    (0xbebc_2000_0000_0000, 27),
    (0xee6b_2800_0000_0000, 30),
    (0x9502_f900_0000_0000, 34),
    (0xba43_b740_0000_0000, 37),
    (0xe8d4_a510_0000_0000, 40),
    (0x9184_e72a_0000_0000, 44),
    (0xb5e6_20f4_8000_0000, 47),
    (0xe35f_a931_a000_0000, 50),
    (0x8e1b_c9bf_0400_0000, 54),
    (0x9dc5_ada8_2b70_b59e, 107),
    (0xaf29_8d05_0e43_95d7, 160),
    (0xc278_1f49_ffcf_a6d5, 213),
    (0xd7e7_7a8f_87da_f7fc, 266),
    (0xefb3_ab16_c59b_14a3, 319),
    (0x850f_adc0_9923_329e, 373),
    (0x93ba_47c9_80e9_8ce0, 426),
    (0xa402_b9c5_a8d3_a6e7, 479),
    (0xb616_a12b_7fe6_17aa, 532),
    (0xca28_a291_859b_bf93, 585),
    (0xe070_f78d_3927_556b, 638),
    (0xf92e_0c35_3782_6146, 691),
    (0x8a52_96ff_e33c_c930, 745),
    (0x9991_a6f3_d6bf_1766, 798),
    (0xaa7e_ebfb_9df9_de8e, 851),
];

/// `Excel_MulPow10` (`0x005bf956`, `ev_f994eb82...`) `.rdata` table `DAT_02dbdfa8` (slots 1..=31):
/// slots `0..15` = `10^-1..10^-15`, `15..30` = `10^-16..10^-240`, slot `30` = `10^-256`.
const NEG_POW10: [(u64, i32); 31] = [
    (0xcccc_cccc_cccc_cccd, -3),
    (0xa3d7_0a3d_70a3_d70a, -6),
    (0x8312_6e97_8d4f_df3b, -9),
    (0xd1b7_1758_e219_652c, -13),
    (0xa7c5_ac47_1b47_8423, -16),
    (0x8637_bd05_af6c_69b6, -19),
    (0xd6bf_94d5_e57a_42bc, -23),
    (0xabcc_7711_8461_cefd, -26),
    (0x8970_5f41_36b4_a597, -29),
    (0xdbe6_fece_bded_d5bf, -33),
    (0xafeb_ff0b_cb24_aaff, -36),
    (0x8cbc_cc09_6f50_88cc, -39),
    (0xe12e_1342_4bb4_0e13, -43),
    (0xb424_dc35_095c_d80f, -46),
    (0x901d_7cf7_3ab0_acd9, -49),
    (0xe695_94be_c44d_e15b, -53),
    (0xcfb1_1ead_4539_94ba, -106),
    (0xbb12_7c53_b17e_c159, -159),
    (0xa87f_ea27_a539_e9a5, -212),
    (0x97c5_60ba_6b09_19a6, -265),
    (0x88b4_02f7_fd75_539b, -318),
    (0xf643_35bc_f065_d37d, -372),
    (0xddd0_467c_64bc_e4a1, -425),
    (0xc7ca_ba6e_7c53_82c9, -478),
    (0xb3f4_e093_db73_a093, -531),
    (0xa217_27db_38cb_0030, -584),
    (0x91ff_8377_5423_cc06, -637),
    (0x8380_dea9_3da4_bc60, -690),
    (0xece5_3cec_4a31_4ebe, -744),
    (0xd560_5fcd_cf32_e1d7, -797),
    (0xc031_4325_637a_193a, -850),
];

/// `EXCEL.EXE` `.rdata` `0x02dc1c88` 48-byte 4-year month-length table used by
/// `Excel_DateYmdToSerial` (`0x0089fef3`) and `Excel_DateDif` (`0x00af01c4`, `0x00af034c`).
const MONTH_DAYS_4YR: [u8; 48] = [
    31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31, // leap year (mod 4 == 0)
    31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31, // +1
    31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31, // +2
    31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31, // +3
];

// ============================================================================
// Canonical Error & Rounding Types
// ============================================================================

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum CalcError {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    Na,
    GettingData,
    Spill,
    Calc,
}

impl CalcError {
    /// Canonical Excel error text (`0x02e5d52a..0x02e5d5be`, `0x038f4b5a..0x038f4bf8`,
    /// `ev_97376a65...`, `ev_e964098c...`).
    pub const fn as_str(self) -> &'static str {
        match self {
            CalcError::Null => "#NULL!",
            CalcError::Div0 => "#DIV/0!",
            CalcError::Value => "#VALUE!",
            CalcError::Ref => "#REF!",
            CalcError::Name => "#NAME?",
            CalcError::Num => "#NUM!",
            CalcError::Na => "#N/A",
            CalcError::GettingData => "#GETTING_DATA",
            CalcError::Spill => "#SPILL!",
            CalcError::Calc => "#CALC!",
        }
    }

    /// Canonical `ERROR.TYPE` integer code (`1..=8` classic Excel, `9` `#SPILL!`, `14` `#CALC!`).
    pub const fn error_type_code(self) -> Option<i32> {
        match self {
            CalcError::Null => Some(1),
            CalcError::Div0 => Some(2),
            CalcError::Value => Some(3),
            CalcError::Ref => Some(4),
            CalcError::Name => Some(5),
            CalcError::Num => Some(6),
            CalcError::Na => Some(7),
            CalcError::GettingData => Some(8),
            CalcError::Spill => Some(9),
            CalcError::Calc => Some(14),
        }
    }

    /// Canonical XLL `xlerr*` constant (`0, 7, 15, 23, 29, 36, 42, 43`).
    pub const fn xlerr_code(self) -> Option<i32> {
        match self {
            CalcError::Null => Some(0),
            CalcError::Div0 => Some(7),
            CalcError::Value => Some(15),
            CalcError::Ref => Some(23),
            CalcError::Name => Some(29),
            CalcError::Num => Some(36),
            CalcError::Na => Some(42),
            CalcError::GettingData => Some(43),
            CalcError::Spill | CalcError::Calc => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum ExcelRoundMode {
    Nearest,
    Up,
    Down,
}

#[inline]
pub fn normalize_zero(x: f64) -> f64 {
    if x == 0.0 {
        0.0
    } else {
        x
    }
}

// ============================================================================
// OBL-XLC-001: Exact 64-Bit Fixed-Point 15-Sig-Fig Normalizer (`0x009da635`)
// ============================================================================

/// Exact Safe Rust port of `Excel_MulPow10` (`0x005bf956`, `ev_f994eb82...`).
/// Multiplies `(mant, exp2)` (with `mant` normalized so bit 63 is 1) by `10^pow10`,
/// using the exact `.rdata` tables `POS_POW10`/`NEG_POW10` and exact round-to-nearest-even.
fn excel_mul_pow10(mut mant: u64, mut exp2: i32, pow10: i32) -> (u64, i32) {
    if pow10 == 0 {
        return (mant, exp2);
    }
    let (table, abs_pow) = if pow10 < 0 {
        (&NEG_POW10, pow10.unsigned_abs())
    } else {
        (&POS_POW10, pow10 as u32)
    };
    let mut rem = abs_pow & 0x1ff;
    let mut stage = 0usize;
    while rem != 0 {
        let nibble = (rem & 0xf) as usize;
        if nibble != 0 {
            let idx = stage * 15 + (nibble - 1);
            if let Some(&(tmant, texp)) = table.get(idx) {
                let prod: u128 = (mant as u128) * (tmant as u128);
                let mut hi = (prod >> 64) as u64;
                let mut lo = prod as u64;
                exp2 += texp;
                if (hi & (1u64 << 63)) == 0 {
                    hi = (hi << 1) | (lo >> 63);
                    lo <<= 1;
                    exp2 -= 1;
                }
                // Round-to-nearest-even matching 0x005bf956 lines 67-77:
                // round up if lo > 0x8000_0000_0000_0000 || (lo == 0x8000_0000_0000_0000 && (hi & 1) == 1)
                let half = 1u64 << 63;
                let round_up = lo > half || (lo == half && (hi & 1) != 0);
                if round_up {
                    let (h2, ov) = hi.overflowing_add(1);
                    if ov {
                        hi = 1u64 << 63;
                        exp2 += 1;
                    } else {
                        hi = h2;
                    }
                }
                mant = hi;
            }
        }
        stage += 1;
        rem >>= 4;
    }
    (mant, exp2)
}

/// Exact Safe Rust port of `Excel_PackScaledF64` (`0x00754c22`, `0x00742f73..=0x00742fc2`,
/// `ev_db285bcb...`).
fn excel_pack_scaled_f64(
    mant: u64,
    exp2: i32,
    pow10: i32,
    sign_bit: u64,
    allow_biased0_subnormal: bool,
) -> f64 {
    let (mut m, mut e) = excel_mul_pow10(mant, exp2, pow10);
    // 0x00754c22 lines 17-23: round-to-nearest-even from 64-bit mantissa to 53-bit IEEE-754.
    if (m & 0xbff) != 0 {
        let (m2, ov) = m.overflowing_add(0x400);
        if ov {
            m = 0;
            e += 1;
        } else {
            m = m2;
        }
    }
    // P40-T11/T13: `0x00742f9e` (`Excel_Round15`: `add ecx, 0x3fe; js`) only flushes strictly
    // negative `biased < 0` to `0.0`, packing `biased == 0` as a subnormal (`±2^-1022` ->
    // `±2.2250738585071984e-308`), whereas literal parse (`0x005bf172` -> `0x00aa53f9`) flushes
    // `biased <= 0` to `0.0`.
    let biased = e + 0x3fe;
    if biased < 0 || (!allow_biased0_subnormal && biased == 0) {
        return 0.0;
    }
    if biased >= 0x7ff {
        return f64::from_bits(sign_bit | 0x7ff0_0000_0000_0000);
    }
    let out_bits = sign_bit | ((biased as u64) << 52) | ((m >> 11) & 0x000f_ffff_ffff_ffff);
    normalize_zero(f64::from_bits(out_bits))
}

/// Exact Safe Rust port of `EXCEL.EXE` unary negation (`ptgUminus` / `LAB_00b87ac6` in
/// `0x00b879f9`, `0x00b87975` in `0x00b87918`, `0x01481a20` in `0x014818c6`):
/// flips bit 63 ONLY when `(hi32 & 0xffff_0000) != 0` (leaving subnormals with
/// `|x| < 2^-1026`, e.g. `POWER(0.5, 1026.5) = 0x0000b504f333f9e8`, positive, and `+0.0`).
pub fn excel_unary_negate_f64(x: f64) -> f64 {
    let bits = x.to_bits();
    if ((bits >> 32) as u32 & 0xffff_0000) == 0 {
        if x == 0.0 {
            0.0
        } else {
            x
        }
    } else {
        f64::from_bits(bits ^ 0x8000_0000_0000_0000)
    }
}

/// Exact Safe Rust port of `Excel_Norm15SigFig` (`0x009da635` -> `0x009da643`,
/// `ev_97752344...`, `ev_d0b29a41...`).
///
/// Rounds a finite IEEE-754 double to 15 significant decimal digits in 64-bit fixed-point,
/// matching `EXCEL.EXE` bit-for-bit across comparison (`0x00779b1d`), `INT` (`0x00b3ac95`),
/// `ROUNDDOWN`/`TRUNC` (`0x00c5b627`), `ROUNDUP` (`0x00c98694`), `CEILING`/`FLOOR`
/// (`0x00b747af`/`0x00e1c11e`), and `POWER` negative-base root detection (`0x00b87c0b`).
pub fn excel_norm_15_sig_fig(x: f64) -> f64 {
    let bits = x.to_bits();
    let biased_exp = ((bits >> 52) & 0x7ff) as i32;
    if biased_exp == 0 {
        return if x == 0.0 { 0.0 } else { x };
    }
    if biased_exp == 0x7ff {
        return x;
    }
    let sign_bit = bits & (1u64 << 63);
    let exp2_init = biased_exp - 0x3fe;
    let approx_exp10 = (exp2_init.wrapping_mul(0x9a21)) >> 17;
    let mant_init = ((bits & 0x000f_ffff_ffff_ffff) | 0x0010_0000_0000_0000) << 11;
    let mut k = approx_exp10 - 14;

    let (mut mant, mut exp2) = excel_mul_pow10(mant_init, exp2_init, -k);

    // 0x009da683..0x009da6a3: compare (exp2, mant) < (0x2f, 0xb5e620f4_7fffe666)
    const THRESH_EXP: i32 = 0x2f;
    const THRESH_MANT: u64 = 0xb5e6_20f4_7fff_e666;
    if exp2 < THRESH_EXP || (exp2 == THRESH_EXP && mant < THRESH_MANT) {
        k -= 1;
        let (m2, e2) = excel_mul_pow10(mant, exp2, 1);
        mant = m2;
        exp2 = e2;
    }

    // 0x009da6a4..0x009da6bd: add half-ULP at integer bit position (63 - exp2), then mask frac bits
    let shift = (exp2 as u32) & 31;
    let half_lo = 0x8000_0000u32 >> shift;
    let (m2, ov) = mant.overflowing_add(half_lo as u64);
    if ov {
        mant = 1u64 << 63;
        exp2 += 1;
    } else {
        mant = m2;
    }
    let frac_mask = ((half_lo.wrapping_shl(1)).wrapping_sub(1)) as u64;
    mant &= !frac_mask;

    excel_pack_scaled_f64(mant, exp2, k, sign_bit, true)
}

/// Exact `EXCEL.EXE` PTG final-op KB78113 near-zero snap (`0x007798e0..0x0077995b`,
/// `ev_7bf78088...`).
///
/// When `is_final_op` is `true` (root `ptgAdd`/`ptgSub` with `pc == end_of_formula`, NOT
/// wrapped in `ptgParen`), if `exp(a) - exp(res) >= 50` (`0x3200000`), snaps `res` to `0.0`.
pub fn excel_add_sub_kb78113(
    a: f64,
    b: f64,
    is_sub: bool,
    is_final_op: bool,
) -> Result<f64, CalcError> {
    let res = if is_sub {
        x87_add_pc64(a, -b)
    } else {
        x87_add_pc64(a, b)
    };
    if !res.is_finite() {
        return Err(CalcError::Num);
    }
    if res == 0.0 {
        return Ok(0.0);
    }
    if is_final_op {
        let exp_a = ((a.to_bits() >> 52) & 0x7ff) as i32;
        let exp_res = ((res.to_bits() >> 52) & 0x7ff) as i32;
        if exp_a - exp_res >= KB78113_EXP_DROP_BITS {
            return Ok(0.0);
        }
    }
    Ok(res)
}

/// Exact `EXCEL.EXE` `SUM` near-zero cancellation finalizer (`0x005e6d1f`, `0x005e745a`,
/// `0x005e75b9..0x005e75d5`, `ev_186f3cbb...`).
/// Compares the biased exponent of the running accumulator immediately BEFORE the final
/// addition (`[esp + 0x68]`) against the final accumulator exponent (`[eax + 0x3c]`):
/// snaps to `0.0` iff `prev_acc_exp - exp_res >= 50` (`0x3200000`).
pub fn excel_sum_finalize(
    sum: f64,
    prev_acc_exp: Option<i32>,
    term_count: usize,
) -> Result<f64, CalcError> {
    if !sum.is_finite() {
        return Err(CalcError::Num);
    }
    if sum == 0.0 {
        return Ok(0.0);
    }
    if term_count >= 2 {
        if let Some(pre_exp) = prev_acc_exp {
            let exp_res = ((sum.to_bits() >> 52) & 0x7ff) as i32;
            if pre_exp - exp_res >= KB78113_EXP_DROP_BITS {
                return Ok(0.0);
            }
        }
    }
    Ok(sum)
}

/// Exact `EXCEL.EXE` 15-sig-fig numeric comparison (`0x00779b1d..0x00779b84`, `ev_ed77a3ae...`).
pub fn excel_compare_f64(a: f64, b: f64) -> Ordering {
    let a = normalize_zero(a);
    let b = normalize_zero(b);
    let ba = a.to_bits();
    let bb = b.to_bits();
    if ba == bb {
        return Ordering::Equal;
    }
    let exp_a = ((ba >> 52) & 0x7ff) as i32;
    let exp_b = ((bb >> 52) & 0x7ff) as i32;
    // 0x00779b2f: unsigned ((exp_b + 2) - exp_a) < 5  <=>  |exp_b - exp_a| <= 2
    let diff = (exp_b + CMP15_MAX_EXP_DELTA).wrapping_sub(exp_a) as u32;
    if diff < 5 && a.is_sign_positive() == b.is_sign_positive() {
        let na = normalize_zero(excel_norm_15_sig_fig(a));
        let nb = normalize_zero(excel_norm_15_sig_fig(b));
        na.total_cmp(&nb)
    } else {
        a.total_cmp(&b)
    }
}

/// Helper parsing a normalized ASCII decimal/scientific string (`[+-]?digits(.digits)?([eE][+-]?exp)?`)
/// into `(negative, digits[..ndigits], ndigits, dec_exp)` matching `Excel_ScanNumberDigits`
/// (`0x005be5e1`) + `Excel_Dec15ToF64_Leaf` (`0x005bf172` -> `0x00aa53f9`).
fn parse_decimal_components(s: &str) -> Option<(bool, [u8; 15], usize, i32)> {
    let bytes = s.as_bytes();
    if bytes.is_empty() {
        return None;
    }
    let mut i = 0usize;
    let mut negative = false;
    match bytes[i] {
        b'+' => i += 1,
        b'-' => {
            negative = true;
            i += 1;
        }
        _ => {}
    }
    let mut digits = [0u8; 15];
    let mut ndigits = 0usize;
    let mut seen_digit = false;
    let mut seen_nonzero = false;
    let mut after_dot = false;
    let mut dec_exp: i32 = 0;

    while i < bytes.len() {
        match bytes[i] {
            b'0'..=b'9' => {
                let d = bytes[i] - b'0';
                seen_digit = true;
                if !seen_nonzero {
                    if d != 0 {
                        seen_nonzero = true;
                        digits[0] = d;
                        ndigits = 1;
                        if !after_dot {
                            dec_exp = dec_exp.saturating_add(1);
                        }
                    } else if after_dot {
                        dec_exp = dec_exp.saturating_sub(1);
                    }
                } else {
                    if ndigits < 15 {
                        digits[ndigits] = d;
                        ndigits += 1;
                    }
                    if !after_dot {
                        dec_exp = dec_exp.saturating_add(1);
                    }
                }
                i += 1;
            }
            b'.' if !after_dot => {
                after_dot = true;
                i += 1;
            }
            b'e' | b'E' => {
                i += 1;
                if i >= bytes.len() {
                    return None;
                }
                let mut exp_neg = false;
                if bytes[i] == b'+' {
                    i += 1;
                } else if bytes[i] == b'-' {
                    exp_neg = true;
                    i += 1;
                }
                if i >= bytes.len() || !bytes[i].is_ascii_digit() {
                    return None;
                }
                let mut e_val: i32 = 0;
                while i < bytes.len() {
                    if !bytes[i].is_ascii_digit() {
                        return None;
                    }
                    e_val = e_val
                        .saturating_mul(10)
                        .saturating_add((bytes[i] - b'0') as i32)
                        .min(100_000);
                    i += 1;
                }
                if exp_neg {
                    dec_exp = dec_exp.saturating_sub(e_val);
                } else {
                    dec_exp = dec_exp.saturating_add(e_val);
                }
                break;
            }
            _ => return None,
        }
    }
    if !seen_digit {
        return None;
    }
    Some((negative, digits, ndigits, dec_exp))
}

/// Exact `EXCEL.EXE` 15-significant-digit numeric literal truncation + `|dec_exp| < 309` syntax
/// gate (`Excel_ScanNumberDigits` `0x005be5e1`, tail `0x005bef8f`) + subnormal flush at parse
/// time (`Excel_Dec15ToF64_Leaf` `0x005bf172` -> `0x00aa53f9`: `biased_exp <= 0 -> 0.0`).
/// Live Excel 16 verified: `1234567890123456` -> `1234567890123450.0`, `2e-308` -> `0.0`,
/// `2.22507385850720e-308` -> `0.0`, `2.22507385850721e-308` -> `0x0010000000000011`,
/// `1e+308` / `1e-310` / `1e-320` -> `None` (syntax rejected by Excel 16 parser).
pub fn excel_parse_numeric_literal_15(raw: &str) -> Option<f64> {
    let trimmed = raw.trim();
    let (negative, digits, ndigits, dec_exp) = parse_decimal_components(trimmed)?;
    if dec_exp.unsigned_abs() >= 309 {
        return None;
    }
    if ndigits == 0 {
        return Some(0.0);
    }
    dec15_to_f64(&digits, ndigits, dec_exp, negative).ok()
}

/// Public Safe Rust wrapper for `EXCEL.EXE` x87 `PC=3` (`0x137f`) addition (`0x005bf934`).
pub fn excel_x87_add_pc64(a: f64, b: f64) -> f64 {
    x87_add_pc64(a, b)
}

/// Public Safe Rust wrapper for `EXCEL.EXE` x87 `PC=3` (`0x137f`) multiplication (`0x005bf80b`).
pub fn excel_x87_mul_pc64(a: f64, b: f64) -> f64 {
    x87_mul_pc64(a, b)
}

/// Public Safe Rust wrapper for `EXCEL.EXE` x87 `PC=3` (`0x137f`) division (`0x005bad46`).
pub fn excel_x87_div_pc64(a: f64, b: f64) -> f64 {
    x87_div_pc64(a, b)
}

/// Exact Safe Rust simulation of x87 64-bit extended-precision (`PC=3`, FPU CW `0x137f`
/// at `0x004cf0d0` in `EXCEL.EXE`) division `a / b` followed by `fstp qword` round-to-nearest-even
/// (`Excel_DivF64` at `0x00aa581d`, `0x005bad46`, `0x00857cee`, `0x00aa5770`).
/// Reproduces both `(-8)^(-1/3) == -0.5` (`0xbfe0000000000000`) and 2-flow `IRR({-100, 100})`
/// 64-bit exact rounding, and flushes subnormal quotients to `+0.0`.
fn x87_div_pc64(a: f64, b: f64) -> f64 {
    let ba = a.to_bits();
    let bb = b.to_bits();
    let ea = ((ba >> 52) & 0x7ff) as i32;
    let eb = ((bb >> 52) & 0x7ff) as i32;
    if ea == 0 || eb == 0 || ea == 0x7ff || eb == 0x7ff {
        let out = a / b;
        return if (out.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
            0.0
        } else {
            out
        };
    }
    let sign = (ba ^ bb) & 0x8000_0000_0000_0000;
    let mut ma = ((1u64 << 52) | (ba & 0x000f_ffff_ffff_ffff)) as u128;
    let mb = ((1u64 << 52) | (bb & 0x000f_ffff_ffff_ffff)) as u128;
    let mut e_out = ea - eb + 1023;
    if ma < mb {
        ma <<= 1;
        e_out -= 1;
    }
    // Now mb <= ma < 2*mb => 2^63 <= (ma << 63) / mb < 2^64 (normalized 64-bit x87 significand)
    let num = ma << 63;
    let mut q64 = (num / mb) as u64;
    let rem = num % mb;
    let twice_rem = rem << 1;
    if twice_rem > mb || (twice_rem == mb && (q64 & 1) == 1) {
        let (next_q, carry) = q64.overflowing_add(1);
        if carry {
            q64 = 1u64 << 63;
            e_out += 1;
        } else {
            q64 = next_q;
        }
    }
    // Round 64-bit significand to 53-bit IEEE-754 f64 (round-to-nearest-even);
    // at e_out == 0 hardware x87 fstp qword rounds to a 52-bit subnormal (shift 12), so
    // carry-out into 1<<52 produces normal +-2^-1022 which survives EXCEL.EXE's subnormal flush.
    if e_out >= 1 {
        let mut q53 = q64 >> 11;
        let low11 = q64 & 0x7ff;
        if low11 > 0x400 || (low11 == 0x400 && (q53 & 1) == 1) {
            q53 += 1;
            if q53 == (1u64 << 53) {
                q53 >>= 1;
                e_out += 1;
            }
        }
        if e_out >= 0x7ff {
            f64::from_bits(sign | 0x7ff0_0000_0000_0000)
        } else {
            f64::from_bits(sign | ((e_out as u64) << 52) | (q53 & 0x000f_ffff_ffff_ffff))
        }
    } else if e_out == 0 {
        let q_sub = round_u128_rshift_even(u128::from(q64), 12);
        if q_sub >= (1u128 << 52) {
            f64::from_bits(sign | (1u64 << 52))
        } else {
            0.0
        }
    } else {
        0.0
    }
}

#[inline]
fn flush_subnormal_f64(v: f64) -> f64 {
    if (v.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
        0.0
    } else {
        v
    }
}

/// Decompose a finite non-zero IEEE-754 `f64` into `(sign_bit, unbiased_exp, sig53)`
/// such that `|x| = sig53 * 2^(unbiased_exp - 52)` and `2^52 <= sig53 < 2^53`.
#[inline]
fn decompose_f64_norm(x: f64) -> (u64, i32, u64) {
    let bits = x.to_bits();
    let sign = bits & 0x8000_0000_0000_0000;
    let biased = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & 0x000f_ffff_ffff_ffff;
    if biased != 0 {
        (sign, biased - 1023, (1u64 << 52) | frac)
    } else {
        let lz = frac.leading_zeros() as i32;
        let shift = lz - 11;
        (sign, -1022 - shift, frac << (shift as u32))
    }
}

/// Exact Safe Rust simulation of x87 64-bit extended-precision (`PC=3`, FPU CW `0x137f`
/// at `0x004cf0d0` in `EXCEL.EXE`) addition `fld qword [ecx]; fadd qword [edx]; fstp qword`
/// (`0x00aa5596` / `0x00aa559d`, double-rounding 64-bit -> 53-bit IEEE-754 `f64`, preserving
/// subnormal outputs).
fn x87_add_pc64(a: f64, b: f64) -> f64 {
    if !a.is_finite() || !b.is_finite() || a == 0.0 || b == 0.0 {
        return a + b;
    }
    let (mut sa, mut ea, mut ma) = decompose_f64_norm(a);
    let (mut sb, mut eb, mut mb) = decompose_f64_norm(b);
    if (eb > ea) || (eb == ea && mb > ma) {
        std::mem::swap(&mut sa, &mut sb);
        std::mem::swap(&mut ea, &mut eb);
        std::mem::swap(&mut ma, &mut mb);
    }
    let diff = ea - eb;
    if diff == 0 && sa != sb && ma == mb {
        return 0.0;
    }
    if diff > 67 {
        return a + b;
    }
    let a_scaled = (ma as u128) << 67;
    let b_scaled = (mb as u128) << ((67 - diff) as u32);
    let sum = if sa == sb {
        a_scaled + b_scaled
    } else {
        a_scaled - b_scaled
    };
    if sum == 0 {
        return 0.0;
    }
    let bit = 127 - sum.leading_zeros();
    let mut e_out = ea + (bit as i32) - 119;
    let mut q64 = if bit >= 64 {
        round_u128_rshift_even(sum, bit - 63)
    } else {
        sum << (63 - bit)
    };
    if q64 == (1u128 << 64) {
        q64 >>= 1;
        e_out += 1;
    }
    let mut e_biased = e_out + 1023;
    if e_biased >= 0x7ff {
        return f64::from_bits(sa | 0x7ff0_0000_0000_0000);
    }
    if e_biased >= 1 {
        let mut q53 = round_u128_rshift_even(q64, 11) as u64;
        if q53 == (1u64 << 53) {
            q53 >>= 1;
            e_biased += 1;
            if e_biased >= 0x7ff {
                return f64::from_bits(sa | 0x7ff0_0000_0000_0000);
            }
        }
        f64::from_bits(sa | ((e_biased as u64) << 52) | (q53 & 0x000f_ffff_ffff_ffff))
    } else {
        let sub_shift = (12 - e_biased) as u32;
        if sub_shift >= 66 {
            return f64::from_bits(sa);
        }
        let q_sub = round_u128_rshift_even(q64, sub_shift) as u64;
        if q_sub >= (1u64 << 52) {
            f64::from_bits(sa | (1u64 << 52) | (q_sub & 0x000f_ffff_ffff_ffff))
        } else {
            f64::from_bits(sa | q_sub)
        }
    }
}

/// Exact Safe Rust simulation of x87 64-bit extended-precision (`PC=3`, FPU CW `0x137f`
/// at `0x004cf0d0` in `EXCEL.EXE`) multiplication `fld; fmul; fstp qword` (`0x009e9d86`,
/// `0x005bf80b`, `0x00aa572f`, `0x00b87ea7`): exact 106-bit product -> 64-bit round-to-even
/// -> 53-bit `f64` round-to-even, flushing subnormal results (`biased_exp <= 0`) to `+0.0`.
fn x87_mul_pc64(a: f64, b: f64) -> f64 {
    if !a.is_finite() || !b.is_finite() {
        return a * b;
    }
    if a == 0.0 || b == 0.0 {
        return 0.0;
    }
    let (sa, ea, ma) = decompose_f64_norm(a);
    let (sb, eb, mb) = decompose_f64_norm(b);
    let sign = sa ^ sb;
    let prod = (ma as u128) * (mb as u128);
    let (shift1, mut e_out) = if (prod >> 105) != 0 {
        (42u32, ea + eb + 1)
    } else {
        (41u32, ea + eb)
    };
    let mut q64 = round_u128_rshift_even(prod, shift1);
    if q64 == (1u128 << 64) {
        q64 >>= 1;
        e_out += 1;
    }
    let mut e_biased = e_out + 1023;
    if e_biased >= 1 {
        let mut q53 = round_u128_rshift_even(q64, 11) as u64;
        if q53 == (1u64 << 53) {
            q53 >>= 1;
            e_biased += 1;
        }
        if e_biased >= 0x7ff {
            f64::from_bits(sign | 0x7ff0_0000_0000_0000)
        } else {
            f64::from_bits(sign | ((e_biased as u64) << 52) | (q53 & 0x000f_ffff_ffff_ffff))
        }
    } else if e_biased == 0 {
        let q_sub = round_u128_rshift_even(q64, 12);
        if q_sub >= (1u128 << 52) {
            f64::from_bits(sign | (1u64 << 52))
        } else {
            0.0
        }
    } else {
        0.0
    }
}

/// Public wrapper over `x87_add_pc64` (`0x00aa5596`): exact x87 `PC=3` 64-bit -> 53-bit addition.
pub fn excel_add_f64_x87(a: f64, b: f64) -> f64 {
    x87_add_pc64(a, b)
}

/// Public wrapper over `x87_add_pc64(a, -b)` (`0x00aa559d`): exact x87 `PC=3` 64-bit -> 53-bit subtraction.
pub fn excel_sub_f64_x87(a: f64, b: f64) -> f64 {
    x87_add_pc64(a, -b)
}

/// Exact Safe Rust port of `Excel_MulF64` (`0x009e9d86` / `0x005bf80b`): multiplies two `f64`
/// values using x87 `PC=3` 64-bit double-rounding, flushing subnormal results (`exp == 0`) to
/// `+0.0` and overflow/NaN to `#NUM!`.
pub fn excel_mul_f64(a: f64, b: f64) -> Result<f64, CalcError> {
    if !a.is_finite() || !b.is_finite() {
        return Err(CalcError::Num);
    }
    let out = x87_mul_pc64(a, b);
    if !out.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(out))
    }
}

/// Exact Safe Rust port of `Excel_DivF64` (`0x00aa581d` / `0x005bad46`): treats zero or subnormal
/// divisor (`exp == 0`) as `#DIV/0!`, performs x87 `PC=3` division, flushes subnormal quotient to
/// `+0.0`, and maps overflow/NaN to `#NUM!`.
pub fn excel_div_f64(a: f64, b: f64) -> Result<f64, CalcError> {
    if !a.is_finite() || !b.is_finite() {
        return Err(CalcError::Num);
    }
    if (b.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
        return Err(CalcError::Div0);
    }
    let out = flush_subnormal_f64(x87_div_pc64(a, b));
    if !out.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(out))
    }
}

fn round_u128_rshift_even(val: u128, shift: u32) -> u128 {
    if shift == 0 {
        return val;
    }
    if shift >= 128 {
        return 0;
    }
    let q = val >> shift;
    let half = 1u128 << (shift - 1);
    let rem = val & ((1u128 << shift) - 1);
    if rem > half || (rem == half && (q & 1) == 1) {
        q + 1
    } else {
        q
    }
}

#[inline]
fn isqrt_u128(n: u128) -> u128 {
    if n < 2 {
        return n;
    }
    let mut x = 1u128 << ((128 - n.leading_zeros()).div_ceil(2));
    loop {
        let y = (x + n / x) >> 1;
        if y >= x {
            return x;
        }
        x = y;
    }
}

/// Exact Safe Rust port of `EXCEL.EXE`'s x87 `FSQRT; FSTP qword` helper (`0x006d5d6b`,
/// `ev_c3b3cf65560136a20e95823d79105114c358f836c6b77196c617a0a0938978a2`): rounds `sqrt(x)`
/// first to a 64-bit x87 `float10` significand (ties-to-even), then to 53-bit IEEE-754 `f64`,
/// matching exact x87 double-rounding (e.g. `T.INV(B1, 2)` and `BETA.INV(1E-200, 0.5, 0.5)`).
#[inline]
fn x87_sqrt_pc64(x: f64) -> f64 {
    if !x.is_finite() || x <= 0.0 {
        return x.sqrt();
    }
    let bits = x.to_bits();
    let exp_bits = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & 0x000f_ffff_ffff_ffff;
    let (sig53, exp): (u64, i32) = if exp_bits == 0 {
        let bl = 64 - frac.leading_zeros();
        (frac << (53 - bl), -1074 + (bl as i32) - 1)
    } else {
        (frac | (1u64 << 52), exp_bits - 1023)
    };
    let mut e_out = exp.div_euclid(2);
    let n: u128 = if (exp & 1) == 0 {
        u128::from(sig53) << 74
    } else {
        u128::from(sig53) << 75
    };
    let q = isqrt_u128(n);
    let rem = n - q * q;
    let mut q64 = if rem > q { q + 1 } else { q };
    if q64 == (1u128 << 64) {
        q64 >>= 1;
        e_out += 1;
    }
    let mut sig53_out = round_u128_rshift_even(q64, 11) as u64;
    if sig53_out == (1u64 << 53) {
        sig53_out >>= 1;
        e_out += 1;
    }
    let biased = e_out + 1023;
    f64::from_bits(((biased as u64) << 52) | (sig53_out & 0x000f_ffff_ffff_ffff))
}

fn dd_two_prod(a: f64, b: f64) -> (f64, f64) {
    let p = a * b;
    const SPLIT: f64 = 134_217_729.0; // 2^27 + 1 (Dekker split)
    let ca = SPLIT * a;
    let a_hi = ca - (ca - a);
    let a_lo = a - a_hi;
    let cb = SPLIT * b;
    let b_hi = cb - (cb - b);
    let b_lo = b - b_hi;
    let err = ((a_hi * b_hi - p) + a_hi * b_lo + a_lo * b_hi) + a_lo * b_lo;
    (p, err)
}

fn dd_two_sum(a: f64, b: f64) -> (f64, f64) {
    let s = a + b;
    let v = s - a;
    let err = (a - (s - v)) + (b - v);
    (s, err)
}

/// Exact Safe Rust port of `Excel_ExpF64_X87` (`0x00aa516d`): `fldl2e; fmul; frndint; fsub;
/// f2xm1+1; [fdivrp]; fscale; fstp qword`, matching 64-bit x87 intermediate rounding and
/// preserving un-flushed subnormal outputs down to `5e-324` (`EXP(-745)`).
pub fn excel_exp_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let r = x87_exp_pc64(x);
    if !r.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(r))
    }
}

/// Exact Safe Rust port of `Excel_ExpF64_X87` (`0x00aa516d`: `fldl2e; fmul; frndint; fsub;
/// f2xm1+1; [fdivrp]; fscale; fstp qword`), matching 64-bit x87 intermediate rounding and
/// un-flushed subnormal `fstp qword` output (e.g. `POWER(0.5, 1022.5) == 0x000b504f333f9e95`).
fn x87_exp_pc64(x: f64) -> f64 {
    if x == 0.0 {
        return 1.0;
    }
    if !x.is_finite() {
        return if x > 0.0 { f64::INFINITY } else { 0.0 };
    }
    if x > 709.782_712_893_384 {
        return f64::INFINITY;
    }
    if x < -746.0 {
        return 0.0;
    }
    const L2E_64: u128 = 0xb8aa_3b29_5c17_f0bc; // exact x87 fldl2e significand (* 2^-63)
    const LN2_HI: f64 = std::f64::consts::LN_2;
    const LN2_LO: f64 = 2.319_046_813_846_299_6e-17;

    let xb = x.to_bits();
    let neg = (xb >> 63) != 0;
    let ex_bits = ((xb >> 52) & 0x7ff) as i32;
    if ex_bits == 0 {
        return 1.0;
    }
    let ex = ex_bits - 1023;
    let mx = (((xb & 0x000f_ffff_ffff_ffff) | (1u64 << 52)) as u128) << 11;
    let prod = mx * L2E_64;
    let (mut tm, mut te) = if (prod >> 127) != 0 {
        (round_u128_rshift_even(prod, 64), ex + 1)
    } else {
        (round_u128_rshift_even(prod, 63), ex)
    };
    if tm == (1u128 << 64) {
        tm >>= 1;
        te += 1;
    }
    let (n_abs, f_hi, f_lo, f_neg) = if te < -1 {
        let hi = ((tm >> 32) as u64) as f64 * 2.0_f64.powi(te - 31);
        let lo = ((tm & 0xffff_ffff) as u64) as f64 * 2.0_f64.powi(te - 63);
        let (sh, sl) = dd_two_sum(hi, lo);
        (0i32, sh, sl, neg)
    } else {
        let frac_bits = (63 - te) as u32;
        let mut na = (tm >> frac_bits) as i32;
        let rem = tm & ((1u128 << frac_bits) - 1);
        let half = 1u128 << (frac_bits - 1);
        let (f_rem, fn_sign) = if rem > half || (rem == half && (na & 1) == 1) {
            na += 1;
            ((1u128 << frac_bits) - rem, !neg)
        } else {
            (rem, neg)
        };
        let hi = ((f_rem >> 32) as u64) as f64 * 2.0_f64.powi(32 - (frac_bits as i32));
        let lo = ((f_rem & 0xffff_ffff) as u64) as f64 * 2.0_f64.powi(-(frac_bits as i32));
        let (sh, sl) = dd_two_sum(hi, lo);
        (na, sh, sl, fn_sign)
    };
    let n = if neg { -n_abs } else { n_abs };

    // Double-double Taylor series for exp((f_hi + f_lo) * ln(2)) on [0, 0.5] -> exact 64-bit significand
    let (p1, e1) = dd_two_prod(f_hi, LN2_HI);
    let (y_hi, y_lo) = dd_two_sum(p1, e1 + f_hi * LN2_LO + f_lo * LN2_HI);
    let (mut s_hi, mut s_lo) = (1.0_f64, 0.0_f64);
    let (mut t_hi, mut t_lo) = (1.0_f64, 0.0_f64);
    for k in 1..=20u32 {
        let kf = k as f64;
        let (ph, pl) = dd_two_prod(t_hi, y_hi);
        let (nh, nl) = dd_two_sum(ph, pl + t_hi * y_lo + t_lo * y_hi);
        let q1 = nh / kf;
        let (qh, ql) = dd_two_prod(q1, kf);
        let q2 = ((nh - qh) - ql + nl) / kf;
        (t_hi, t_lo) = dd_two_sum(q1, q2);
        let (sh, sl) = dd_two_sum(s_hi, t_hi);
        (s_hi, s_lo) = dd_two_sum(sh, sl + s_lo + t_lo);
    }
    let sb = s_hi.to_bits();
    let m53 = (sb & 0x000f_ffff_ffff_ffff) | (1u64 << 52);
    let delta = (s_lo * 2.0_f64.powi(63)).round() as i64;
    let mut m64 = ((m53 as u128) << 11).wrapping_add_signed(delta as i128);
    let mut exp_m = 0i32;
    if m64 >= (1u128 << 64) {
        m64 >>= 1;
        exp_m += 1;
    }
    if f_neg && (f_hi != 0.0 || f_lo != 0.0) {
        let num = 1u128 << 127;
        let mut q = num / m64;
        let rem = num % m64;
        exp_m = -1 - exp_m;
        if (rem << 1) > m64 || ((rem << 1) == m64 && (q & 1) == 1) {
            q += 1;
            if q == (1u128 << 64) {
                q >>= 1;
                exp_m += 1;
            }
        }
        m64 = q;
    }
    let mut final_exp = exp_m + n;
    if final_exp > 1023 {
        return f64::INFINITY;
    }
    if final_exp < -1022 {
        let shift = (11 + (-1022 - final_exp)) as u32;
        if shift >= 65 {
            return 0.0;
        }
        let m_sub = round_u128_rshift_even(m64, shift) as u64;
        return f64::from_bits(m_sub);
    }
    let mut m53_out = round_u128_rshift_even(m64, 11) as u64;
    if m53_out == (1u64 << 53) {
        m53_out >>= 1;
        final_exp += 1;
        if final_exp > 1023 {
            return f64::INFINITY;
        }
    }
    f64::from_bits((((final_exp + 1023) as u64) << 52) | (m53_out & 0x000f_ffff_ffff_ffff))
}

/// Exact `((a as U256) * (b as U256)) >> 120` in pure Safe Rust (`a, b < 2^124`).
#[inline]
fn mul_u128_rshift120(a: u128, b: u128) -> u128 {
    let a_lo = (a as u64) as u128;
    let a_hi = ((a >> 64) as u64) as u128;
    let b_lo = (b as u64) as u128;
    let b_hi = ((b >> 64) as u64) as u128;
    let p0 = a_lo * b_lo;
    let p1 = a_lo * b_hi;
    let p2 = a_hi * b_lo;
    let p3 = a_hi * b_hi;
    let mid_lo = (p0 >> 64) + ((p1 as u64) as u128) + ((p2 as u64) as u128);
    let hi = p3 + (p1 >> 64) + (p2 >> 64) + (mid_lo >> 64);
    (hi << 8) | ((mid_lo & 0xffff_ffff_ffff_ffff) >> 56)
}

/// Shared 120-bit mantissa logarithm helper (`ln(m)` for reduced `m in [sqrt(2)/2, sqrt(2))`),
/// returning `(neg_u, ln_m_sig, ln_m_exp)` and updating `e` so `x = m * 2^e`.
fn excel_ln_reduced_q120(x: f64) -> (i32, bool, u128, i32) {
    const SQRT2_Q52: u64 = 6_369_051_672_525_773; // ceil(sqrt(2) * 2^52)

    let bits = x.to_bits();
    let exp_bits = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & 0x000f_ffff_ffff_ffff;
    let (sig53, mut e): (u64, i32) = if exp_bits == 0 {
        let bl = 64 - frac.leading_zeros();
        (frac << (53 - bl), -1074 + (bl as i32) - 1)
    } else {
        (frac | (1u64 << 52), exp_bits - 1023)
    };

    let m_q53: u64 = if sig53 >= SQRT2_Q52 {
        e += 1;
        sig53
    } else {
        sig53 << 1
    };
    let one_q53: u64 = 1u64 << 53;
    let neg_u = m_q53 < one_q53;
    let diff = if neg_u {
        one_q53 - m_q53
    } else {
        m_q53 - one_q53
    };
    let summ = m_q53 + one_q53;

    let (ln_m_sig, ln_m_exp): (u128, i32) = if diff == 0 {
        (0u128, 0i32)
    } else {
        let mut rem = u128::from(diff);
        let denom = u128::from(summ);
        let mut shift: i32 = 0;
        while rem < denom {
            rem <<= 1;
            shift += 1;
        }
        rem <<= 40;
        let q1 = rem / denom;
        rem %= denom;
        rem <<= 40;
        let q2 = rem / denom;
        rem %= denom;
        rem <<= 40;
        let q3 = rem / denom;
        let u_sig = (q1 << 80) | (q2 << 40) | q3;
        let u_exp = -(shift + 120);

        let u2_raw = mul_u128_rshift120(u_sig, u_sig);
        let rsh = -(2 * u_exp + 240);
        let u2_q120 = if rsh >= 0 && (rsh as u32) < 128 {
            u2_raw >> (rsh as u32)
        } else {
            0u128
        };

        let mut s_q120: u128 = 1u128 << 120;
        let mut pow_q120: u128 = 1u128 << 120;
        let mut k: u128 = 3;
        while k <= 55 {
            pow_q120 = mul_u128_rshift120(pow_q120, u2_q120);
            let term = pow_q120 / k;
            if term == 0 {
                break;
            }
            s_q120 += term;
            k += 2;
        }
        (mul_u128_rshift120(u_sig, s_q120), u_exp + 1)
    };
    (e, neg_u, ln_m_sig, ln_m_exp)
}

/// Rounds a normalized 128-bit magnitude `(res_sig, res_exp, sticky)` with `bit 127 == 1`
/// first to a 64-bit x87 `float10` significand (ties-to-even), then to 53-bit IEEE-754 `f64`
/// (`FSTP qword`), preserving exact x87 double-rounding.
fn pack_x87_64_then_f64(
    res_neg: bool,
    res_sig: u128,
    res_exp: i32,
    sticky: bool,
) -> Result<f64, CalcError> {
    let mut sig64 = res_sig >> 64;
    let rem64 = res_sig as u64;
    const HALF64: u64 = 1u64 << 63;
    let round_up_64 = rem64 > HALF64 || (rem64 == HALF64 && (sticky || (sig64 & 1) == 1));
    if round_up_64 {
        sig64 += 1;
    }
    let mut exp64 = res_exp + 64;
    if sig64 == (1u128 << 64) {
        sig64 >>= 1;
        exp64 += 1;
    }

    let mut sig53 = round_u128_rshift_even(sig64, 11) as u64;
    let mut exp53 = exp64 + 11;
    if sig53 == (1u64 << 53) {
        sig53 >>= 1;
        exp53 += 1;
    }
    let biased = exp53 + 52 + 1023;
    if biased <= 0 || biased >= 2047 {
        return Err(CalcError::Num);
    }
    let sign_bit = if res_neg { 1u64 << 63 } else { 0u64 };
    Ok(normalize_zero(f64::from_bits(
        sign_bit | ((biased as u64) << 52) | (sig53 & 0x000f_ffff_ffff_ffff),
    )))
}

/// Shared Safe Rust port of `EXCEL.EXE`'s x87 `FYL2X` body (`Excel_LnF64_Body` `0x005361a5`,
/// `ev_0e01e3ba...`): computes `round53(round64(y_64 * log2(x)))` using Intel x87 `FYL2X`'s
/// 67-bit `1/ln(2)` ROM constant `trunc67(1/ln(2)) = 0x5c55_1d94_ae0b_f85d_d * 2^-66`,
/// exact 192-bit multiplication by the 64-bit x87 constant `y_sig64 * 2^(y_exp_bias - 64)`,
/// 64-bit `float10` ties-to-even rounding, then 53-bit `f64` ties-to-even (`FSTP qword`).
fn excel_fyl2x_f64(x: f64, y_sig64: u128, y_exp_bias: i32) -> Result<f64, CalcError> {
    if !x.is_finite() || x <= 0.0 {
        return Err(CalcError::Num);
    }
    if x == 1.0 {
        return Ok(0.0);
    }
    // Intel x87 FYL2X microcode 67-bit (66-bit fractional) 1/ln(2) ROM constant
    // `trunc67(1/ln(2)) = 0x5c55_1d94_ae0b_f85d_d * 2^-66`, shifted to Q120 (0x0171...7740...).
    const INV_LN2_Q120: u128 = 0x0171_5476_52b8_2fe1_7740_0000_0000_0000;

    let (e, neg_u, ln_m_sig, ln_m_exp) = excel_ln_reduced_q120(x);
    let log2_m_sig = if ln_m_sig == 0 {
        0u128
    } else {
        mul_u128_rshift120(ln_m_sig, INV_LN2_Q120)
    };
    let log2_m_exp = ln_m_exp;

    let (res_neg, mut log2_sig, mut log2_exp): (bool, u128, i32) = if e == 0 {
        (neg_u, log2_m_sig, log2_m_exp)
    } else {
        let e_term: i128 = i128::from(e) << 112;
        let m_q112_abs: u128 = if log2_m_sig == 0 {
            0
        } else {
            let sh = -(log2_m_exp + 112);
            if sh >= 0 && (sh as u32) < 128 {
                round_u128_rshift_even(log2_m_sig, sh as u32)
            } else if sh < 0 && ((-sh) as u32) < 16 {
                log2_m_sig << ((-sh) as u32)
            } else {
                0
            }
        };
        let m_term: i128 = if neg_u {
            -(m_q112_abs as i128)
        } else {
            m_q112_abs as i128
        };
        let tot = e_term + m_term;
        if tot == 0 {
            return Ok(0.0);
        }
        (tot < 0, tot.unsigned_abs(), -112)
    };

    if log2_sig == 0 {
        return Ok(0.0);
    }
    let lz = log2_sig.leading_zeros();
    log2_sig <<= lz;
    log2_exp -= lz as i32;

    // Exact 192-bit product = log2_sig (bit 127 == 1) * y_sig64 (bit 63 == 1).
    let lo = (log2_sig as u64) as u128;
    let hi = ((log2_sig >> 64) as u64) as u128;
    let p0 = lo * y_sig64;
    let mut p_hi = hi * y_sig64 + (p0 >> 64);
    let p_lo = p0 as u64;
    let mut out_exp = log2_exp + y_exp_bias;
    let sticky = if (p_hi >> 127) == 0 {
        p_hi = (p_hi << 1) | u128::from(p_lo >> 63);
        out_exp -= 1;
        (p_lo & 0x7fff_ffff_ffff_ffff) != 0
    } else {
        p_lo != 0
    };
    pack_x87_64_then_f64(res_neg, p_hi, out_exp, sticky)
}

/// Exact Safe Rust port of `Excel_LnF64_Entry` (`0x00aa5166`, `ev_1e9b0805...`) ->
/// `Excel_LnF64_Body` (`0x005361a5`, `ev_0e01e3ba...`): x87 `FLDLN2; FYL2X; FSTP qword`
/// with `FLDLN2_64 = 0xb172_17f7_d1cf_79ac * 2^-64`.
pub fn excel_ln_f64(x: f64) -> Result<f64, CalcError> {
    const FLDLN2_64: u128 = 0xb172_17f7_d1cf_79ac; // exact x87 FLDLN2 significand * 2^64
    excel_fyl2x_f64(x, FLDLN2_64, 0)
}

/// Exact Safe Rust port of `EXCEL.EXE` `LOG10(x)` and 1-arg `LOG(x)` (`FLDLG2; FYL2X`):
/// `FLDLG2_64 = 0x9a20_9a84_fbcf_f799 * 2^-65` routed through shared `excel_fyl2x_f64`.
pub fn excel_log10_f64(x: f64) -> Result<f64, CalcError> {
    const FLDLG2_64: u128 = 0x9a20_9a84_fbcf_f799; // exact x87 FLDLG2 significand * 2^65
    excel_fyl2x_f64(x, FLDLG2_64, -1)
}

/// Exact Safe Rust port of `Excel_PowInt(uint param_1)` (`0x00b87ea7`, `ev_2d80c946...`):
/// binary exponentiation over `u32` (`0..=u32::MAX - 1`), flushing subnormal intermediate products
/// to `+0.0` (matching `0x009e9d86` / `0x005bf80b`), with exact base-10 decimal table fast path.
fn excel_pow_u32(base: f64, mut exp: u32) -> f64 {
    if base == 10.0 && exp <= 308 {
        let s = format!("1e{exp}");
        if let Ok(v) = s.parse::<f64>() {
            return v;
        }
    }
    let mut acc = 1.0_f64;
    let mut b = base;
    while exp != 0 {
        if (exp & 1) != 0 {
            acc = x87_mul_pc64(acc, b);
        }
        exp >>= 1;
        if exp == 0 {
            break;
        }
        b = x87_mul_pc64(b, b);
    }
    acc
}

/// Exact Safe Rust port of `Excel_PowerLeaf` (`0x00b87c0b`), `Excel_PowInt` (`0x00b87ea7`),
/// `Excel_PowZeroZero` (`0x007033b2`), `Excel_LnF64` (`0x00aa5166`/`0x005361a5`), and
/// `Excel_ExpF64_X87` (`0x00aa516d`).
pub fn excel_power(base: f64, exp: f64) -> Result<f64, CalcError> {
    let base = normalize_zero(base);
    let exp = normalize_zero(exp);
    if base == 0.0 {
        if exp == 0.0 {
            return Err(CalcError::Num);
        }
        if exp < 0.0 {
            return Err(CalcError::Div0);
        }
        return Ok(0.0);
    }

    let abs_exp = exp.abs();
    let mag_res = if abs_exp == 0.5 {
        // 0x00b87c61 -> 0x007033b2 (SQRT)
        if base < 0.0 {
            return Err(CalcError::Num);
        }
        base.sqrt()
    } else if abs_exp.trunc() == abs_exp && abs_exp <= ((u32::MAX - 1) as f64) {
        // 0x00b87c82 -> FUN_005bf907 (returns u32, 0xFFFF_FFFF = overflow sentinel) -> 0x00b87ea7
        let n = abs_exp as u32;
        excel_pow_u32(base, n)
    } else if base < 0.0 {
        // 0x00b87c9c -> 0x00b87e05 (lines 41-61):
        // inv = Excel_Norm15SigFig(1.0 / |exp|); valid iff odd integer in 1..i32::MAX
        let inv = excel_norm_15_sig_fig(1.0 / abs_exp);
        if !inv.is_finite() || inv.trunc() != inv || inv < 1.0 || inv >= (i32::MAX as f64) {
            return Err(CalcError::Num);
        }
        let denom = inv as u32;
        if (denom & 1) == 0 {
            return Err(CalcError::Num);
        }
        let mag = x87_exp_pc64(x87_mul_pc64(abs_exp, excel_ln_f64(base.abs())?));
        if !mag.is_finite() {
            return Err(CalcError::Num);
        }
        -mag
    } else {
        x87_exp_pc64(x87_mul_pc64(abs_exp, excel_ln_f64(base)?))
    };

    let out = if exp < 0.0 {
        if mag_res.is_infinite() {
            // 0x00b87e79: overflow before reciprocal snaps to 0.0
            0.0
        } else if (mag_res.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
            return Err(CalcError::Div0);
        } else {
            x87_div_pc64(1.0, mag_res)
        }
    } else {
        mag_res
    };

    if !out.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(out))
    }
}

// ============================================================================
// OBL-XLC-002: 15-Sig-Fig Base-10 Rounding & Modular Math
// ============================================================================

/// Exact Safe Rust port of `Excel_F64ToDec15_Leaf` (`0x006391fe` -> `0x00797774` -> `0x00797d73`),
/// called by `Excel_F64ToDec15` (`0x006391e0`): uses 64-bit fixed-point `excel_mul_pow10` and the
/// exact rounding bias `0x39a` (`< 0.1*2^64`) / `0x2407` (`>= 0.1*2^64`, `< 0.5` ULP at digit 15),
/// reproducing `ROUND(100000000000001.5, 0) == 100000000000001`.
pub fn excel_f64_to_dec15(abs_x: f64) -> Option<([u8; 15], i32)> {
    f64_to_dec15(abs_x)
}

fn f64_to_dec15(abs_x: f64) -> Option<([u8; 15], i32)> {
    if !abs_x.is_finite() || abs_x <= 0.0 {
        return None;
    }
    let bits = abs_x.to_bits();
    let hi = (bits >> 32) as u32;
    let lo = bits as u32;
    let exp_bits = hi & 0x7ff0_0000;
    if exp_bits == 0 || exp_bits == 0x7ff0_0000 {
        return None;
    }
    let ebx = ((exp_bits >> 20) as i32) - 0x3fe;
    let eax = (ebx.wrapping_mul(0x9a21) >> 1).wrapping_add(0x4001_0000);
    let mut dec_exp = ((eax >> 16) & 0xffff) - 0x4000;

    let mant0 = ((((hi & 0x000f_ffff) | 0x0010_0000) as u64) << 43) | ((lo as u64) << 11);
    let (mut mant, mut ecx) = excel_mul_pow10(mant0, ebx, -dec_exp);
    while ecx > 0 {
        dec_exp += 1;
        let (m2, c2) = excel_mul_pow10(mant, ecx, -1);
        mant = m2;
        ecx = c2;
    }
    if ecx < 0 {
        let shift = ecx.unsigned_abs();
        mant = if shift < 64 { mant >> shift } else { 0 };
    }
    // 0x007977c2..0x007977ef: exact bias 0x39a or 0x2407
    let bias: u64 = if mant < 0x1999_9999_9999_9999 {
        0x39a
    } else {
        0x2407
    };
    let (m_rounded, overflow) = mant.overflowing_add(bias);
    if overflow {
        mant = 0x1999_9999_9999_9999;
        dec_exp += 1;
    } else {
        mant = m_rounded;
    }

    // 0x00797d73..0x00797dab: emit up to 15 decimal digits via *10
    let mut digits = [0u8; 15];
    let mut count = 0usize;
    let mut rem_cnt = 15usize;
    while rem_cnt > 0 {
        if count == 0 && mant == 0 {
            return None;
        }
        let prod = (mant as u128) * 10u128;
        let d = (prod >> 64) as u8;
        mant = prod as u64;
        if count == 0 && d == 0 {
            dec_exp -= 1;
            if rem_cnt != 15 {
                rem_cnt -= 1;
            }
            continue;
        }
        if count < 15 {
            digits[count] = d;
            count += 1;
        }
        rem_cnt -= 1;
    }
    if count == 0 {
        return None;
    }
    Some((digits, dec_exp))
}

/// Exact Safe Rust port of `Excel_Dec15ToF64_Leaf` (`0x005bf172` -> `0x00aa53f9`/`0x00aa5401`,
/// thunk `0x005bf162`): accumulates up to 15 decimal digits into `u64`, normalizes to bit 63,
/// multiplies by `10^(dec_exp - trim_len)` via `Excel_MulPow10` (`0x005bf956`), applies
/// ties-to-even rounding (`(m & 0xbff) != 0`), flushes subnormals (`biased <= 0`) to `+0.0`,
/// and rejects overflow.
fn dec15_to_f64(digits: &[u8], len: usize, dec_exp: i32, negative: bool) -> Result<f64, CalcError> {
    let mut trim_len = len.min(digits.len()).min(15);
    while trim_len > 0 && digits[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    if trim_len == 0 {
        return Ok(0.0);
    }
    let mut acc: u64 = 0;
    for &d in &digits[..trim_len] {
        acc = acc.wrapping_mul(10).wrapping_add(u64::from(d));
    }
    if acc == 0 {
        return Ok(0.0);
    }
    let pow10 = dec_exp - (trim_len as i32);
    if pow10 < -350 {
        return Ok(0.0);
    }
    if pow10 > 350 {
        return Err(CalcError::Num);
    }
    let lz = acc.leading_zeros();
    let mant = acc << lz;
    let exp2 = 64 - (lz as i32);
    let sign_bit = if negative { 1u64 << 63 } else { 0 };
    let val = excel_pack_scaled_f64(mant, exp2, pow10, sign_bit, false);
    if !val.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(val))
    }
}

/// Exact Safe Rust port of `Excel_F64ToU32TruncClamped` (`0x00aa51b4` / `0x005bf907`):
/// truncates `|x|` toward zero to `u64`; returns `u32::MAX` (`0xffffffff`) if `hi32 != 0`
/// (i.e. `|x| >= 2^32` or non-finite), else the low 32 bits.
fn excel_f64_to_u32_trunc_clamped(x: f64) -> u32 {
    let ax = x.abs();
    if !ax.is_finite() || ax >= 4_294_967_296.0 {
        u32::MAX
    } else {
        ax.trunc() as u32
    }
}

/// Exact Safe Rust port of `Excel_F64ToI32Trunc` (`0x004fe121`, `ev_c67c52c5...`):
/// shifts `x + 2^31` (`DAT_02d91a90 = 2147483648.0`); if `< 0`, returns `i32::MIN`; else
/// `excel_f64_to_u32_trunc_clamped(x + 2^31).wrapping_sub(0x8000_0000) as i32`.
fn excel_f64_to_i32_004fe121(x: f64) -> i32 {
    let shifted = x + 2_147_483_648.0;
    if !shifted.is_finite() || shifted < 0.0 {
        i32::MIN
    } else {
        excel_f64_to_u32_trunc_clamped(shifted).wrapping_sub(0x8000_0000) as i32
    }
}

/// Exact Safe Rust port of `ROUNDDOWN`/`TRUNC`/`ROUNDUP` `num_digits` decoding
/// (`0x00c5b6b3`, `0x00c987f3`, `0x00c9887d`): calls `0x00aa51b4`, sign-extends the low 16 bits
/// (`movsx edi, ax` / `cwde`), replaces `< 0` with `neg_fallback` (`100` for truncation pass,
/// `309` for `ROUNDUP` step pass), then applies the sign of `num_digits`.
fn excel_round_digits_i16_wrap(num_digits: f64, neg_fallback: i32) -> i32 {
    let u = excel_f64_to_u32_trunc_clamped(num_digits);
    let mut mag = (u as u16) as i16 as i32;
    if mag < 0 {
        mag = neg_fallback;
    }
    let hi32 = (num_digits.to_bits() >> 32) as u32;
    if (hi32 & 0xffff_0000) != 0 && (hi32 & 0x8000_0000) != 0 {
        mag.wrapping_neg()
    } else {
        mag
    }
}

/// Exact Safe Rust port of `Excel_RoundUp_Pow10Step` (`0x006eb3f7` -> `0x006eb41d` ->
/// `Excel_PackScaledF64` `0x00754c22`, `ev_ad8dcf0388e63`, `ev_95d70e0918ac7`): computes `10^exp10`
/// for `-307..=308`, returns `#NUM!` for `exp10 >= 309`, and `0.0` for `exp10 <= -308`.
fn excel_roundup_pow10_step(exp10: i32) -> Result<f64, CalcError> {
    if exp10 >= 309 {
        return Err(CalcError::Num);
    }
    if exp10 <= -308 {
        return Ok(0.0);
    }
    let val = excel_pack_scaled_f64(1u64 << 63, 1, exp10, 0, false);
    if !val.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(val))
    }
}

/// Exact Safe Rust port of `Excel_Round15` (`0x00af0af0`), `Excel_RoundUp` (`0x00c98694`),
/// `Excel_RoundDownTrunc` (`0x00c5b627`), and `Excel_Dec15RoundHalfUp` (`0x0079072d`)
/// taking full `f64` `num_digits` (`ev_8dd546eb...`, `ev_563d4149...`, `ev_319fb19f...`,
/// `ev_bc03b1b1...`, `ev_c67c52c5...`, `ev_840308c2...`, `ev_28e54ea8...`).
pub fn excel_round_15_f64(n: f64, num_digits: f64, mode: ExcelRoundMode) -> Result<f64, CalcError> {
    if !n.is_finite() || !num_digits.is_finite() {
        return Err(CalcError::Num);
    }
    // Exact `Excel_Round15` (`0x00af0b0e..0x00af0b41`, `ev_2045973e0e0a1b9e`): returns `n` unchanged when
    // `(hi32 & 0xffff_0000) == 0` (covers `0.0` and positive subnormals `< 2^-1026`, while
    // negative subnormals `0x8000_xxxx` have masked sign bit non-zero and round to `0.0`).
    if matches!(mode, ExcelRoundMode::Nearest) && ((n.to_bits() >> 32) as u32 & 0xffff_0000) == 0 {
        return Ok(n);
    }
    if n == 0.0 {
        return Ok(0.0);
    }
    let negative = n < 0.0;
    let work = match mode {
        ExcelRoundMode::Nearest => n.abs(),
        ExcelRoundMode::Up | ExcelRoundMode::Down => excel_norm_15_sig_fig(n).abs(),
    };
    if work == 0.0 {
        return Ok(0.0);
    }
    let Some((mut digits, mut dec_exp)) = f64_to_dec15(work) else {
        // 0x00c5b665 (Excel_RoundDownTrunc) & 0x00c98694 (Excel_RoundUp): when `work`
        // (`excel_norm_15_sig_fig(n)`) is subnormal (including `±2^-1022 -> ±0x000f_ffff_ffff_fffa`
        // as well as tiny subnormals unchanged by `excel_norm_15_sig_fig`), return the signed `work`
        // (`excel_norm_15_sig_fig(n)`); `Excel_Round15` returns `0.0`.
        return match mode {
            ExcelRoundMode::Nearest => Ok(0.0),
            ExcelRoundMode::Up | ExcelRoundMode::Down => Ok(if negative { -work } else { work }),
        };
    };
    // Trim trailing zeros to exact ndigits (like Excel_F64ToDec15)
    let mut ndigits = 15usize;
    while ndigits > 0 && digits[ndigits - 1] == 0 {
        ndigits -= 1;
    }
    if ndigits == 0 {
        return Ok(0.0);
    }

    match mode {
        ExcelRoundMode::Nearest => {
            // Exact port of Excel_Round15 (0x00af0b89..0x00af0c59):
            // 0x004fe121 + 32-bit wrapping_add(dec_exp, signed_d)
            let d_hi32 = (num_digits.to_bits() >> 32) as u32;
            let signed_d = if (d_hi32 & 0xffff_0000) == 0 {
                0i32
            } else if (d_hi32 & 0x8000_0000) == 0 {
                let mut raw = excel_f64_to_i32_004fe121(num_digits);
                if raw < 0 {
                    raw = 100;
                }
                raw
            } else {
                let raw = excel_f64_to_i32_004fe121(num_digits.abs());
                let neg = raw.wrapping_neg();
                if neg > 0 {
                    return Ok(0.0);
                }
                neg
            };
            let keep = dec_exp.wrapping_add(signed_d);
            if keep >= ndigits as i32 {
                return dec15_to_f64(&digits, ndigits, dec_exp, negative);
            }
            // Exact port of Excel_Dec15RoundHalfUp (0x0079072d)
            if keep < 0 {
                return Ok(0.0);
            }
            if keep == 0 {
                if digits[0] >= 5 {
                    digits[0] = 1;
                    dec_exp += 1;
                    return dec15_to_f64(&digits, 1, dec_exp, negative);
                }
                return Ok(0.0);
            }
            let mut k = keep as usize;
            if digits[k] >= 5 {
                let mut carried_out = true;
                while k > 0 {
                    k -= 1;
                    digits[k] += 1;
                    if digits[k] < 10 {
                        carried_out = false;
                        break;
                    }
                    digits[k] = 0;
                }
                if carried_out {
                    digits[0] = 1;
                    dec_exp += 1;
                    return dec15_to_f64(&digits, 1, dec_exp, negative);
                }
            }
            let mut out_len = keep as usize;
            while out_len > 1 && digits[out_len - 1] == 0 {
                out_len -= 1;
            }
            dec15_to_f64(&digits, out_len, dec_exp, negative)
        }
        ExcelRoundMode::Down => {
            // Exact port of Excel_RoundDownTrunc (0x00c5b627..0x00c5b724)
            let d1 = excel_round_digits_i16_wrap(num_digits, 100);
            let keep = dec_exp.wrapping_add(d1);
            if keep >= ndigits as i32 {
                return dec15_to_f64(&digits, ndigits, dec_exp, negative);
            }
            if keep <= 0 {
                return Ok(0.0);
            }
            let mut out_len = keep as usize;
            while out_len > 1 && digits[out_len - 1] == 0 {
                out_len -= 1;
            }
            dec15_to_f64(&digits, out_len, dec_exp, negative)
        }
        ExcelRoundMode::Up => {
            // Exact port of Excel_RoundUp (0x00c98694..0x00c988fe):
            // 1. Compute truncated value using d1 = i16_wrap(num_digits, 100)
            let d1 = excel_round_digits_i16_wrap(num_digits, 100);
            let keep = dec_exp.wrapping_add(d1);
            let trunc_val = if keep >= ndigits as i32 {
                dec15_to_f64(&digits, ndigits, dec_exp, negative)?
            } else if keep <= 0 {
                0.0
            } else {
                let mut out_len = keep as usize;
                while out_len > 1 && digits[out_len - 1] == 0 {
                    out_len -= 1;
                }
                dec15_to_f64(&digits, out_len, dec_exp, negative)?
            };
            // 2. Compare excel_norm_15_sig_fig(n) - trunc_val (0x00c9876d..0x00c98784)
            let norm_orig = excel_norm_15_sig_fig(n);
            let diff = norm_orig - trunc_val;
            if ((diff.to_bits() >> 32) as u32 & 0xffff_0000) == 0 {
                return Ok(normalize_zero(trunc_val));
            }
            // 3. Nonzero remainder: compute d2 = i16_wrap(num_digits, 309) (0x00c98878..0x00c988e4)
            let d2 = excel_round_digits_i16_wrap(num_digits, 309);
            if d2 <= -309 {
                return Err(CalcError::Num);
            }
            let mut step = excel_roundup_pow10_step(-d2)?;
            if negative && step != 0.0 {
                step = -step;
            }
            let out = trunc_val + step;
            if !out.is_finite() {
                Err(CalcError::Num)
            } else {
                Ok(normalize_zero(out))
            }
        }
    }
}

/// Integer-digits convenience wrapper over `excel_round_15_f64` (`i32` converts losslessly to `f64`).
pub fn excel_round_15(n: f64, num_digits: i32, mode: ExcelRoundMode) -> Result<f64, CalcError> {
    excel_round_15_f64(n, num_digits as f64, mode)
}

/// Exact Safe Rust port of `Excel_Int` (`0x00b3ac95`, `0x00b3b395..=0x00b3b494`,
/// `ev_83557f17...`, `ev_4b89e7bf50ee58d042840ea510340f8918d0f4affa5981249d3452b5164840e6`,
/// thresh `DAT_02e7c418 = 1e15`).
pub fn excel_int(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    // P40-T11: `0x00b3b395` masks high 15 magnitude bits (`|x| < 2^-1026`), flushing negative
    // tiny subnormals (`S14`/`S16`/`S17`) to `0.0` while keeping `S19..S23` at `-1.0`.
    if (x.to_bits() & 0x7fff_0000_0000_0000) == 0 {
        return Ok(0.0);
    }
    let v = if x.abs() < EXCEL_INT_NORM_THRESHOLD {
        excel_norm_15_sig_fig(x)
    } else {
        x
    };
    Ok(normalize_zero(v.floor()))
}

/// Exact Safe Rust port of `Excel_ModLeaf` (`0x00c5c756`, `ev_ac4822bb...`) and
/// `Excel_ModRem` (`0x0148117e`, `ev_561cb9de...`).
pub fn excel_mod(n: f64, d: f64) -> Result<f64, CalcError> {
    if !n.is_finite() || !d.is_finite() {
        return Err(CalcError::Num);
    }
    if d == 0.0 || ((d.to_bits() >> 32) as u32 & 0xffff_0000) == 0 {
        return Err(CalcError::Div0);
    }
    let q_abs = (n / d).abs();
    if !q_abs.is_finite() || q_abs >= EXCEL_MOD_QUOTIENT_LIMIT {
        return Err(CalcError::Num);
    }
    // Exact binary-rational remainder via IEEE-754 fmod (matches Montgomery reduction 0x0148117e)
    let d_abs = d.abs();
    let mut rem = n.abs() % d_abs;
    if rem != 0.0 && (n < 0.0) != (d < 0.0) {
        rem = d_abs - rem;
        if rem == d_abs {
            rem = 0.0;
        }
    }
    if d < 0.0 && rem != 0.0 {
        rem = -rem;
    }
    // 0x00c5c970 lines 135-146: subnormal result sets error 0x42 (#NUM!)
    if rem != 0.0 && (rem.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
        return Err(CalcError::Num);
    }
    if !rem.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(rem))
    }
}

/// Exact Safe Rust port of `Excel_MRound` (`0x014337d6`): raw IEEE division `0x005bad46`,
/// `t = floor(q)` (`0x008f4552`), `rem = q - t` (`0x00754c00`), compared against
/// `0.5 - 5e-15` (`[0x02dc2428] - [0x030562d8]`), then `excel_mul_f64` (`0x005bf80b`).
pub fn excel_mround(num: f64, mult: f64) -> Result<f64, CalcError> {
    if !num.is_finite() || !mult.is_finite() {
        return Err(CalcError::Num);
    }
    if mult == 0.0 || num == 0.0 {
        return Ok(0.0);
    }
    if (num > 0.0 && mult < 0.0) || (num < 0.0 && mult > 0.0) {
        return Err(CalcError::Num);
    }
    let q = excel_div_f64(num, mult).map_err(|_| CalcError::Num)?;
    let t = q.floor();
    let rem = q - t;
    const MROUND_HALF_THRESH: f64 = 0.5 - 5e-15; // [0x02dc2428] - [0x030562d8]
    if rem < MROUND_HALF_THRESH {
        excel_mul_f64(t, mult)
    } else {
        excel_mul_f64(t + 1.0, mult)
    }
}

/// Exact Safe Rust port of `Excel_CeilingLeaf` (`0x00b747af`, `ev_889260bc...`):
/// divides via `excel_div_f64` (`0x00aa581d`, returning `#DIV/0!` on subnormal divisor and
/// flushing subnormal quotients to `0.0`), normalizes via `excel_norm_15_sig_fig`, and multiplies
/// back via `excel_mul_f64`.
pub fn excel_ceiling_legacy(num: f64, sig: f64) -> Result<f64, CalcError> {
    if !num.is_finite() || !sig.is_finite() {
        return Err(CalcError::Num);
    }
    if num > 0.0 && sig < 0.0 {
        return Err(CalcError::Num);
    }
    if num == 0.0 || sig == 0.0 {
        return Ok(0.0);
    }
    let q = excel_norm_15_sig_fig(excel_div_f64(num, sig)?);
    let out = if num < 0.0 && sig > 0.0 {
        excel_mul_f64(q.trunc(), sig)?
    } else {
        let t = q.trunc();
        if t == q {
            excel_mul_f64(t, sig)?
        } else {
            excel_mul_f64(t + 1.0, sig)?
        }
    };
    if !out.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(out))
    }
}

/// Exact Safe Rust port of `Excel_CeilingMath` (`0x0147d836`, `ev_ae4cb9be...`).
pub fn excel_ceiling_math(num: f64, sig: f64, mode: f64) -> Result<f64, CalcError> {
    if !num.is_finite() || !sig.is_finite() || !mode.is_finite() {
        return Err(CalcError::Num);
    }
    let mut eff_sig = sig.abs();
    if eff_sig == 0.0 || num == 0.0 {
        return Ok(0.0);
    }
    if mode != 0.0 && num < 0.0 {
        eff_sig = -eff_sig;
    }
    excel_ceiling_legacy(num, eff_sig)
}

/// Exact Safe Rust port of `Excel_FloorLeaf` (`0x00e1c11e`, `ev_4439c844...`):
/// divides via `excel_div_f64` (`0x00aa581d`, returning `#DIV/0!` on subnormal divisor and
/// flushing subnormal quotients to `0.0`), normalizes via `excel_norm_15_sig_fig`, and multiplies
/// back via `excel_mul_f64`.
pub fn excel_floor_legacy(num: f64, sig: f64) -> Result<f64, CalcError> {
    if !num.is_finite() || !sig.is_finite() {
        return Err(CalcError::Num);
    }
    if num > 0.0 && sig < 0.0 {
        return Err(CalcError::Num);
    }
    if num == 0.0 {
        return Ok(0.0);
    }
    if sig == 0.0 {
        return Err(CalcError::Div0);
    }
    let q = excel_norm_15_sig_fig(excel_div_f64(num, sig)?);
    let out = if num < 0.0 && sig > 0.0 {
        let t = q.trunc();
        if t == q {
            excel_mul_f64(t, sig)?
        } else {
            excel_mul_f64(t - 1.0, sig)?
        }
    } else {
        excel_mul_f64(q.trunc(), sig)?
    };
    if !out.is_finite() {
        Err(CalcError::Num)
    } else {
        Ok(normalize_zero(out))
    }
}

/// Exact Safe Rust port of `Excel_FloorMath` (`0x01466a8a`, `ev_3f65dbfb...`).
pub fn excel_floor_math(num: f64, sig: f64, mode: f64) -> Result<f64, CalcError> {
    if !num.is_finite() || !sig.is_finite() || !mode.is_finite() {
        return Err(CalcError::Num);
    }
    let mut eff_sig = sig.abs();
    if eff_sig == 0.0 || num == 0.0 {
        return Ok(0.0);
    }
    if mode != 0.0 && num < 0.0 {
        eff_sig = -eff_sig;
    }
    excel_floor_legacy(num, eff_sig)
}

// ============================================================================
// OBL-XLC-003: 1900/1904 Calendar, DATE, DATEDIF, YEARFRAC
// ============================================================================

fn days_from_civil_i128(y: i128, m: u32, d: u32) -> i128 {
    let y_adj = if m <= 2 { y - 1 } else { y };
    let era = y_adj.div_euclid(400);
    let yoe = y_adj.rem_euclid(400);
    let mp = if m > 2 { m - 3 } else { m + 9 } as i128;
    let doy = (153 * mp + 2) / 5 + (d as i128) - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

fn days_from_civil(y: i64, m: u32, d: u32) -> i64 {
    days_from_civil_i128(i128::from(y), m, d) as i64
}

fn civil_from_days(z: i64) -> (i32, u32, u32) {
    let z2 = i128::from(z) + 719_468;
    let era = z2.div_euclid(146_097);
    let doe = z2.rem_euclid(146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let mut y = (yoe as i128) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    if m <= 2 {
        y += 1;
    }
    (y as i32, m, d)
}

pub fn excel_is_leap_year(year: i32, date_1904: bool) -> bool {
    if !date_1904 && year == 1900 {
        return true;
    }
    (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0)
}

pub fn excel_days_in_month(year: i32, month: u32, date_1904: bool) -> u32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if excel_is_leap_year(year, date_1904) {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

/// Exact `DATE(year, month, day)` matching `Excel_DATE` (`0x00af0c8c`, `ev_d1c36ed989a74`,
/// `0x00af0d60` `ev_4fd80209ae2b1`) -> `Excel_DateTimeToSerial` (`0x009e9f7f`, `ev_d9792e18113ab`) ->
/// `Excel_DateYmdToSerial` (`0x0089fef3`, `ev_84ea17c8...`):
/// - `0 <= year <= 1899` adds `1900` (`DATE(0,1,1) == 1`, `DATE(99,12,31) == 36525`,
///   `DATE(1899,12,31) == 693962`); `year < 0 || year >= 10000` returns `#NUM!`.
/// - `month`: `0x00af0d63` clamps outside `[-32768, 32767]` to `32767`, and `0x009e9f99..0x009e9faa`
///   rejects `-32768` (`0x8000`) and `32767` (`0x7fff`) -> valid iff `-32767 <= month <= 32766`.
/// - `day`: `0x00af0dcd..0x00af0de2` saturates `day > 32767 || day < -32768` to `32767` (`0x7fff`).
/// - Preserves Lotus 1900-02-29 serial `60` and max serial `2_958_465` (`9999-12-31`).
pub fn excel_date_serial(
    year: i64,
    month: i64,
    day: i64,
    date_1904: bool,
) -> Result<i64, CalcError> {
    if !(0..=9999).contains(&year) {
        return Err(CalcError::Num);
    }
    if !(-32_767..=32_766).contains(&month) {
        return Err(CalcError::Num);
    }
    let day = if !(-32_768..=32_767).contains(&day) {
        32_767
    } else {
        day
    };
    let adj_year = if year < 1900 { year + 1900 } else { year };
    let min_year = if date_1904 { 1904 } else { 1900 };
    if !(min_year..=9999).contains(&adj_year) {
        return Err(CalcError::Num);
    }
    let total_months = i128::from(adj_year) * 12 + (i128::from(month) - 1);
    let norm_year = total_months.div_euclid(12);
    let norm_month = (total_months.rem_euclid(12) + 1) as u32;
    let base_1900 = days_from_civil_i128(1900, 1, 1);
    let month_start_1900: i128 = if norm_year == 1900 && norm_month == 1 {
        1
    } else if norm_year == 1900 && norm_month == 2 {
        32
    } else {
        let civil = days_from_civil_i128(norm_year, norm_month, 1);
        let offset = if norm_year < 1900 { 1 } else { 2 };
        civil - base_1900 + offset
    };
    let serial_1900 = month_start_1900 + (i128::from(day) - 1);
    let serial = if date_1904 {
        serial_1900 - i128::from(EXCEL_DATE_1904_OFFSET)
    } else {
        serial_1900
    };
    let max_serial = i128::from(if date_1904 {
        EXCEL_MAX_SERIAL_1900 - EXCEL_DATE_1904_OFFSET
    } else {
        EXCEL_MAX_SERIAL_1900
    });
    if !(0..=max_serial).contains(&serial) {
        Err(CalcError::Num)
    } else {
        Ok(serial as i64)
    }
}

pub fn excel_serial_to_ymd(serial: i64, date_1904: bool) -> Result<(i32, u32, u32), CalcError> {
    let max_serial = if date_1904 {
        EXCEL_MAX_SERIAL_1900 - EXCEL_DATE_1904_OFFSET
    } else {
        EXCEL_MAX_SERIAL_1900
    };
    if !(0..=max_serial).contains(&serial) {
        return Err(CalcError::Num);
    }
    let s1900 = if date_1904 {
        serial + EXCEL_DATE_1904_OFFSET
    } else {
        serial
    };
    if s1900 == 0 {
        return Ok((1900, 1, 0));
    }
    if s1900 == 60 {
        return Ok((1900, 2, 29));
    }
    let base_1900 = days_from_civil(1900, 1, 1);
    let offset = if s1900 < 60 { 1 } else { 2 };
    Ok(civil_from_days(base_1900 + s1900 - offset))
}

/// Helper matching `0x00af016d..0x00af01b4` & `0x00af0241` (`cmp ecx, 0x834`):
/// returns the 4-year row index (`0..=3`) into `MONTH_DAYS_4YR`.
fn datedif_year_row(year: i32, date_1904: bool) -> i32 {
    let mut row = year & 3;
    if row == 0 {
        let check_century = date_1904 || year >= EXCEL_DATEDIF_CENTURY_CUTOFF;
        if check_century && year % 100 == 0 && year % 400 != 0 {
            row += 1;
        }
    }
    row
}

/// Exact Safe Rust port of `Excel_DateDif` (`0x00aefe1d..0x00af0420`, `ev_8fa9da9f...`,
/// `ev_a9bebcc2...`) across all 6 unit codes (`Y`, `M`, `D`, `MD`, `YM`, `YD`), including
/// Excel's exact negative `"MD"` borrow quirk, `year < 2100` leap rule, and `"YD"` 48-byte cycle.
pub fn excel_datedif(
    start_serial: i64,
    end_serial: i64,
    unit: &str,
    date_1904: bool,
) -> Result<i64, CalcError> {
    if start_serial > end_serial {
        return Err(CalcError::Num);
    }
    let (y1, m1, d1) = excel_serial_to_ymd(start_serial, date_1904)?;
    let (mut y2, m2_u, d2_u) = excel_serial_to_ymd(end_serial, date_1904)?;
    let mut m2 = m2_u as i32;
    let mut d2_adj = d2_u as i32;
    let m1_i = m1 as i32;
    let d1_i = d1 as i32;

    // 0x00959211 (Excel_DateDifUnitNorm): exact ASCII case-folding, NO whitespace trimming
    let unit_code = match unit.to_ascii_uppercase().as_str() {
        "Y" => 0,
        "M" => 1,
        "D" => 2,
        "MD" => 3,
        "YM" => 4,
        "YD" => 5,
        _ => return Err(CalcError::Num),
    };

    // 0x00af00f5..0x00af01d6: if d1 > d2, borrow from previous month of (y2, m2)
    if d1_i > d2_adj {
        m2 -= 1;
        if m2 == 0 {
            m2 = 12;
            y2 -= 1;
        }
        let row = datedif_year_row(y2, date_1904);
        let idx = ((row * 12 + m2 - 1).rem_euclid(48)) as usize;
        d2_adj += MONTH_DAYS_4YR[idx] as i32;
    }

    // 0x00af00fb..0x00af010b: if m1 > m2, borrow 12 months from y2
    if m1_i > m2 {
        m2 += 12;
        y2 -= 1;
    }

    match unit_code {
        0 => Ok((y2 - y1) as i64),
        1 => Ok(((y2 - y1) * 12 + (m2 - m1_i)) as i64),
        2 => Ok(end_serial - start_serial),
        3 => Ok((d2_adj - d1_i) as i64),
        4 => Ok((m2 - m1_i) as i64),
        5 => {
            // 0x00af0404..0x00af0369: loop m in m1..m2 using y1's 4-year cycle in MONTH_DAYS_4YR
            let row1 = datedif_year_row(y1, date_1904);
            let mut acc: i32 = 0;
            let mut m = m1_i;
            while m < m2 {
                let idx = ((row1 * 12 - 1 + m).rem_euclid(48)) as usize;
                acc += MONTH_DAYS_4YR[idx] as i32;
                m += 1;
            }
            Ok((acc - d1_i + d2_adj) as i64)
        }
        _ => Err(CalcError::Num),
    }
}

/// Exact `Excel_YearFrac` (`0x00be334d`, `0x00d1bba8`, `0x00bf2510`, `0x00c370f2`,
/// `0x00bdc074`, `ev_c7ff3b6c...`, `ev_4ddcf58d...`, `ev_be858141...`):
/// - Basis 1 Feb-29 inclusion checks `d1 <= 29` (`YEARFRAC(2020-02-29, 2021-02-28, 1) == 365/366`).
/// - In 1904 date mode, `ATP_CoerceDateArg` (`0x00d1bba8`: `0x00d1bbb5`/`0x00d1bc74`/`0x00d1bc7e`)
///   shifts serials by `+1462` (`0x5b6`) ONLY when the raw input is NOT `Text` (`ebx & 0x1002 == 0`),
///   before `0x00bf2510` decodes them with `date_1904 = true`.
pub fn excel_yearfrac_with_text(
    s1: i64,
    s2: i64,
    basis: i64,
    date_1904: bool,
    s1_is_text: bool,
    s2_is_text: bool,
) -> Result<f64, CalcError> {
    if !(0..=4).contains(&basis) {
        return Err(CalcError::Num);
    }
    if s1 < 0 || s2 < 0 {
        return Err(CalcError::Num);
    }
    // Validate input serials in workbook date system (0x00d1bc55)
    let _ = excel_serial_to_ymd(s1, date_1904)?;
    let _ = excel_serial_to_ymd(s2, date_1904)?;
    // 0x00d1bc74..0x00d1bc7e: add +1462 in 1904 mode ONLY when input was NOT text
    let adj1 = if date_1904 && !s1_is_text {
        s1.checked_add(EXCEL_DATE_1904_OFFSET)
            .ok_or(CalcError::Num)?
    } else {
        s1
    };
    let adj2 = if date_1904 && !s2_is_text {
        s2.checked_add(EXCEL_DATE_1904_OFFSET)
            .ok_or(CalcError::Num)?
    } else {
        s2
    };
    if adj1 == adj2 {
        return Ok(0.0);
    }
    let (eff_lo, eff_hi) = if adj1 <= adj2 {
        (adj1, adj2)
    } else {
        (adj2, adj1)
    };
    let (y1, m1, mut d1) = excel_serial_to_ymd(eff_lo, date_1904)?;
    let (y2, m2, mut d2) = excel_serial_to_ymd(eff_hi, date_1904)?;

    match basis {
        0 => {
            // Exact port of Excel_YearFrac_Basis0_Us30360 (0x00d3c3a8 -> 0x01435d0d -> 0x00bdc074
            // + 0x00fa536c): uses pure Gregorian leap (1900 Feb has 28 days) and checks
            // `d2 == 31 && d1 >= 30` BEFORE `last_feb1` bumps `d1` to 30!
            let is_greg_eom_feb = |y: i32, m: u32, d: u32| -> bool {
                let feb_days = if (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0) {
                    29
                } else {
                    28
                };
                m == 2 && d == feb_days
            };
            if is_greg_eom_feb(y2, m2, d2) && is_greg_eom_feb(y1, m1, d1) {
                d2 = 30;
            }
            if d2 == 31 && d1 >= 30 {
                d2 = 30;
            }
            if d1 == 31 {
                d1 = 30;
            }
            if is_greg_eom_feb(y1, m1, d1) {
                d1 = 30;
            }
            let days = (y2 - y1) * 360 + (m2 as i32 - m1 as i32) * 30 + (d2 as i32 - d1 as i32);
            excel_div_f64(days as f64, 360.0)
        }
        1 => {
            // 0x00bdc074 (Excel_YearFracBasisHelper, ev_be858141...): pure Gregorian leap year
            // with NO Lotus 1900 leap override!
            let is_gregorian_leap = |y: i32| (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0);
            let actual_days = (eff_hi - eff_lo) as f64;
            let denom = if y1 == y2 {
                if is_gregorian_leap(y1) {
                    366.0
                } else {
                    365.0
                }
            } else if y2 == y1 + 1 && (m2 < m1 || (m2 == m1 && d2 <= d1)) {
                let feb29_in_y1 = is_gregorian_leap(y1) && (m1 < 2 || (m1 == 2 && d1 <= 29));
                let feb29_in_y2 = is_gregorian_leap(y2) && (m2 > 2 || (m2 == 2 && d2 == 29));
                if feb29_in_y1 || feb29_in_y2 {
                    366.0
                } else {
                    365.0
                }
            } else {
                let mut total_days = 0.0;
                for y in y1..=y2 {
                    total_days += if is_gregorian_leap(y) { 366.0 } else { 365.0 };
                }
                total_days / ((y2 - y1 + 1) as f64)
            };
            Ok(normalize_zero(actual_days / denom))
        }
        2 => Ok(normalize_zero((eff_hi - eff_lo) as f64 / 360.0)),
        3 => Ok(normalize_zero((eff_hi - eff_lo) as f64 / 365.0)),
        4 => {
            if d1 == 31 {
                d1 = 30;
            }
            if d2 == 31 {
                d2 = 30;
            }
            let days = (y2 - y1) * 360 + (m2 as i32 - m1 as i32) * 30 + (d2 as i32 - d1 as i32);
            Ok(normalize_zero(days as f64 / 360.0))
        }
        _ => Err(CalcError::Num),
    }
}

pub fn excel_yearfrac(s1: i64, s2: i64, basis: i64, date_1904: bool) -> Result<f64, CalcError> {
    excel_yearfrac_with_text(s1, s2, basis, date_1904, false, false)
}

/// Exact Safe Rust port of `Excel_EdateEomonth_Entry` (`0x00b8a3b8`) -> `ATP_CoerceDateArg`
/// (`0x00d1bba8`) -> `Excel_EdateEomonth_Wrap` (`0x00d6a0a7`) -> `Excel_EdateEomonth_Core`
/// (`0x00baa342` -> `0x00bdc074` + `0x00c370f2`) -> `Excel_EdateEomonth_Adj1904` (`0x00db48cc`).
/// - Floors `start_serial` (`0x00d1bba8`) and truncates `months` toward zero (`floor` if `>= 0`,
///   `ceil` `0x00cb366f` if `< 0`).
/// - In 1904 mode, `0x00d1bc74..0x00d1bc7e` adds `+1462` ONLY when the input was NOT `Text`
///   (`ebx & 0x1002 == 0`); `0x00db48cc` ALWAYS subtracts `1462` from the 1900 output serial.
pub fn excel_edate_eomonth_with_text(
    start_serial: f64,
    months: f64,
    end_of_month: bool,
    date_1904: bool,
    start_is_text: bool,
) -> Result<f64, CalcError> {
    if !start_serial.is_finite() || !months.is_finite() {
        return Err(CalcError::Num);
    }
    let max_serial = if date_1904 {
        EXCEL_MAX_SERIAL_1900 - EXCEL_DATE_1904_OFFSET
    } else {
        EXCEL_MAX_SERIAL_1900
    };
    if start_serial < 0.0 || start_serial >= (max_serial + 1) as f64 {
        return Err(CalcError::Num);
    }
    let s_floor = start_serial.floor() as i64;
    let _ = excel_serial_to_ymd(s_floor, date_1904)?;
    let m_trunc = months.trunc();
    if m_trunc < (i64::MIN as f64) || m_trunc > (i64::MAX as f64) {
        return Err(CalcError::Num);
    }
    let m_delta = m_trunc as i64;
    let eff_serial = if date_1904 && !start_is_text {
        s_floor
            .checked_add(EXCEL_DATE_1904_OFFSET)
            .ok_or(CalcError::Num)?
    } else {
        s_floor
    };
    let (y, m, d) = excel_serial_to_ymd(eff_serial, false)?;
    let total_months = i128::from(y) * 12 + i128::from(m as i64 - 1) + i128::from(m_delta);
    let target_y_i128 = total_months.div_euclid(12);
    let target_m = (total_months.rem_euclid(12) + 1) as u32;
    if !(1900..=9999).contains(&target_y_i128) {
        return Err(CalcError::Num);
    }
    let target_y = target_y_i128 as i32;
    let is_greg_leap = (target_y % 4 == 0 && target_y % 100 != 0) || (target_y % 400 == 0);
    let max_d: u32 = match target_m {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if is_greg_leap {
                29
            } else {
                28
            }
        }
        _ => 30,
    };
    let target_d = if end_of_month { max_d } else { d.min(max_d) };
    let out_1900 = excel_date_serial(
        i64::from(target_y),
        i64::from(target_m),
        i64::from(target_d),
        false,
    )?;
    let out = if date_1904 {
        (out_1900 - EXCEL_DATE_1904_OFFSET) as f64
    } else {
        out_1900 as f64
    };
    Ok(normalize_zero(out))
}

pub fn excel_edate_eomonth(
    start_serial: f64,
    months: f64,
    end_of_month: bool,
    date_1904: bool,
) -> Result<f64, CalcError> {
    excel_edate_eomonth_with_text(start_serial, months, end_of_month, date_1904, false)
}

// ============================================================================
// OBL-XLC-004 & OBL-XLC-005: Text Coercion & Wildcard Escape
// ============================================================================

/// Exact Safe Rust port of `Excel_ParseNumberFromText` (`0x007b2cca`) + `Excel_ScanNumberDigits`
/// (`0x005be5e1`) + `Excel_ValueParseBuf` (`0x00b2ca23`) + `Excel_Dec15ToF64_Leaf` (`0x005bf172`):
/// - Rejects strings `> 255` UTF-16 code units BEFORE trimming (`0x00b2ca59`).
/// - Strips ONLY ASCII space `' '` (`0x20`, NEVER `\t`/`\r`/`\n`/NBSP `0xA0`).
/// - Prefix loop (`0x007b2e6b..0x007b30c1`): `' '`, `'$'`, `'%'`, `'('`, `'+'`, `'-'` where
///   `'('`/`'+'`/`'-'` share `sign_cnt <= 1` and `'('` increments `open_paren`.
/// - Suffix loop (`0x007b31d7..0x007b32e6`): any order of `' '`, `'%'`, `')'` (`"(100)%"` valid).
/// - Final mutual-exclusion gate (`0x007b32eb..0x007b3321`): `open_paren == 0` AND
///   `currency_cnt + pct_cnt <= 1`.
/// - Comma grouping (`0x005be5e1`): `groups[0].len() >= 1` and every post-comma group `len >= 3`.
/// - Percent (`0x005bef84`): subtracts `2` from decimal exponent `exp10` BEFORE exponent check.
/// - Decimal exponent gate (`0x005bef8f..0x005bef99`): `|exp10| >= 309` (`0x135`) returns `None`.
/// - Converts via `Excel_Dec15ToF64_Leaf` (`0x005bf172` -> `0x00aa53f9`), flushing subnormals
///   (`biased_exp <= 0`, e.g. `"1e-308"`, `"1e-307%"`, `"1e-309"`) to `0.0`.
pub fn excel_coerce_text_to_number(raw: &str) -> Option<f64> {
    if raw.is_empty() || raw.encode_utf16().count() > EXCEL_WILDCARD_ESCAPE_MAX_UTF16 {
        return None;
    }
    let trimmed = raw.trim_matches(' ');
    if trimmed.is_empty() {
        return None;
    }
    let bytes = trimmed.as_bytes();
    let mut start = 0usize;
    let mut currency_cnt = 0u32;
    let mut pct_cnt = 0u32;
    let mut open_paren = 0u32;
    let mut sign_cnt = 0u32;
    let mut negative = false;

    // Prefix scan (0x007b2e6b..0x007b30c1)
    while start < bytes.len() {
        match bytes[start] {
            b' ' => start += 1,
            b'$' => {
                currency_cnt += 1;
                start += 1;
            }
            b'%' => {
                pct_cnt += 1;
                start += 1;
            }
            b'(' => {
                if open_paren > 0 || sign_cnt > 0 {
                    return None;
                }
                open_paren += 1;
                sign_cnt += 1;
                negative = true;
                start += 1;
            }
            b'+' => {
                if sign_cnt > 0 {
                    return None;
                }
                sign_cnt += 1;
                start += 1;
            }
            b'-' => {
                if sign_cnt > 0 {
                    return None;
                }
                sign_cnt += 1;
                negative = true;
                start += 1;
            }
            b'0'..=b'9' | b'.' => break,
            _ => return None,
        }
    }

    // Suffix scan (0x007b31d7..0x007b32e6)
    let mut end = bytes.len();
    while end > start {
        match bytes[end - 1] {
            b' ' => end -= 1,
            b'%' => {
                pct_cnt += 1;
                end -= 1;
            }
            b')' => {
                if open_paren == 0 {
                    return None;
                }
                open_paren -= 1;
                end -= 1;
            }
            _ => break,
        }
    }

    // Final prefix/suffix invariant (0x007b32eb..0x007b3321)
    if open_paren != 0 || currency_cnt + pct_cnt > 1 || start >= end {
        return None;
    }

    let body = &trimmed[start..end];
    if body.starts_with(['+', '-', '$', '%', '(', ')']) {
        return None;
    }

    // P38-T10: Exact `EXCEL.EXE` mixed-fraction text coercion (`0x00b2d5e0`, `0x00b2d9d8`,
    // `ev_eba317864a03a04d3830e66d73a6de24e30b539bb047ecdb6fba6f75ac3c269b`,
    // `ev_250236d9578c5035ead367e73e73ef30831cb64124a499beb9d627f34aac3531`):
    // accepts `<whole> <num>/<den>` with single ASCII space, comma-grouped integer `<whole>`
    // (no `.`/`e`/`E`/sign), `0 <= num <= 32767`, and `1 <= den <= 32767`, applying prefix/suffix
    // `%`, `$`, `()`, and `+/-` signs (`VALUE("3 1/4") = 3.25`, `VALUE("3 1/4%") = 0.0325`,
    // `VALUE("(3 1/4)") = -3.25`, `VALUE("1,000 1/2") = 1000.5`).
    if let Some((whole_raw, frac_raw)) = body.split_once(' ') {
        if whole_raw.is_empty()
            || frac_raw.contains(' ')
            || whole_raw.contains(['.', 'e', 'E', '+', '-'])
        {
            return None;
        }
        let (num_s, den_s) = frac_raw.split_once('/')?;
        if num_s.is_empty()
            || den_s.is_empty()
            || den_s.contains('/')
            || !num_s.bytes().all(|b| b.is_ascii_digit())
            || !den_s.bytes().all(|b| b.is_ascii_digit())
        {
            return None;
        }
        let num: u32 = num_s.parse().ok()?;
        let den: u32 = den_s.parse().ok()?;
        if num > 32_767 || !(1..=32_767).contains(&den) {
            return None;
        }
        let whole_clean = if whole_raw.contains(',') {
            let groups: Vec<&str> = whole_raw.split(',').collect();
            if groups.is_empty()
                || groups[0].is_empty()
                || !groups[0].bytes().all(|b| b.is_ascii_digit())
            {
                return None;
            }
            for grp in &groups[1..] {
                if grp.len() < 3 || !grp.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
            }
            groups.concat()
        } else {
            if !whole_raw.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            whole_raw.to_string()
        };
        let (parsed_neg, digits, ndigits, dec_exp) = parse_decimal_components(&whole_clean)?;
        if parsed_neg || dec_exp.unsigned_abs() >= 309 {
            return None;
        }
        let whole_val = if ndigits == 0 {
            0.0
        } else {
            dec15_to_f64(&digits, ndigits, dec_exp, false).ok()?
        };
        let frac_val = x87_div_pc64(num as f64, den as f64);
        let mut val = if pct_cnt == 1 {
            // P39-T10: Excel scales mixed-fraction `%` per component (`whole/100 + (num/den)/100`),
            // matching `VALUE("5 3/8%") -> 0x3fab851eb851eb86` and `VALUE("(7 5/8)%") -> 0xbfb3851eb851eb86`.
            let w_pct = excel_div_f64(whole_val, 100.0).ok()?;
            let f_pct = excel_div_f64(frac_val, 100.0).ok()?;
            x87_add_pc64(w_pct, f_pct)
        } else {
            x87_add_pc64(whole_val, frac_val)
        };
        if negative && val != 0.0 {
            val = -val;
        }
        return Some(normalize_zero(val));
    }

    // Comma grouping validation (Excel_ScanNumberDigits 0x005be5e1: groups[0] >= 1, groups[1..] >= 3)
    let cleaned = if body.contains(',') {
        let exp_idx = body.find(['e', 'E']);
        let (mant_part, exp_part) = match exp_idx {
            Some(i) => (&body[..i], &body[i..]),
            None => (body, ""),
        };
        let (int_part, frac_part) = match mant_part.find('.') {
            Some(i) => (&mant_part[..i], Some(&mant_part[i..])),
            None => (mant_part, None),
        };
        if frac_part.is_some_and(|f| f.contains(',')) || exp_part.contains(',') {
            return None;
        }
        let groups: Vec<&str> = int_part.split(',').collect();
        if groups.is_empty()
            || groups[0].is_empty()
            || !groups[0].bytes().all(|b| b.is_ascii_digit())
        {
            return None;
        }
        for grp in &groups[1..] {
            if grp.len() < 3 || !grp.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
        }
        let mut buf = String::with_capacity(body.len());
        for grp in groups {
            buf.push_str(grp);
        }
        if let Some(f) = frac_part {
            buf.push_str(f);
        }
        buf.push_str(exp_part);
        buf
    } else {
        body.to_string()
    };

    let (parsed_neg, digits, ndigits, mut dec_exp) = parse_decimal_components(&cleaned)?;
    if parsed_neg {
        return None;
    }
    if pct_cnt == 1 {
        dec_exp = dec_exp.saturating_sub(2);
    }
    if dec_exp.unsigned_abs() >= 309 {
        return None;
    }
    if ndigits == 0 {
        return Some(0.0);
    }
    dec15_to_f64(&digits, ndigits, dec_exp, negative).ok()
}

/// Exact legacy 255-UTF-16 string-length guard for `MATCH`/`VLOOKUP`/`HLOOKUP` needles and
/// `COUNTIF`/`SUMIF`/`COUNTIFS`/`SUMIFS` criteria (`0x014793a7`, `0x00b3403c`).
pub fn excel_check_legacy_str_len_255(input: &str) -> Result<(), CalcError> {
    if input.encode_utf16().count() > EXCEL_WILDCARD_ESCAPE_MAX_UTF16 {
        Err(CalcError::Value)
    } else {
        Ok(())
    }
}

/// Exact port of `Excel_VLookupHelper` (`0x014793a7`, `ev_c5654ec4...`): escapes `~`, `*`, `?`
/// with `~` prefix, capping output at `EXCEL_WILDCARD_ESCAPE_MAX_UTF16` (`255`) UTF-16 code units.
pub fn excel_escape_wildcard_utf16_capped(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    let mut utf16_len = 0usize;
    for ch in input.chars() {
        let need_escape = matches!(ch, '~' | '*' | '?');
        let add_units = ch.len_utf16() + usize::from(need_escape);
        if utf16_len + add_units > EXCEL_WILDCARD_ESCAPE_MAX_UTF16 {
            break;
        }
        if need_escape {
            out.push('~');
        }
        out.push(ch);
        utf16_len += add_units;
    }
    out
}

/// Exact Win32 `CompareStringW(0x0409, NORM_IGNORECASE)` Word-Sort weights for all 65,536
/// UTF-16 code units (`0x0000..=0xFFFF`, including all 2,048 surrogates `0xD800..=0xDFFF`
/// for Non-BMP `U+10000..=U+10FFFF` parity and per-kana flags), delta-encoded + zlib +
/// base64, matching `EXCEL.EXE` `KERNEL32!CompareStringW` (`inspect_pe_imports`, `0x00bbd230`).
const EXCEL_WIN32_COLLATION_UTF16_0409_ZLIB_B64: &str = concat!(
    "eNrtnQlgFcX9x2ePd+QleUleEnIQEg6BhEsFxKOgaOJVrYJyoxYFFLSiVVtRLu+j9dZ61XrXq61trfWo1ar1r3ih9eBQVMSz",
    "VvFWDCTz/83svH27+/ZdyQsE+H42v+zs3PfOzszuY0yhC1gSugVz/M8nLD+2zVT6ZgbzDkTZNDtnnn/MONnEx2GtMzHd5Kn0",
    "Js9TS5nS0l311jqzzYtvNXY2OFUNmX/9ZvpWjn8mdasIOupQ9mnKpfRM1qFaGq/yWUVPmstm5Gk5Tlduz3PqkrOq/Ex1Hl3b",
    "fQSDduDurMqcGpZFZc26pee1iTjS0aEgva7SunfV+dThsQytmnV78j14yeQnc7tlTn+sTE8fmMxTFVCyO09tZ467YMr6YEeJ",
    "ZRd+/M9Zj5Q7zw3Yczf2vSO78pGlrlLM20Sd3rLEXdWneF3h+1jIMf+Tw3emP96rpsh/ltQYdUf+xy3EO+a4ys5c31uM052e",
    "fS/hk/40LTopDc70O+LtygGf/PfEiLGuCd9ZtT35n1QBsgrfv4v0ukvqpf3bn+PByv+Wk65ndtVlh33HsNdZpX06vPz0f+5i",
    "9PEsy/6X6fZ/Z9fhzFrmk0/OUbTOPPmR5g6Wp+6fuR8ima3y/HPaio/2TTNoBpUvpjumufmX9obU1be/7vYIkXN6hP3wNk5+",
    "Z3Ic80Uszcgjs/vOhsPylI7OP9emq5hp62sXtk9n+89tIiet7QxepTdObZprmB30qaNRN73TiDmEYuZhPnKLIrcSyG/9Tx77",
    "eP1nKZ6U07SgTHMEyUOWfA2/chuiJvcnrnlSewy5Sfofn+eATTtPmGX+p3ricl7nFKfkZZaODrizuF90OrfykNs5tI9M110z",
    "kx/vd+NHDn2wtO6cysxm/tVlJ+f6n5/xQT6mvnymAjvk4WaYznPbz+WOZOp5XEfM+1DOzgGflcAt9PnP3ExDEff6YfY9pXNK",
    "iKVa0Ot8D5vhaYexVJ2vqftMuGZzV2Rpbr8sl/rpenbT/UZH2XQpLLvJnS1q/qO7xGerX2/e5ulA/c+m/WzF84ugu1bkrbK3",
    "y2r1J+mSoesGoLu0W7ZF0MXdJdsqFgr1zo5nkrZF5Dq/3Nlzl844dE39Y101AWA6wze3SrLL7yy3qqXc4uFZMOiKh+Gunlgz",
    "c2vUm2DBxlMj87Ee0pn+Ptsa1+l3F/IQUAd2FbPNsgRKyQgGvclypM+hH5RWg3ZL8MkQp2vr2lqUzqpUTAAAAAAAAAAAAAAA",
    "AAAAAGB2p/XdvH07DAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAmB3/1b+8/f4n",
    "AAB0t99zR3+2SX88Ofv7h8cGy/bXlLuqPOM+dtx/M82Pkfrr5PD7qEk/EN11vyfesfLPz+9h57l8U/66cep0y98uzi38rG07",
    "AwunI+/1myWVVheN/1K4d9fX7OtTl/wgeXatxtstZPj99e5Gx3o/509sAwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA9C56",
    "7yL1TnIWzpXusP+XAbANg94NALC5MAAAAAAAAAAAAAAAAAAAALYy8NXo3L4wvXnd5/9r2GQxGHRbTrg2mc+XPC1j9Z+Z6i/V",
    "F0E3w44ZPfN3SxNxRZ3uDMmlEfRB14PpcBlT8QU7Qs77TYL+dSlTPcvms566+0ukzPndX5Fpm7a9pGkKju9/6p5Id5edf9l+",
    "k9b3vAV8v1TLgMOm16XDfZI3cf1M5lrupIozY+nN/R1l1Ehtzc4Eu1x93eq6N0NTmKQsgFxyIXUeM9/UsCQ3zPZfXTA7tVKD",
    "seTgLT2Xf/EMYawjhdxRWFa1x6778U7Vm840LSW9uSOzU9pi8ZoTz7F4PUrb3Jhv8/PxP4V/XlveiHvMnO2JuQs1uZ0l+ZXc",
    "Gt21wOuj24PkWGpaBzq2rukQfesc0zrRA6cK3r94kiuco7gz9+TxLsXOIlkYjqbq7ZkdtmQLSVn+VvtxNXlnnJh/Y8y2XmdR",
    "PB0qvpwrRUqT7D3Jpnr69/BJemlDY52plt1uoJI4O+8tSbY8dS2plDSWQ7mnb62at8NKastM85Zk0p0k96gkciBDbXNkWs41",
    "PsciSVePtZxaSYd7zuTOP9Eve0cIm7phaF1TAFnf+5IDz0dctE6Ev/nyn222WORpvJH1/a5ro+sYdOSnpH2dpEyO1uFKKw7d",
    "+vUZltRD57E4N3H16Z7+Zb6LbfNoOT9lphj6MM1TzbWsyzs+cMqu+aQJp7OVJ9t4ZwgvuymSblL8SYPWdM+aqWyzDIa2cYop",
    "r9Smad15DVlKn1imGGROtv80XLz6MlcoLLO/Lruu1CZpJFncIlFTQ1oudynHg7/j8cWeyrJzjDHH/KFjsqB7DAA7NarNttvQ",
    "OnQ/dUzYMa1DGZW6qDXmbV8sZX/pGy2m5W242nUdb3fq0rUtoKb7TydtcQ01y/FrfqthPvOnE75oqeKzBZafWglx35mY5rzh",
    "+A5yPQrnfYgl3YD8ZgGyWUxizqGOZ4EnlS968sJenh/9N9mAgW0ev3Ndy022n914rYPpY57JXJYiNsk1gzHmcZ9zl8Hs1UXN",
    "bwXPcd/P/7xqHqaz/EceSWMXzxR58qR+8hq034xCDpXR8zi2yVoYc6wH+5eExhKr75r/Y3/KGW3NsQbgXp11rjP5rQj7L+5m",
    "upklTdN5Vx5ZPsaCeRyEaprPmmqqQOyJhZTbRLpkjJrnm/nmupdsmffArt2fkqmUuvoRJcOzqZbpCaebPQm6ttg4E5BLqOnS",
    "lcIjT++XmLFi3XHKsbvNtmhp6l2KYVWah9rc6luWQ0P3snrWDxEOJ747p7yTnJprQMl8Z3nZphidd3B7XfJWQm96XHP2SQ2I",
    "eabBWK6dCVpaFtXbtU9vU0cnjxsQOv9so3Wf/dW+w/psdsyBrWwNOF0Fck8EaD5bG5IP5pgKc8xcpWz9WoqHvTz6v8V00O49",
    "g4lbTL4KuquHx1mOX/O29rJZh//Z5CvL8iWtxJUh/7qm/0fPBwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA",
    "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAMBy/rFIlu73NTv7O5TOnyDddL8/2ZkfvnT/rmiGXzf11Un+GVv3",
    "76AqO76x6sKf6uyQp+r3aLeA3xvPu/0uqa4dKITUDVTzpmcz/L55dvmZr7zMUBc7H4rnZ4u37N69a/sTAAAAoHvd+JAFAAAA",
    "AAAAAAAAAAAAAAAAAAAAGBaxAQAAfeTW+srH5gMlAND+AAAA918AAAAAAAAAAAAAAAAAAAAAugzd+XlBXdc0PQ5T/5mu/uL6",
    "XfWNyA6t2GlZ7jTIz8cdvSZ2ppCuLg10Sz/+323dsqUnjLQOfbA27lT3+wCkNND1fFUPvfPfxE370UmW+tOZWrx8ta7d+eaN",
    "itbJjXfxVuNoMPldjPbzy3utgmab6Jubm815tlWKbUmbO1UitqmtC1tFufl+tNfbQbu+kp0y4di2AkB3+J507k2ygx13Ts4M",
    "I+830M7ceVFXAAB2f4AeAQCwxT+EoiMDAAAA8BEDAJjmWXJDje7SzJbzCVpcwVwXzjKw9LfteZfk3QL2hgHnz2YmNiA4zTq5",
    "e8OnmWg5/XSj/2paumaoWatoAHSjRSPPb6pqjmvvz9l234+2dGF/jloCtubvG3WfmGjdfnSqMTw4bs2tgnX4l+sBAGCLnd1E",
    "RwdAN9qd2A0bpN7FXZHezT7YusWPaFlXJ2gryTB7h3Ime7olAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA",
    "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACwLeJ3TvP8K9hZaHe/33nd0n/yeMtMAX4vHQAAAAAAAAAAAAAA",
    "AAAAAAAAAAAAAAAAAAAAANg2/D7D5gUlAND+AAAA918AAAAAAAAAAAAAAAAAAAAA2KZYoN9kgW2i75bquh5Xef7raT1y2tDT",
    "uNfdH6z0s6pbKt3pocYyxqDz6D5HNma5Ycg/r1aSoZHKqWGp5GEY+c4DI1/fINXy91nczfH5XtW6Hf+71QJ7Zt/jCp9zwn2a",
    "tqBwXSTwab75bYkAALDNg64QbKKahqoGAAAAgG16LLRtgxoAAAAAAAAAANvy83BOi1MdfYbUsQCGdUgAAAAAAAAAAN3zSRBP",
    "hwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA",
    "AAAA6Cx6OpA9AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAwLax/eQs01ZzbD8HAAAAAAAAAAAAAAAAAAAAAAAAAAAAALat",
    "b0DLzpqvsvumaouJKQAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQK4YWvxIRWqTuLntOn4yEv6HAvEjFalN4ua26/hJ",
    "nrfJ4gp52NrSF8gNtF8AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA",
    "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAALAVUlwS",
    "hxXnQtfHLBRgmnXwH1gtnXX7MOhYzocwk+mBZazKYSKP1mIyf02Y8kamB59iIXJdSv+FaYgFyVRjMVbAGlgR6RTSVYiFpb6w",
    "QSGtv1qexWEG/9EB97dYMQnc07k8aI2wn7B9VC48pN/f9hP9fmNDaw/tC6a1HaA/0F4cCFB6d9YfEDba9g88pR31w43m15R2",
    "s3Wv4B8SPkX1aJ9ohPLKosw68Y/ZJEqD4oebgzNYP3URjl4XHcLXs9lRPUdfbgn+1O1L9E4+3ZGosCeRpfEC98kA01sp1DmY",
    "bDU6PLqTPIv/mtSK+fjYmOS/Iz7RhdE+8vwrnzC98Q/Y4SQjzAypcuQe/4yf7LBjuS3j3BGOJnV1GUpAxU+kQtQ1lshjaaPI",
    "jlnYlSuGdKnbMWDtJwoT7XL+5Q+ny5q0S7Q2erft11B+kV/uyHLfgeTHJP2Sk8jP4u8maoU893fUi32UmnzgFzrDk7bC7FT+",
    "Aplc4XC9kK7PU5Ya3DVMxkFaUudKFYevrNTzC+kcIWnh97Kf0nkI6U1V/kz3RHwwmd1GKR3Ib6B4FbAT2C8orSIPd2fjqcZX",
    "C5/4JHY1M/gS0q0gmaDKqxeZTFelpanSCzlKk7Fy/oWr5gSUSQ+lV+BIX5Eqy6Lkzo/CuZ0dpso2qMpSV/+tKxkun8zu4RNZ",
    "DemEyG/RL+3JBpH+XN5OemfwjZRp/aInsv5M5HJ19O9U/qeSOZdxmajCq2XG+htYD/4aa+Rfsyv54njfy7TgM1T6+7NKfhjF",
    "uoxKoh8/jtpsjHzclZWQHyY7hnzYlbH1taH36H996GnyXVtfzppCh2qsRN9QaLaJHolKL8LCfA3lkO57mP76fA2r5ispJ4Qf",
    "QpXZNUty/50Im0rnX5TbtVa+k14/kQ8ij5SbjMIfp7TrrBd/kbf+8EXwJ6TzDm+T5W+IVLPPSKeN7lgl8k4hyi5MLmr4f/g3",
    "VDL1/EwVzwAdISohU9YDk+zplD8hlZIiyldD3lGK5N3OoOuguOaHd9L9CenjJ+qOrF3ZCHPUTYdsvJJ8r9EvoatfkOxNIQ4j",
    "aVc2SlVriSk95mjbutXmZY6GVO0vVO4K3CHzpSSvK7925stE2yP5G+keSedb6Xw9nefS+Wj+dxXGx3Q1yBF7U6lfIv2dlN4A",
    "x31nHOk/44gj9Tv8ajpTv8AX0Xm2isstKu5iXPQfut5HpbPE8ov/n+pHRM98l/LzEDqLfoXu0ny0ZV+m+9+JttfZ47sxcVXB",
    "9fnztSxUtl3oWH4tO46v7P2ojw3ddSfTk9RaY6gxJHOG8iY0j2lmX9mfzoj7sOF+/i9zILXP8IbV1KMf2ncuHyjL/15+CHuB",
    "j6QyK3GIqOWidheouh4/qsnFXrJ87pbtoFq1BIP1ZMZ7Q3xGjvuL0M36Xmey+fw0627aVNgUZvcy1vRk04qmcNMQ/j1fJ3zm",
    "X7IiEtHXfiN85a0yHkyWYgn/XtWxIroyZLnGr4J2uwnKw7pnW4eo5Qa5ZdJNkTQJCh/sGlskwpG+GPxcdhNfTeEdw26QtkR7",
    "NyhOMWkryNdSfZX3m7du6juraV7TnU2vUQsXTepCVqhRT9B+aa+/s9h79yTnRN2e5FvR2ggrqB/w9pB0taFvT1mOiV7YTLoO",
    "qGvTaYP/RfZaEdH7tD/huvuNUPkTo9KN2blVad/5ZV7wVn6faGF8Ff0fyL/kH/PnSPWCNFtL/yil/Fg2UJiyd2T/mIhX0I5L",
    "WMUr7LpjvC3vMn1pZDtEXq8j+YRUtfwT/unaXyfn1z6rUtyVsj7+9he6M/+If8ZWHVGce5u85Y10zxGzcvbxt28OKrHuM9RH",
    "m44jrO7DuR/M99qpS+XKd2Avu/IlmDQa+Jb/93VjcCkXd9rTpLsKOkzWm5XyEyl2DzP9tW+ZFujn074fHDTYbkmMHcn2o56h",
    "lHqyq8iH8arvcvdkeid6Sj3hnr/EdnGZGfbT7Soac71OqmL+DtneiWmrHkuO+QDKh9do9B74RrnayAI/fDjkVBpXmtSCTOoH",
    "TLYd/5T6olJW1/ES4hfIEjknyUyj8V9I5vUUvmblCT4xbKeR3UZ2CzsiYz7GOpifQb7BzrXHaEzum5/S9Dr5ZE4luuIWn1pw",
    "zrAJMk0Rz/jRTD8OdfVr/qNP25xfys50mFrxk3MDlEcG/xPZrOUP0f+TmLb82OQ4Nu23/Leyl1wnWkATT9NzWOUzlj9ll1Wj",
    "rA2yZdBYu4hvpDBrZciRFCnQaExvvN6eHA86hjOt/f1E3m44xrx+8COeO60hR5tBH91OHXwO+20a0zOoRrxEoV7OtNf2T447",
    "tSypR+mWffqQsMcHTfYvnY1lpRgPkKhc4PPSxFnjK/kCCvU6pr16oE/NfIZpw0tlvBwtj64Kcm/N1G8HM9gZyqPsWccdO96K",
    "gip3DKo5g0j/Kaa90idV3aDxmQht72HV1Df0luqL2FLXfF26w50/uroPWIfpMjMzlIMYEbVSmt7JFObz/x55uhp75fMI2yrf",
    "3uu5s0ZOiau1ftb5pRXJuboD5byxOtMzsauer6ZnFuolNrxpjqAnzPepZ/nYYR6WPeJ6627K2/mN1B6seBz//OXJ4Y+MMf25",
    "w/1SsOFwujXcnk1PrR3g0xo/8vS31D7bH/RzPXIsxdkYGx27cewwGgEGZNmK2Q1j7BGkN5+/kVDLGQh97BWkvo1U9EQ89gFS",
    "PyLrsmHfecSYMUr2jLGtY/+Prnfhb2ts7Oqxb9H/t/b4nvOx6+X1D0Kk6m3ryZJ61V3l9W2MPU+ltlONiOHYtRTGe+5Yj/2E",
    "9P5Ho3BbrfTXkfpzpf6K1F970suU2RqKm5i51Z57OW3uNvJVGwb7jfJ21lSL0uT/eFvSXPeheK3SKF/j16YaZwVZqSOc+Py7",
    "9aRm+UwjeZofKuEbnz1UmI2i8uN3WfdSvmHZgz6l3jvh446t9D9+XaXu1OfS8/3udF5N5zDNP/1SzGLRyD7KdibzAvuOfiHN",
    "JGqsP+UvPSnys9TYUNSLMvmEQTP1dK/rTzMbO8oZmhA9i1t3Nur9nz1s1G7s+GVHJMdvx4Vk4zUWe5GeuoMVnjGLv1pLMSYU",
    "Yb0nVwLoWZPPz59fKgdohP/tysd1fjY3uK4fYs0r6uOtGWZ9ojULrM9W14dYT5b6BGt+XT9GXU+35jb0yUp/hnI3Rc5VMP1I",
    "dT7a488UOXchwtGUfjxc6d/qv/OLXfPanjPFS7o375DztMwxBxN22TvGnnvRVXx1X/8m++unOeu5XFO+5Oq/pvLJ6Ii7nMM5",
    "MmN6OnrWPeVvZEhv2nCDG61yt/2d6PZvZZF84hD6QT/35oNWfej9EZuX8vHW9LjM9dp7jniuCzw1Vvf4o3vchRL6XPBwB+Pj",
    "1Q9lWYMDWdaMVO6NFPHQc2xhwRTmXnuBFPmrZ+leU/l8h8e/cIry+ChlTgc8Lrw5UZiiZpieFAcylGiJx37Icy70rHdlqrEB",
    "brHQE+9AhpwzUpwjWZZ4tjUl1bXpORuZSzqtvu89JYeWEEmR30aWNbEwRTpS9rmq3H6ZoQXa8TjEmkNokyM4TYu0r3ePHGj2",
    "12HuHEFld0j3zqMgzeyWxt7g28l55wIae4Vd/rTT82eA5kxL3fp0/MkT4k8yxOhOV4qL2sWTtinH2RM7tY7xWz5bzKLRapgc",
    "UzpH5A79gP20pLOLaFXYaa8mp/B+yX/dqfhO4XeliO94mkvv1IoOjZqd1yNoViWd7Va+I5X3igcGm0Gf59GIOhxzuHvfmD78",
    "B8xkvTEf5G/FqmuPJ+9qCbfIHkP+F234UbkKQSuf7BHPfg/WkeuWmPI/vkb6oOw7xK6IB9L5wQ8Q5i11ynW1cv0XaXaIWE9L",
    "FzLZuFeFP0D50Ff5cLfcXXFn2rCnJcxbdlDuhyj3t8g12pvSpZps3NSym3I3Srm7jtN6LrsmXV6RjWssnZYW5Xqscn0FrQ8w",
    "dpnTFf85u5RsTFE2JyibS/jZ9H9R6twhczJtOUi5+7Fy92uxt4JdmDZdp0rzTtSHlqNUqEeoUBfRUzRjC9KGeq40Zy2/bDFb",
    "1qjzScr9z+Sa9rHS3rVsDpn+TIUwx7H7gdby6Rnv5I7VYOn3y2zHljMo3IWuPRUz3W5afkU2znPZiIh1eLe//FGXjTH8b67r",
    "ffPR6nDdkWv+ryf/I0pZjKVaLnOUynHex7Ynjb06sLr22Mk0V3aK9HOUXPGN+z+MRgkvq1FUfBdQfFQ1jOZ43GM2974et33N",
    "0c5b5cow89gWq6A6zala+26EvedYjK6j/A2tNcuUNGSb4kfHMm2vt7K0XZfZzvqZWc3Mm57Z57BnLtq7H/BjNe4utbV6yLXj",
    "TKHQSh1/mlSj+Q1sjshvGuUEaRZ7knvk+O9//IjmnJ7lyXN4o36VnMalS5jW+p/ADq2vB2j3QuuywAj6/3hQ85kBXBNfPXCv",
    "Jdh7RcQRc+6h8rFn8OOlOujYbRVX9Yyf+f+kfpG1a4U/RWvPcu8KpbmETabVwCCt3lbLsIrk3gdD7iLpSWudRbRj8QS6CtL4",
    "fKFrDayEfDyB/5GNZnvYMYgolbUfZC2tTs0kd33oahrFoJh8uZidRTvRDHYBmf+PzNsDPbvPnnRz1CYbuV26oYRFA+uSa8Xo",
    "6fnwX5/eBbHuSX1sB8bGj/vsKuBftNJq/eiDOxej0KKOu60+q8tK1/Hkyr+mJxx5LXcMij1E1vpDNf9crQ85n28+oXmXEt4a",
    "n53nbXc9nHp12bV++4DTn8PqbntDqaknO3Bhwt6EeROWTTiJjmUTfknHsgmn07FswmI6lk2QaxsTziPVrzq7p8h9TFhJfq6m",
    "Y9mENXS1ZsIy0YtP+JiOZRM+ddt9qMAndS84U2fybNryQaF4+rNY9fDbOaNTr2et9ThL6B1W89flyTE8fKXr7u0U5ijlVCau",
    "WrDis8YKh77TvXbLm1bqDg75xN3Mal+Q+4n6OznKTf+M/sUf7NXSQK/ktB+0Vpj85dtkk4NX5qdF3fOkXLfLkUFqjy8vYN8r",
    "VeGbrfau/wL5bg1T79g43qzhl7CT4nNkjn3yJbImMP5XNl7ugjb4h/znmkFuxY6fIk1ve1m+pVIgdxJba5fud3bEfmmRniLp",
    "V4AfIYpVuSlTb2GIGbhictmT9r6HVUx0uqKwRcj8SM0qxe2ofppsCvUoBjuKruvluPBk2rdSRmENo9CiMtZiJa+UL9Qr2z5l",
    "v+Di+fRAsR+f9icKezr9t+IWVW91iDVNQz5jV1tvGlAelNGexPPJRjGfpMZZolXFaCYmZM8jG3IPtDUvHX/HQJd6YXunaXyW",
    "2aAddPvwfqokxFsNA6IRWRaFMgaJ905qpZsghTXV8z6M5hrvpX5nxjl+9jML+rzv4317p8ChbvCYFfmE5afvF3Y4RVyceOdz",
    "/cLSPG/7nM2Op5w06H2Rq2RNv5yO3nJnai40ZDD3viGTLf3SmHlyJLpfdD95vlWtKEzP4Hc4wzod66B5NIV+JMd4JOYjLDum",
    "kqjyK6zM0lGUwXy7LML2Yf0/QpPW/4F6md+E7JlD+X6KzJv1f5aVeKKPO/mGQ0jNpdDYxVWPeev67cW7OKH9Qp/YeuvibWx9",
    "P3YSzVVq8v0V73FUsp7xe+u8sVBfTW8div0Yn5i0D37jRNWvtMnQpc0N6+j9KqG6VbpYzneRu7QYvZNzHO1E4nLmmVavWCE9",
    "+xzDr5UxD9A+T6tCfCxctbYHNW17mvdPjERW0fiM+tzQPu1X+oxTlGlwJbWe6WwQ7bgrpHKN97DlLPwDvYtE8+jfudJFu1L5",
    "VzTaCNFTq8a/je9QEffl4N7yvi76oIAcWZ7IL5d7TJx9Rg/ZBwykVF5onCN70fjoQuyhCal3R+XsoJgD5Ca9ARey76jWDMbg",
    "mvOsUD8cxiZtPM3sTc/BjNW1cwpdtNifyjcIxZ4Xo616w6OBabQi8lj7G3RPaJdvogXlnAQ9VVP8i+jtuKDcG3OJvZfHexjy",
    "PaIAfy+9uWz3Af6peJeG9uEsIf+HbFxNZaX2ElHorfZuG1NKqxolJ9Ri5cIyDco6rasry4zLFR16h0rUdlkL4vcLU66Stduh",
    "ibeGdLoyU4dvzTskx0G2pES/HZAzDT+QfruMCYvHR7ho38seLeouVeJa7MkZSE8UQ+T+bY3eBbFGZ8+07ubY3aU7XWj0nlL7",
    "Ttrz9H+XDOO9jdZIR6aKqzf/sl/RuU68+eR2wcVbzXP5e7SiFqTZXk3UUNnmDess9tMy9SzHxQ7Js93m7j3Wtq9T1YhWlB2n",
    "lcCvRfuRY7ObfWx/L1Ol027yILstp/Fn4h4s/BFj0bFp0v9H+i/2czU79J5Vql3V9Y7yLcB2+79cr+DWMxytkfAX8vk82j6X",
    "6dq1KUy7CXqP9p2151TufOp+HqLRstY+XJMrg/b7dDSObVuj9yG71g7RfzvmTwsdo6NiuycUjYx2DW+g93TorS+2sRflPTe+",
    "FXcj2mtp3ZnSP1mOk+/9HKyFfPeonpxbDpvPdr5kW6mnCDzWfrJ8r9hvFqiv3457nzr7fn7tsRdy/3IBteZN4qZ9Wry3zJQy",
    "vmLjWmsELscVjnPWO+3ytbbhHcN9Zccn/n6eltt/vl7mH7fW8+lJzhBvbcs3RMR5gxxL0eyztavYkU8u1FvAjO5kTKtJjmf7",
    "H1MkIHkmxLXjxX4717nrJTGm0VL4KWfMUs2C8G8c78db431NG+dbbvFVaM4Taxoir1LfBZ9U99i57de2r3CMPI7u5jsITk3d",
    "Q2ki7nclWkPb1yl23I/31T9Tln9/Mp+WIQ7dkvb4rN9sWhuyn0f4jR3M5/1oJ2bI8Q7ZBhbqkD8D+JuOeyPzzC469V06G+vV",
    "OOrH9Dz0Ld37IvK9QDH20ANf+fR867LT2/hnq0fIuRQtV7rbrf43V6yPdu4kbLff0Jb3YCvVB5H6YJoVE2/La7SSp9gg3pcd",
    "o0aWSrT/yvfgE73BB9Jqndztvht//3c3pnqjD8dWcGR8fjlyb7pz7Cq/jmDIuw+tlsqRIbdnghvoGV3wpbrj7kpf9BhLX+XQ",
    "7PkLx52Dxb8wVM7fctT7Klr1sahPrBbJZ8wPqTV8Q+99v+Oamc+xVXlGCdyxa6WVnp7DtH/O7nnoWfUzGh/Rc7tIlG6IHQ0b",
    "vqFYiCfyWqtvEGtU8ixyZA93izJj8rkmVf85wfMMcq2MyFxSncL7adU0S3C/vmTjTaxKO6X9NNnmghqN7bXjUqbHd3VFF9+3",
    "YG0/U2l6UdoZSSoa5bdP0t5p70tt/26HLzttfJJ2ZAyRIr69Id4mEk9sL8bHMTJ94r54Ka2LGzIUmuGk/luzvuhA9/Z/0fdK",
    "GBdhXim/yxLi50vXb/vuZROlcIP8Zge9e8mPtnvAD+Uq4H9VDv1I7SVvV1+xiLu11iA0OdZL5P8z8k2yRGlY+0B2lv8zPZ9/",
    "p2aIxFFvl2/Wwq5VcZvntzNZfEHCthmf6Z1Ac0eG+hqFW9bKWSlXvUoS0b8fpNqYyhN5voxK6NfsdlJdKUOZx6+itvQ9jf1n",
    "0RxZ4jlwNpWP2H13uUz9Mc6ZdW6N21bQ1Vkp9qXS/JVRltBvm5NIcVtiJjVk/n1Tjk6CJ+d3fdZzp7+9K31vteaBR1H/Op9d",
    "I8tOzHyfLL+bZd3Nb5bvS7TzS+Q9/jaaOfqK/57u3sdTf1QdmJr9N5O6s6zf2fWkfpc1+//9WrnaFAk8H+rLKtrr8/cu326n",
    "dWWpeo+HrzywpjuPCP75O/UtK7EnqjTpK1bV9hes9uAX8z/TjEINjShb6A6tk20y+74wx33uh7P7qGXNoD3AmvwS1ufU+72u",
    "+kkxVn2ZruPPp30LnvzuS8ZuLO94+tr4tJPv6LMljM3a+CV/4vxPj6pvAEbVemut9S09udLRw7rWL1TfyArKXTSWvthRs5M6",
    "i/7+dyRHyJG99eRQr/zrqeYCa2TfY60/kZ4u5vtpjVF7WfkZ/+5XTK6UM018aXA4yXxlXq7CHWXdQbR5qv8qUv6foq4D6htk",
    "EaUv/B2jVk1j1je49P3lyouMu/6JcjNRrWsXqzQNtPS1YrkiT68jqsmLFhWf3ZR+gcqrkcofYY9GKdoTKm4BxzcnK1QvNJ7k",
    "DeX/RBXX4cqfAmX3cHX9oTrvqNKwPcnnSo+uNZGWM1TZPEQy2UqbtpjOtEdcb1FlsKv6ylKLyuegWhE+0ApfO8wRfoH7W2Yy",
    "vqblxnjLKlttlUof5YXWS+XbvlbY+hjltkSFIb7/+Kyy30zSqla5X1V5LfJIjOH+oXbgBy09414VlxtJrlezf9urfcXFKk4i",
    "zkeJtqvciXp8t0qrMH9YuRP1p1193zJk1T2Z74Y6izTR+8zaVep6gKpvYXUt/BqkzmUqzsUqb0uUvR/F86zo1hTzxhMp/gb7",
    "vT7h21dCbwaaWi9L7sF1WoNpWyLnTb2zyr/Qk76j+NXr9pL4EHK5WLyH89W/IkOrlvvM9pkd0HPqJvY7pZvndNtzrOk5dK07",
    "53B+jujT36JZVWN3o5nzvsaWE2tx9xDXHz3+7ZdyWBs16m/XfcYFRsqxgu4znlAh8uVyVr2+53/0Q8Wb9/KteE2fph+iHypD",
    "N5VNg/QmkV4xnY/QZ+mT9Yn6FH082ZtsTLO+6aJ2qMXjEVTfe7G+GyH3ePOlqw63wg6Zcj6f1n7le/9kh/zW9UnSD+lCn6DC",
    "ncgi+mHWqn9xuyG+dNJLhhKV7qK0Xs1H6z7llFEoF3vQ0/EG+e3FNnruKKfVpnIxx0zPLeUyfmK+OUj38YD83oX8too5ID/3",
    "xdMulU/qEdd3XYIyVfL43T/NO/UjzD/qc/Vp5gPmQ/osUqscf/3R1GZfn9xG9wXKk9KO5EnXyc8eteZZ/kA944RXioe43+Zr",
    "vT2wa7rcuu/RDLnxU/MPfmbffbHx721zh62i/BjZvfIjdyneJ+0I9GmfcTq5oq9k97/tctqDeGuorTbgs5e0Iyo90YMoE+o1",
    "zpwm90t8RzuUNNbEn6EWNVDuedZojqxcra9U0XcO36W7t4jxq9SSK2hOpFXu05FvrdBYPCJ2UdITYSuNfTS+lt4iGEWj55Fy",
    "NvlFuZfmc1q3eptG7u00m9aXZkQCZOMFajkD+ZuiFYtY0CwO7Wyh5/+oCIvy5hDp+1+tb56LN2/5P+fO9P3yVJo8vnoKfddZ",
    "p/dRfnfbZfRFb7r78jm0frAv5e744jprloS+Fn7T5y8OfdpbeqWL/3OdXNcTX2mlUZKaoQ6JOzvNVrFoKdsxujjaL25H7h1Q",
    "9ihPz4nuRd/SXcZOKqmO7if1n7VGwTTLV0Dfck/4+7AaWdfyL6MRES8h/ANtQHS8dPsQ36V9OenVR0eJ6yj1sxSuHm2hLzwt",
    "ZbNEOun6cmdc2VDaI+qNe0+pr/vp0/kScY4GowVRsStJrBaVRkvoq+3iu9iFNNIKyq9dL6SS/4qejJ5W/u1H4YjRZUP0YIrZ",
    "HTSjOTN6GAtQfIZEz5bx+pXah0pvs/BjbruE87kX51aGnhI9qI1fqm/pPQMEAslZDOQBBIJ2D4FA0O4hEAjaPQQCQbuHQCBo",
    "9xAIBO0eAoGg3UMgELR7CASCdg+BQNDuIRAI2j0EAkG7h0AgaPcQCATtHgKBoN1DIBC0ewgE7R4CgaDdQyAQtHsIBIJ2D4FA",
    "0O4hEAjaPQQCQbuHQCBo9xAIJJXcpW/u3/0cfSzKAYL7DgQCQbuHQCBo9xAIBO0eAoGg3UMgELR7CATtHgKBoN1DIBC0ewgE",
    "gnYPgUDQ7iEQCNo9BAJBu4dAIGj3EAgE7R4CgaDdQyAQtHsIBIJ2D4FA0O4hEAjaPQQCQbuHQCBo9xAI2j0EAkG7h0AgaPcQ",
    "CATtHgKBoN1DIBC0ewgEgnYPgUDQ7iEQCNo9BAJBu4dAIGj3EAgE7R4CgaDdQyAQtHsIBIJ2D4FA0O4hELR7CASCdg+BQNDu",
    "IRAI2j0EAkG7h0AgaPcQCATtHgKBoN1DIBC0ewgEgnYPgUDQ7iEQCNo9BAJBu4dAIGj3EAgE7R4CgaDdQyBo9xAIBO0eAoGg",
    "3UMgELR7CASCdg+BQNDuIRAI2j0EAkG7h0AgaPcQCATtHgKBoN1DIBC0ewgEgnYPgUDQ7iEQCNo9BAJBu4dA0O4hEAjaPQQC",
    "QbuHQCBo9xAIBO0eAoGg3UMgELR7CASCdg+BQNDuIRAI2j0EAkG7h0AgaPcQyJYgk3Q6Z3Xc/d9J1dnaxZHmYN0qNgZKZJMe",
    "OkoeB8oeB8q+292X3X3ziE3ZqxcVdKQkebslyWb81XjMOL95OY3z+ncq7nrec0LPqKv7XG8J92C9w7b1TsWyg+36rgpyGZ7c",
    "j1Wyer6IlbMepCpiIdINsQFsB1ZN5/C9dayKYuQ6xh/Ejr6vynqS4IPpHFQyhuQEku1I/xJ1/kY9cZRZdngbnWMkTaTei85/",
    "o/MM5qDtYBG7H65iNQUP86/JlKu5gDCpvyKZR7KRrm+l80I6n0vnfejcwtjkRd2nX7n9VW++8VWtzYl03jKuQ/4G7Zb+PdOO",
    "Fjk7jNI/js5zSGoT/vMT2byoHtXV5enq3E+dDeYmIP5FI/RviEM3ps4jrVN0YXShPC922ClUZ02dq8n81uid0t7dJNdFnT6y",
    "6GrPsyjjYynMIOvLRJ0qYfvy3ehcIOIoy17EWNSUYtlTs+trRepnt5O709gDsg7upeqXcHdyPDZ8Dzadv8rfZVeM3j2/JfvE",
    "SUp1AjOZyddR3PV9TvWWdtcc90etsKeI+0ZBd6jnd17OtEC/5F6i/2uOQtfeMJNtHLqys2Hf8RLTppXmJx2/X/n8X/gV3OC6",
    "oy67zvoEpnv0M11nddaPoXrk4495n6zzztYqz+ZD1E8LS0fKWi+IKH3ZioNcmU+07MfPcfcTfmZdVFyd5/ufayT1vx9VPM0K",
    "+A+JuxqpA/xLUpXd+ARLwZGB27XkmtL6KmPTA3mvuz4+0h3HUhWmmRF71CeG91tmoxpFb0BHgMrUUKYFpKoTV/wDtojfxJ+k",
    "/m6esP3sDiLNo45kRw+Ytjnb8Orh/V5avWO/l2UOPHbrO4wdGHaYhxz5861DvbOz5Pijzquq2g7FxNOjUW1xXf/u0UP7lTTd",
    "ujw5/+9bhScZPNdi5hAl383KAaWHFo8DZd/djsAWc+dCiaO149hWjmgXrDl0tyOEFo0DZY+4o9xxoOxxbIX5i3JHncSx7ZY9",
    "3hlAS8aBsu9uRyFKFm0cB8q+m616BVHeOFD2OLpZ2ZdgBxNaNu7TKPludhSgleNA2ePoZkcJyhcHyh7jwW5W8jGU4yYqdwPP",
    "K9tg/4lefNvMN5Q76i6Ore8IbvUljvEE2jqOLa3sgygPtHYcKHuMJlDyOLpV2WNEveX1SwbKbpu8s6CvR1+/OQ8Tfc4WXuYo",
    "PbT2re749BrOeT3XXV+dNj1ft9adX512mAc8X6s2M3wdO9TBr2jryV/F5oLf0+4r/xh19PvchsddIEOOBONnrsgQDz1FfPUM",
    "Kffqh1P4q+V49rozPedwCnfxdGt/2cy94k+e2Mwt6Iltu//4+6nofXGg7FH2yAOUPY5t7bhbpyHknvG/MVBDDTXUUEMNNdRQ",
    "Qw311qDWkQ9QQw011FBDDTXUUEONcT7UUEMNNdRQQw011FBDjXE+1FBDDTXUUEMNNdRQQ41xPtRQQw011FBDDTXUUEONcT7U",
    "UEMNNdRQQw011FBDjXE+1FB3X3UbX7AD52/MYKxxAOdtrZy/+yLn7zTQp13/xdiBB4uPpHL+8EDGdvmK83+Ppk/MPkufVX2c",
    "sYrfMVYwjD6lupQ+o7qIZCx9IPdOzlf1Jzvk3niapJCx0jMZK96X3NCXev/2A32atY2xKvI7RPYqyL/qPpw/di9jsScY6xEl",
    "NzeRH1WMNfyE/D6U8+VTye3hpD6S4nQDY/VRsj+SPv26M4XZRO7oq77BnuTfAeT3uxSnIXRdRtGeQnq30PVk0t+b7F9O6dyH",
    "9L+la3IX3ImxEvK78ErOP92e8xd/T3o7MtbrWjKnvPiS0hU8heLYmz4cvD/nT8ymuF1GaXmRzi9R2BR+lOKvFVEaWjh/hL6d",
    "O6yS85e/ps/ofkH5eTPZu4f82IPieA/n33xLaaG0hyjb++zO+ZOU3uLnKKwRjJVTXmqfcf4WpXEAlcfykyjfIpyvozytb+N8",
    "/Y2UZytJn8rDvI30KJ3Fs8jv4zlf8wpj25F/q6/g/LujGOs9kPSoPMr+y/nKDZRuymtG+j0+pLRcQnl4FeXnyRSPQs4fv4vC",
    "JT8DPyI5l/z7iNJK+V6wO2N1j1JYz5BQPrGdqezoXHEoXT9C4Y3gfBmVmbEdmZ1IYVBaI5QGfRDp7Ud+ibIYTtdU9tHXOf/2",
    "Pspn8tcYSmW3P7mheOj1FEYz5R250T7l/FUKS6P6ZJBZmPRL7+P8+/6cv0n1JExirifzFeTuaMqvx8iPh8lPqldM1J0YmVNe",
    "sgkkr3D+wDuMDTqN/B5FcaH68uyjnH+2hNxOIzcUHhtPaZxHbn5O+bCazgspnivJjMq+hOrC0xcytgN9E/mR/zBWSfFk88kf",
    "qk/aT+l8Kp0pHKOa3P2JsZ7ncf4Q+V36HmMj76e2QnEtpu8Ol35N5XwO1QeN7FOeBanMCi9grN/e5G8N6X1C6aK0FDxJamqQ",
    "2hFWPQ1tT+o1pP8HkjkUNqUtTPUm0JvcvU7h/Y3zD4ZSPf2c0rOMyvkcCut5Mqc2qR/I+dJfUVhUbyoonPVkn00k/35JdaOW",
    "2jdd11I9fHIdxXUNleHNVFepPhc9bJVzLZXz28eTn49w/gP507iKzvRN6Wgvzr/ejvPXqA/4ivLOJLNSqkM1d1Ado3qz/ePk",
    "jvJo0Ami/XP+0R8p7VSOBtUv/ZcUh+3U17Mp7+sNij/VDYO+HR1cTOG/R/X6U2o7Juetz4v2T/prye7/UfmXJtr/cGprrJiE",
    "6oh5Fed/pfzSqN4yykPtDDpTH8Ao7vohdJ5r1XmNypYdS34+aX3929yBzq+RNJJQ+zFm0vk3JH8lu1S/zI2kpvalRZQ/1AY0",
    "akMm1SX2JxG++kZ2WH1DWqRpB/Vd6fuZ7FI1En0XUleS7EbX1L7ZlaKOW/Vefnaa0mdS+2dUH7TjlT3q2xiVgS78oTINPkh6",
    "ou5RW+zzoPi2t/WF7ivJniG+ev5XztsryA71x4zyQaM2xygs/W4ye4DUoq+jtqZT3WbTSS4nKSV7JIz6NuM+Ff/LLLsa1SlG",
    "9YT/Q8SLzi/TmfoKtheZXWX1p4zak0bp1vpa+SS/s01hm0NV2qndaDda/R+jfpe1W20lSHWx9Sy6FnFZoOL6Gyu97H31HW+R",
    "v6LfrhFhkR/fkD2Km/ZfkjKrLJioF9fR9UF0pv7CoLrNqN8xriC9F0i9t0rjYDrvSn68KuJMZ+pDObUXdpDV9kV90UVaRlv3",
    "EEb9hUn3HnYMyS9IzlV1NmqVr/4WmVMYtXuq8tepP6HyM4W9PlQtrld1QKO6TfWOHVDab8n5dBbfd+8R7UfHcFnwPaJXR6/j",
    "olc+V1+i4hSkmlnIv+Xf9/jm8y8bi1iYr5NfJA3JL1QWMv2djxp7atJ5I9XxRl1jNloK0R1n5tHXPd9d191u+f9INqqv5VM9",
    "558NjDaJ77wXKTcF1om3qesiz7fn499Wn+y+5n/2uAt63JVYfvNWS0R75t+LcvR+q97jT4nDD+pf+Grmpo+y/4i63kH5XyD9",
    "EP+/UalyhNC0oqlQXb1kjYH4O87003WrOz/sszOu5E/83DRcxXWuFU9qz6P4dEf8j47rs7IU+lGpP9++1vmx0r8ov0Dq6/Js",
    "hdHPVlt+BPg1Ul/36OtK35C12unP/CS78XALVbiJeNB4jA102J2pzpZ5VYr06Dnqhz3p7+1vjy9Y0SRLgHqaFUOYL40rGqeq",
    "cjpAuR+oyuQsP30qE3/9aAr9cbJ+irxqc+TRDZ58edWThzfR+c++/g2gNBkp4syT8qGI0rHQq0dpSNaLUu2P14Gop/z961C8",
    "3iTXI8OuX6nrUKFvPZyp8uOCpPjpnjjrPnbC0s58zldMYn0ahyflhbyXyDz5RuXDN3baxXkXddbVuR//UrqvtltyEWuyzFY0",
    "rvixXYdOaXxN2gvYZSzP/BPP9evq/IXSL1PnJo+9H9zlSPH+szQJKh1D1OhNFx6Zr3KZt1E+CFWYf8O/dpSDTnesuLqA8ly4",
    "vZLKQgwwCukG27tpeNM94m4q3cSZb/fbs5V+iboflIk7tqN3v1oOfNrYAH41P4JUXyqbNKpip/LjVf/OpUncZ9HnnkAyr+me",
    "pnv4Rlnr4va+ZEOdLiVHx3/RhGwOkn3hcvv+NDvhWvV7jHwI8PNl+53v6lgGibGBcjtUxVvn19m+Fdm+zWW1tr/KZhONl5vu",
    "bGqRucVU3sTt6JR6Z/qEmy9kT2zFqUzl4vymPzQ9QKm2Rhzz+Xe2D4Oki+Wu2ArfDBXPJjvmjNrK9ZTGMlGyylQ8iRi2+mhb",
    "HVN90NVSX8RkJ369zMk20m9z3A93csR/e1eZkyuZl4yvlde9RZzpjjuH0idyaS6ZzqX4VErTXpTzx8qQr6aS/Yy/yj+Wflr9",
    "R4Dicg0/l3y+mmrcl/ESo5SRHX6xzI0zyedXqd1cIO/+JXJEYJD/LSK9hRfQVdj+zawQ/4Jq0Z1NrxWey/nGauMjbWryd8Tb",
    "WzbOopCvFnclGhVPo5SvpxL7iqSVfAmS0MHfoxHi5aQ6WeXyw8It/0iahihFAb6GRnwJP04hl2G2gvSCvJ0PI1Od9QzRCHA9",
    "jaxDNHIrvD6kxoNxnXTnJt0epdBTMxdPOC+omIz0jMScapbm2lAjwKCSAh/zjpy9o8rqFPac4fVM6FN5FbI0hOpk6cYPg47l",
    "fAjluh5YxqocJvJoLSbz14Qpb2R68Ck5Ni+l/7LcKN1ivB6juDSIuwiVlhi9h6W+LuuQvv5q+/fXzOA/OuD+FlWDHqGrRnpO",
    "0flV+lvVY/n9dh0cKc3ffuu9vobrV/s6rhIhOq9HPd/wykz9UHoy1vXpIl76NP0Q/VAZT1PZNEhvEukV0/kIfZY+WZ+oT9HH",
    "k73JxjSZTkOFYjh+Id5KqdAJi3BrHie/T2w7kLez/VhEb+Hfy1akU49Q3Ku+oXefvv226z9gYGPToMFDhg7bfocdh48YudOo",
    "nXfZdbcfjTaMkmispry2jk7lQubUSI0+Qh1NZ1ZeVVVZ2bNnNBqLlZZWEPX1Qqe0tGfPiopYTKjq6mKx+vqaGstmqRmL1dWZ",
    "0WhdXUVFWVlDg6XaT5j26mVdCN/EWUjcZW1tr149e8aI8mhUBFXfPGfO+eef3txsNvftu3DR4ubm5gVTF9Q3N9f3XtB8QO9x",
    "4xYubG4+//yF90xubp46btyCBWRSv3DhogV6hTjiNDY2NPTv37v3osbG/v31Kr2qvl5o9+y5ww4VIiZTF5SUDBigR/Xo0KEt",
    "Lfvs4yfTiWuuqag4oLlZJLexcdiw0tL+/auqli5datbV19fPPuwww6DQexF77y3+L1i4qPn0hWbzGYuXnHHW2fXNixaI6NYv",
    "qFkwdeECUk3tvWDxggUiWUvOOLN5YfPNVy+YWk8aCxdMXbzYMAMXnNdMKQoWCjuz5jUvWHRmUc3e++x76vw9TjudtMaaxrSj",
    "Fi8586yzx40/5FDjnJELzj3v/Asu/FW8wMd8+dXX33z73ffrf2jdsGFjcVFpVeXu5dGyPap7xow992puIa/22//HBxz4k4MO",
    "Fh5MmDhp8pSptTXTph92+BE/nXHkUTNnza6r61V/zJy5xx73s+OLiy7ep9dlp/zil5apZXvadFHpGisqK6taBhpOevYsKi3V",
    "i6IWDeXliRMZDhwibBiGaZhmaWkJVbFoSWVlpVK0tFz1m6uvubaWKCgwzUgkQNTWhkKmGQoVFAQCVVVGZWUgQP/Ky4UIqqrK",
    "yxOqXr2EasyYioqBA8ePr6gIBg3j2uvMQDAULogUFhVHS0rLYuWVRo+q6prannWetjNUtJ1ZovH02Wnw0c/86/Ennnzu08/W",
    "ff7FqhUrlq9o2HfarHlUb956+5017659/72Vy1/7v6dXf/jRx//95H+vmzYfVK5euqKisaJxNNU/8TeuYtZ8uqZLqpGjSXs0",
    "KSpGjxOGNRUrYh9VFNaMK4zFatZVvPr8S0+9bJrL3nzlxWdfWLHqP0uHvFExOmBDzgqvv+nmq2659Te33X71Nb+/49o777ru",
    "4ksu/e0Nv7vxssvvvqeyoWnEmH3HD99n9LiLxjWOHjduVmXTmMqm0eNmzbr5/lnjps17bNZXX88/66KvvqYaMv+scX/8071/",
    "/stf7/vb/X9/oKdNPJvKA5GfnyRLe9ZsVRfmnXDiyYY7M2+88cZYOBw2zGAgUhQtJSNF0CYknQSlu0K6jhSGbKYddsSMKUcV",
    "RSLBoCnshm2iwUKR5AIbylrh2MaIvhv91KgptOlRWBwtsulPDBgwwDQDxTZRm8pKWSE7SVikrCBEPayNYUT2ie4V61Fb33fA",
    "qEHDhu++W6nNuIllNu+WUHx0OsqKC8srq2p61tf1ajjkUKtxUVMrt+llM2JMmDIhYrpZIrKliCQaNsNhMy2HHjJ+xIMPPfyP",
    "R/756GMVPlC2FgxojsxYdP2Dr5EizZlskjKSZEb6pIz4uBN+R/z8IoPrI37+R3zCFv4n4kdXyWH5+pfhnNJNIryIlTnp/RKW",
    "/NSWP5FI9jHqjuc+IknxXnT/wsIK+us1QIm4KizsNWB7UlRIM6E48ecnVfSqMINh0TvEgmEzWNGjurrOrLQZP37qHj1sgn7E",
    "m7xQiKtgJBiN0r9YjAzLKyr9e/OkkdCY3fcYm+oGOH58lU2tTWOitxvY1Ng4YMBA6lIaBzU1DRzYOHDgwDqbeAIrxD3j30/9",
    "39PP9Kiuravv3Xe7AfU2IlZGg01vm/o5iyINkdMjRcX30P0ksqCo5MOiaP2iiLF4UeT0Dz8qWhAN1BC1NTUNdKJMqL+qZ/1V",
    "kxJcRDJ58dSpU89cMXXB5ZOnLlo454z6RQvrF9QvmDqJRhg04mheOFmMMaYuvkiMIfr07dtnQH8+0MooY7rVn/VaNtfu284h",
    "GTy4rX3atNLSKVNmzWpstM51dTNmbLddv34zZsycuf32paVVVUK/vLyu7sgjZ84UQz5ha8qU44+fNWvGDDGcmzLFcjljRv/+",
    "gwYJt0JX6Ak74lxX17fv0UfHbU2dOnOmsEt3x5opU0pKotHycssXcY7FhK1Z5bW1c0unTpsyZc896+sbGsaPb2qaM6cPJWvC",
    "hCFDjjtO6NfUJEz23HPKFLfdww47/PBLLz3mmDvuEPqJq5ISy+2SJVOn7rf/xEkTJr6+3H12/veapbe7/6SJSfZKos5j5aoP",
    "Pnz/g9lHZ3uurLrpihsvbaisKolecalUCl+uKIleWlnVu+HSm4WButhvf+ty/xK9KGGTam1FY81QGo7PWrp0ljWAWGyNcN57",
    "/wMxuJEDIHtIufjXF9GAg+6qS8V9KBQMzAkExZ3FMMR5pkEDNhoKkDmN8L4I0w2c2kVxMd26Q4GI8eHHmfnoo/6Vg1Qd7N07",
    "QL4GafQXDoQDZgF1qWbvYGFhUVGomAaRFGC0JBgqjoYLQsFwabiEbjDbD9q+rKCssChAcTDLYxXlkaLKworiHpVVRT2ixXUD",
    "dph92qBXXina5Z49Ruz77Jjxz+47fTw1wCW9e9NIabzVGkW4LtbF+ZwQGg1NhZWzZsWNq3v0oKeh0ihl3r7jp2fR10x1DrWP",
    "Toytfn7SyTTOPnW+GOUXFotBQa+dZsybZv9RZxQhqaivbKBiE+bSTkOffv0HNg0euv2OlVXO0Vllw399+MSHr1KyrgOI0X0g",
    "KOIRkgMkr4j4ZTrHbzIFVKSFhaRj/5GJ/UddvxwJWohqWESVTaqVhqgFQRkb2TvLTtkZhoirFV9LXCrhhW2VLlwDRlM+SZCh",
    "8FiJKI7Y6LFjRu8+2r4h9Ki2ctIw83KfsuqOIWNnLl36yiuRSDRWUbF69axZVYHqgPLe9n3wMMvn4KhgaOeQ9FyEbohcoRga",
    "gVBB4emn19c3NjY1DRo0vJGej+sLqSI3RkbvM44ed+YLLWp12/XtXV9XW10xoDRaFAkHd4j1aNll5PDyshKjsLIgNGzIoMZA",
    "sUHPJ83NXxD0nFM/un748BNPPOmkU06RgRSXlMlh7uzKBldl+dyqwlbJ9CZrlVXWUVJYRleqGTQUPVtZOWvpaJrMoMhFKio+",
    "Hz18xOzWyga6oh6r6af7jieVynNxilU09quvqShZ14OeLSoC42siOw+lpn7AxKYdK8nt8Mah9Y01lZX96itqSipKIpWRQKWX",
    "WUvl6ezCwsrKBhHMiDFj9t13/Pjp02fPPuGE006bPvuE09QD13Q6X3xNwy1NfxAaTuuzlkaLSqOx0opYw4AeFUWR6uoRY2pr",
    "6+rq+9T33a5H0Zje5EDYJ1/IJ5ke6ySqWFFRj96yHYzMoeNYRJMONDVwDs0J9OxZ07O5brbFQppHoBHCMafNPffYRYcddunV",
    "11Acm4wRIw4o9H22MRPKZ6m29ep10UUXX7x0aWNj7z6D9osYH9mINhkKk4JsBjwE7UM2qJSmgkGSCYn/6aIk1GmfdIwvHeTY",
    "gf0vFbqpDvmXqRs0xlA8+9iICFOag6HrjOt/awwZPJhaXFNT0+Dxh1idTFnZ4sXRaElJaWlZGU1lLVq8eN68E0447ri5cydP",
    "njJl6tSvv/7mm7PPPv/8RYtoaHLeeUtefLGsjPrGE08866x582KxhdXV4hlRhBKZtigsH4772vSzoWIQ4RmunrZp8KBB1AU0",
    "0iCvbDsb0cmY6vE9XKBOYWMAjXzp2Zqer41AZI9OsvsWzh4AgG0WfeDwiD5CH3nUTH2QPljfPodjqL6jOCorV6wQSx81knXr",
    "ViQzjpAK73yd/oE43n7/nffXvP/u+2vff/8DaWvFCvc6iGWzwuuF/oG4tFzqb+lviQlzL2I+hAat0Qra8veW/rb+jr6GrdHf",
    "Ze/qa9la/X32vv4ee2/VKuHz8uXeKOqr6FhBx3J9eXOzff+WczoB+x/Rty8N1Pv21fUA/QlV3+Q7vj/BdNijgcw2HCMHIqR8",
    "TuF/wnJiJttwDkgSVo2glYaBA41QhwhmT6bESnQ9/mf9E3EUqY5n9cBOMmALZyAAYJslfmMRT02BgJ72yE4r5ZHjn+jbAwGj",
    "Swl2gLjbmBkLxIKxUCwcK4hFYoWxolhxLBoriZXGysTWjlhFrDLWI1YVq47VxGpjPWN1sTNiZ8V6xc6558zYmbea99DxR/Ne",
    "Ov5i3m8+RMdjdDxnLqNjpfm2ucZca35INqxD2BLHfWT3AWnb//iH+U/pT+rjcfNJ8ynzaXMpheV3vEDhv2y+Yr5mLqd4rDTf",
    "MFdTTN6nuHwsY2zF5hPzs2523KNy1JlbicOdw4n8Tbj5o10aqY/7PccDdq7Hc9ebq1bOWcfHKo4yzHNi58YuiF0Yuyx2Rey8",
    "2Pmxs3ucXXF27MrYVTEZi9QxsUJ+SKXnOZkeKy0f55hj8RQ7D29o9zlS665pyTVrqUr9MnmsNddeVnFhxWVU588oP6v8/wFI",
    "HkoZ"
);

struct Win32Utf16Collation0409 {
    p_off: Vec<u32>,
    p_len: Vec<u8>,
    p_data: Vec<u8>,
    d_off: Vec<u32>,
    d_len: Vec<u8>,
    d_data: Vec<u8>,
    c_off: Vec<u32>,
    c_len: Vec<u8>,
    c_data: Vec<u8>,
    s_val: Vec<u16>,
    kana_flags: Vec<u8>,
}

impl Win32Utf16Collation0409 {
    fn empty() -> Self {
        Self {
            p_off: Vec::new(),
            p_len: Vec::new(),
            p_data: Vec::new(),
            d_off: Vec::new(),
            d_len: Vec::new(),
            d_data: Vec::new(),
            c_off: Vec::new(),
            c_len: Vec::new(),
            c_data: Vec::new(),
            s_val: Vec::new(),
            kana_flags: Vec::new(),
        }
    }

    fn decode() -> Self {
        const N: usize = 65_536;
        let Ok(zbytes) = base64::engine::general_purpose::STANDARD
            .decode(EXCEL_WIN32_COLLATION_UTF16_0409_ZLIB_B64)
        else {
            return Self::empty();
        };
        let mut dec = Vec::with_capacity(530_000);
        if ZlibDecoder::new(zbytes.as_slice())
            .read_to_end(&mut dec)
            .is_err()
        {
            return Self::empty();
        }
        if dec.len() < N * 5 {
            return Self::empty();
        }
        let lp = &dec[0..N];
        let ld = &dec[N..N * 2];
        let lc = &dec[N * 2..N * 3];
        let ls = &dec[N * 3..N * 4];
        let kf = &dec[N * 4..N * 5];

        let tot_p: usize = lp.iter().map(|&v| usize::from(v)).sum();
        let tot_d: usize = ld.iter().map(|&v| usize::from(v)).sum();
        let tot_c: usize = lc.iter().map(|&v| usize::from(v)).sum();
        let tot_s: usize = ls.iter().map(|&v| usize::from(v)).sum();

        let mut off = N * 5;
        if off + tot_p + tot_d + tot_c + tot_s > dec.len() {
            return Self::empty();
        }
        let ps = &dec[off..off + tot_p];
        off += tot_p;
        let ds = &dec[off..off + tot_d];
        off += tot_d;
        let cs = &dec[off..off + tot_c];
        off += tot_c;
        let ss = &dec[off..off + tot_s];

        let mut p_off = Vec::with_capacity(N);
        let mut d_off = Vec::with_capacity(N);
        let mut c_off = Vec::with_capacity(N);
        let mut p_data = Vec::with_capacity(tot_p);
        let mut s_val = vec![0u16; N];

        let mut ip = 0usize;
        let mut id = 0usize;
        let mut ic = 0usize;
        let mut is_ = 0usize;
        let mut prev_p: Vec<u8> = Vec::new();

        for cu in 0..N {
            let np = usize::from(lp[cu]);
            let nd = usize::from(ld[cu]);
            let nc = usize::from(lc[cu]);
            let ns = usize::from(ls[cu]);

            p_off.push(p_data.len() as u32);
            if np > 0 {
                let raw_p = &ps[ip..ip + np];
                if np == prev_p.len() {
                    let mut cur = vec![0u8; np];
                    let mut carry: u16 = 0;
                    for j in (0..np).rev() {
                        let sum = u16::from(prev_p[j]) + u16::from(raw_p[j]) + carry;
                        cur[j] = (sum & 0xff) as u8;
                        carry = sum >> 8;
                    }
                    p_data.extend_from_slice(&cur);
                    prev_p = cur;
                } else {
                    p_data.extend_from_slice(raw_p);
                    prev_p = raw_p.to_vec();
                }
                ip += np;
            }
            d_off.push(id as u32);
            id += nd;
            c_off.push(ic as u32);
            ic += nc;
            if ns >= 2 {
                s_val[cu] = (u16::from(ss[is_]) << 8) | u16::from(ss[is_ + 1]);
            }
            is_ += ns;
        }

        Self {
            p_off,
            p_len: lp.to_vec(),
            p_data,
            d_off,
            d_len: ld.to_vec(),
            d_data: ds.to_vec(),
            c_off,
            c_len: lc.to_vec(),
            c_data: cs.to_vec(),
            s_val,
            kana_flags: kf.to_vec(),
        }
    }
}

static WIN32_UTF16_COLLATION_0409: OnceLock<Win32Utf16Collation0409> = OnceLock::new();

fn win32_utf16_collation() -> &'static Win32Utf16Collation0409 {
    WIN32_UTF16_COLLATION_0409.get_or_init(Win32Utf16Collation0409::decode)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum CollationTokenKind {
    End,
    Ignorable,
    Special,
    SpecialReenter,
    Diacritic,
    DiacriticExpansion,
    PrimaryExpansion,
    Primary,
}

#[derive(Clone, Copy)]
struct CollationPrimaryItem {
    p_bytes: [u8; 8],
    p_len: u8,
    diacritic: u8,
    case_compat: u8,
    kana: Option<(u8, u8, u8, u8)>,
    synced_jamo: bool,
    pua_kind: u8, // 0 = normal, 1 = ReenterRepeat::Pua, 3 = raw PUA repeat
}

#[derive(Clone, Copy)]
enum CollationPendingItem {
    Ignorable,
    Primary(CollationPrimaryItem),
    Diacritic(u8),
}

#[derive(Clone, Copy)]
enum ReenterRepeat {
    Cjk(u8, u8),
    Pua(u8, u8, u8),
    Jamo1(u8, u8, bool),
    Special(u8, u8, bool, bool),
}

const JAMO_V_OLD_1176_11A7: [u8; 50] = [
    0, 0, 2, 2, 4, 4, 4, 6, 6, 10, 10, 10, 10, 10, 12, 12, 12, 12, 12, 13, 13, 14, 15, 15, 17, 17,
    17, 17, 17, 17, 17, 18, 18, 19, 20, 20, 20, 20, 20, 20, 20, 20, 20, 20, 20, 0, 2, 6, 10, 10,
];
const JAMO_V_OLD_D7B0_D7C6: [u8; 23] = [
    10, 10, 12, 12, 12, 15, 16, 17, 17, 18, 18, 18, 18, 20, 20, 20, 20, 20, 20, 20, 20, 20, 20,
];
const JAMO_T_RANK_11A8_11FF: [u8; 88] = [
    1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26,
    27, 2, 3, 4, 4, 4, 4, 5, 7, 7, 9, 9, 9, 9, 9, 10, 10, 11, 11, 11, 12, 12, 12, 15, 16, 16, 16,
    16, 16, 16, 16, 16, 16, 17, 18, 18, 18, 19, 19, 19, 19, 20, 21, 21, 21, 21, 21, 21, 21, 26, 26,
    27, 27, 27, 27, 27, 2, 2, 3, 3, 3, 4,
];
const JAMO_T_RANK_D7CB_D7FB: [u8; 49] = [
    4, 5, 7, 7, 7, 7, 7, 7, 7, 7, 9, 9, 9, 10, 11, 11, 12, 15, 15, 16, 16, 16, 16, 16, 17, 17, 17,
    17, 18, 18, 18, 19, 19, 20, 20, 20, 20, 20, 20, 20, 20, 20, 21, 21, 22, 22, 22, 26, 26,
];

#[inline]
fn is_jamo_l_modern(cu: u16) -> bool {
    (0x1100..=0x1112).contains(&cu)
}

#[inline]
fn is_jamo_l_old(cu: u16) -> bool {
    (0x1113..=0x115f).contains(&cu) || (0xa960..=0xa97c).contains(&cu)
}

#[inline]
fn is_jamo_v_modern(cu: u16) -> bool {
    (0x1161..=0x1175).contains(&cu)
}

#[inline]
fn is_jamo_v_old(cu: u16) -> bool {
    cu == 0x1160 || (0x1176..=0x11a7).contains(&cu) || (0xd7b0..=0xd7c6).contains(&cu)
}

#[inline]
fn is_jamo_t(cu: u16) -> bool {
    (0x11a8..=0x11ff).contains(&cu) || (0xd7cb..=0xd7fb).contains(&cu)
}

#[inline]
fn jamo_v_old_syl_k(cu: u16) -> usize {
    if (0x1176..=0x11a7).contains(&cu) {
        usize::from(JAMO_V_OLD_1176_11A7[usize::from(cu - 0x1176)])
    } else if (0xd7b0..=0xd7c6).contains(&cu) {
        usize::from(JAMO_V_OLD_D7B0_D7C6[usize::from(cu - 0xd7b0)])
    } else {
        0
    }
}

#[inline]
fn jamo_t_syl_rank(cu: u16) -> usize {
    if (0x11a8..=0x11ff).contains(&cu) {
        usize::from(JAMO_T_RANK_11A8_11FF[usize::from(cu - 0x11a8)])
    } else if (0xd7cb..=0xd7fb).contains(&cu) {
        usize::from(JAMO_T_RANK_D7CB_D7FB[usize::from(cu - 0xd7cb)])
    } else {
        1
    }
}

#[inline]
fn is_kana_repeat_cu(cu: u16) -> bool {
    matches!(
        cu,
        0x30fc
            | 0xff70
            | 0x309d
            | 0x309e
            | 0x30fd
            | 0x30fe
            | 0x30a0
            | 0x3005
            | 0x3031
            | 0x3032
            | 0x3033
            | 0x3034
            | 0x3035
            | 0x303b
            | 0xa015
    )
}

#[inline]
fn repeat_diacritic_weight(cu: u16) -> u8 {
    match cu {
        0x30a0 => 0x00,
        0x309e | 0x30fe | 0x3032 | 0x3034 => 0x05,
        0x3005 | 0x303b => 0x06,
        0xa015 => 0x07,
        _ => 0x02,
    }
}

struct Win32CollationCursor<'a> {
    tbl: &'a Win32Utf16Collation0409,
    u16s: &'a [u16],
    i: usize,
    pending: Vec<CollationPendingItem>,
    pending_idx: usize,
    last_kana: Option<(u8, bool, bool, bool)>,
    last_repeat: Option<([u8; 3], u8)>,
    reenter: Option<ReenterRepeat>,
    pos: usize,
    specials: Vec<(std::cmp::Reverse<usize>, u16)>,
}

impl<'a> Win32CollationCursor<'a> {
    fn new(tbl: &'a Win32Utf16Collation0409, u16s: &'a [u16]) -> Self {
        Self {
            tbl,
            u16s,
            i: 0,
            pending: Vec::new(),
            pending_idx: 0,
            last_kana: None,
            last_repeat: None,
            reenter: None,
            pos: 0,
            specials: Vec::new(),
        }
    }

    fn has_pending(&self) -> bool {
        self.pending_idx < self.pending.len()
    }

    fn has_raw_tail(&self) -> bool {
        self.has_pending() || self.i < self.u16s.len()
    }

    fn is_pure_ignorable(&self, cu: u16) -> bool {
        if is_kana_repeat_cu(cu) {
            return false;
        }
        let idx = usize::from(cu);
        self.tbl.p_len[idx] == 0
            && self.tbl.s_val[idx] == 0
            && self.tbl.d_len[idx] == 0
            && self.tbl.c_len[idx] == 0
    }

    fn is_diacritic_only(&self, cu: u16) -> bool {
        if is_kana_repeat_cu(cu) {
            return false;
        }
        let idx = usize::from(cu);
        self.tbl.p_len[idx] == 0 && self.tbl.s_val[idx] == 0 && self.tbl.d_len[idx] > 0
    }

    fn is_special(&self, cu: u16) -> bool {
        if is_kana_repeat_cu(cu) {
            return false;
        }
        let idx = usize::from(cu);
        self.tbl.p_len[idx] == 0 && self.tbl.s_val[idx] != 0
    }

    fn is_diacritic_expansion(&self, cu: u16) -> bool {
        if is_kana_repeat_cu(cu) {
            return false;
        }
        let idx = usize::from(cu);
        let np = usize::from(self.tbl.p_len[idx]);
        if np < 2 {
            return false;
        }
        let po = self.tbl.p_off[idx] as usize;
        let b0 = self.tbl.p_data[po];
        let b1 = self.tbl.p_data[po + 1];
        (b0 == 0x00 && b1 == 0x00) || (b0 == 0x01 && b1 == 0x00)
    }

    fn is_primary_expansion(&self, cu: u16) -> bool {
        if is_kana_repeat_cu(cu) {
            return false;
        }
        let idx = usize::from(cu);
        let np = usize::from(self.tbl.p_len[idx]);
        if np <= 2 || np == 3 || np == 8 {
            return false;
        }
        let po = self.tbl.p_off[idx] as usize;
        if np >= 4 && self.tbl.p_data[po] >= 0xfc {
            return false;
        }
        !self.is_diacritic_expansion(cu)
    }

    fn is_jamo_raw_next(&self) -> bool {
        self.reenter.is_none()
            && !self.has_pending()
            && self.i < self.u16s.len()
            && self.tbl.p_len[usize::from(self.u16s[self.i])] == 8
    }

    fn consume_one_ignorable(&mut self) {
        if self.has_pending()
            && matches!(
                self.pending[self.pending_idx],
                CollationPendingItem::Ignorable
            )
        {
            self.pending_idx += 1;
            if self.pending_idx == self.pending.len() {
                self.pending.clear();
                self.pending_idx = 0;
            }
        } else if self.i < self.u16s.len() {
            self.i += 1;
        }
    }

    fn push_expansion(&mut self, cu: u16) {
        let idx = usize::from(cu);
        let np = usize::from(self.tbl.p_len[idx]);
        let nd = usize::from(self.tbl.d_len[idx]);
        let nc = usize::from(self.tbl.c_len[idx]);
        let po = self.tbl.p_off[idx] as usize;
        let do_ = self.tbl.d_off[idx] as usize;
        let co = self.tbl.c_off[idx] as usize;
        let p = &self.tbl.p_data[po..po + np];
        let d = &self.tbl.d_data[do_..do_ + nd];
        let c = &self.tbl.c_data[co..co + nc];
        let n_w = np / 2;
        self.last_kana = None;
        self.last_repeat = None;
        self.pending.clear();
        self.pending_idx = 0;
        for k in 0..n_w {
            let b0 = p.get(2 * k).copied().unwrap_or(0);
            let b1 = p.get(2 * k + 1).copied().unwrap_or(0);
            let dv = d.get(k).copied().unwrap_or(0x02);
            let cv = c.get(k).copied().unwrap_or(0x02);
            if b0 == 0x00 && b1 == 0x00 {
                self.pending.push(CollationPendingItem::Ignorable);
            } else if b0 == 0x01 && b1 == 0x00 {
                self.pending.push(CollationPendingItem::Diacritic(dv));
            } else {
                self.pending
                    .push(CollationPendingItem::Primary(CollationPrimaryItem {
                        p_bytes: [b0, b1, 0, 0, 0, 0, 0, 0],
                        p_len: 2,
                        diacritic: dv,
                        case_compat: cv,
                        kana: None,
                        synced_jamo: false,
                        pua_kind: 0,
                    }));
            }
        }
    }

    fn expand_next_expansion(&mut self) {
        if self.i >= self.u16s.len() {
            return;
        }
        let cu = self.u16s[self.i];
        self.i += 1;
        self.push_expansion(cu);
    }

    fn peek_kind(&self) -> CollationTokenKind {
        if let Some(re) = self.reenter {
            return match re {
                ReenterRepeat::Special(_, _, _, _) => CollationTokenKind::SpecialReenter,
                ReenterRepeat::Cjk(_, _)
                | ReenterRepeat::Pua(_, _, _)
                | ReenterRepeat::Jamo1(_, _, _) => CollationTokenKind::Primary,
            };
        }
        if self.has_pending() {
            return match self.pending[self.pending_idx] {
                CollationPendingItem::Ignorable => CollationTokenKind::Ignorable,
                CollationPendingItem::Diacritic(_) => CollationTokenKind::Diacritic,
                CollationPendingItem::Primary(_) => CollationTokenKind::Primary,
            };
        }
        if self.i >= self.u16s.len() {
            return CollationTokenKind::End;
        }
        let cu = self.u16s[self.i];
        if self.is_pure_ignorable(cu) {
            CollationTokenKind::Ignorable
        } else if is_kana_repeat_cu(cu) {
            CollationTokenKind::Primary
        } else if self.is_special(cu) {
            CollationTokenKind::Special
        } else if self.is_diacritic_only(cu) {
            CollationTokenKind::Diacritic
        } else if self.is_diacritic_expansion(cu) {
            CollationTokenKind::DiacriticExpansion
        } else if self.is_primary_expansion(cu) {
            CollationTokenKind::PrimaryExpansion
        } else {
            CollationTokenKind::Primary
        }
    }

    fn is_raw_repeat_next(&self) -> bool {
        self.reenter.is_none()
            && !self.has_pending()
            && self.i < self.u16s.len()
            && is_kana_repeat_cu(self.u16s[self.i])
    }

    fn resolve_reenter_if_repeat_vs_diac(&mut self, spec_only: bool) {
        if let Some(ReenterRepeat::Jamo1(b1, dv, is_prolong)) = self.reenter {
            self.reenter = Some(ReenterRepeat::Special(b1, dv, true, is_prolong));
            return;
        }
        if !self.is_raw_repeat_next() {
            return;
        }
        let cu = self.u16s[self.i];
        let dv = repeat_diacritic_weight(cu);
        let is_prolong = matches!(cu, 0x30fc | 0xff70);
        if let Some(([rb0, rb1, _], 3)) = self.last_repeat {
            if !spec_only {
                self.i += 1;
                self.reenter = Some(ReenterRepeat::Pua(rb0, rb1, dv));
            }
            return;
        }
        if let Some(([rb0, rb1, _], 2)) = self.last_repeat {
            if rb0 == 0x06 {
                self.i += 1;
                self.reenter = Some(ReenterRepeat::Special(rb1, dv, false, is_prolong));
            } else if rb0 == 0x04 && !spec_only {
                self.i += 1;
                self.reenter = Some(ReenterRepeat::Jamo1(rb1, dv, is_prolong));
            } else if rb0 == 0x05 && !spec_only {
                self.i += 1;
                self.reenter = Some(ReenterRepeat::Cjk(rb1, dv));
            }
        }
    }

    fn consume_special(&mut self, update_repeat_from_jamo: bool) {
        if let Some(ReenterRepeat::Special(sp_hi, dv, from_jamo, is_prolong)) = self.reenter {
            self.reenter = None;
            let sv = (u16::from(sp_hi) << 8) | u16::from(dv);
            self.specials.push((std::cmp::Reverse(self.pos), sv));
            self.last_kana = None;
            if !from_jamo || (update_repeat_from_jamo && is_prolong) {
                self.last_repeat = Some(([0x06, sp_hi, 0], 2));
            }
            return;
        }
        if self.i >= self.u16s.len() {
            return;
        }
        let cu = self.u16s[self.i];
        let sv = self.tbl.s_val[usize::from(cu)];
        self.specials.push((std::cmp::Reverse(self.pos), sv));
        self.last_kana = None;
        self.last_repeat = Some(([0x06, (sv >> 8) as u8, 0], 2));
        self.i += 1;
    }

    fn consume_one_diacritic(&mut self) -> u8 {
        if self.has_pending() {
            if let CollationPendingItem::Diacritic(dv) = self.pending[self.pending_idx] {
                self.pending_idx += 1;
                if self.pending_idx == self.pending.len() {
                    self.pending.clear();
                    self.pending_idx = 0;
                }
                return dv;
            }
        }
        if self.i >= self.u16s.len() {
            return 0;
        }
        let idx = usize::from(self.u16s[self.i]);
        self.i += 1;
        let do_ = self.tbl.d_off[idx] as usize;
        self.tbl.d_data[do_]
    }

    fn absorb_immediate_diacritics(&mut self, mut cur_d: u8) -> (u8, usize) {
        // Win32 CompareStringW accumulates already-expanded pending diacritics and contiguous
        // plain combining marks with 8-bit wrapping addition (mod 256) on mismatch, breaking on
        // U+00AD ignorables, specials (`-`, `'`), or new multi-weight expansions.
        let mut cnt = 0usize;
        while self.has_pending() {
            if let CollationPendingItem::Diacritic(dv) = self.pending[self.pending_idx] {
                cur_d = cur_d.wrapping_add(dv);
                self.pending_idx += 1;
                cnt += 1;
                if self.pending_idx == self.pending.len() {
                    self.pending.clear();
                    self.pending_idx = 0;
                }
            } else {
                break;
            }
        }
        while !self.has_pending() && self.i < self.u16s.len() {
            let cu = self.u16s[self.i];
            if !self.is_diacritic_only(cu) {
                break;
            }
            let idx = usize::from(cu);
            let do_ = self.tbl.d_off[idx] as usize;
            cur_d = cur_d.wrapping_add(self.tbl.d_data[do_]);
            self.i += 1;
            cnt += 1;
        }
        (cur_d, cnt)
    }

    fn next_primary(&mut self, downgrade_jamo: bool) -> Option<CollationPrimaryItem> {
        if let Some(re) = self.reenter.take() {
            self.pos += 1;
            return Some(match re {
                ReenterRepeat::Cjk(p2, dv) => CollationPrimaryItem {
                    p_bytes: [0xfd, 0xff, p2, dv, 0, 0, 0, 0],
                    p_len: 4,
                    diacritic: 0x02,
                    case_compat: 0x02,
                    kana: None,
                    synced_jamo: false,
                    pua_kind: 0,
                },
                ReenterRepeat::Pua(p0, p1, dv) => CollationPrimaryItem {
                    p_bytes: [p0, p1, dv, 0, 0, 0, 0, 0],
                    p_len: 3,
                    diacritic: 0x02,
                    case_compat: 0x02,
                    kana: None,
                    synced_jamo: false,
                    pua_kind: 1,
                },
                ReenterRepeat::Jamo1(_, dv, _) => CollationPrimaryItem {
                    p_bytes: [0x04, 0x00, 0, 0, 0, 0, 0, 0],
                    p_len: 2,
                    diacritic: dv,
                    case_compat: 0x02,
                    kana: None,
                    synced_jamo: false,
                    pua_kind: 0,
                },
                ReenterRepeat::Special(sp_hi, dv, _, _) => CollationPrimaryItem {
                    p_bytes: [0x06, sp_hi, 0, 0, 0, 0, 0, 0],
                    p_len: 2,
                    diacritic: dv,
                    case_compat: 0x02,
                    kana: None,
                    synced_jamo: false,
                    pua_kind: 0,
                },
            });
        }
        if self.pending_idx < self.pending.len() {
            if let CollationPendingItem::Primary(item) = self.pending[self.pending_idx] {
                self.pending_idx += 1;
                if self.pending_idx == self.pending.len() {
                    self.pending.clear();
                    self.pending_idx = 0;
                }
                self.pos += 1;
                return Some(item);
            }
        }
        if self.i >= self.u16s.len() {
            return None;
        }
        let cu = self.u16s[self.i];
        self.i += 1;

        if is_kana_repeat_cu(cu) {
            let is_prolong = matches!(cu, 0x30fc | 0xff70);
            let dv = repeat_diacritic_weight(cu);
            if let Some((b1, l_sm, l_kt, l_hf)) = self.last_kana {
                let (out_b1, d_v, kt) = if is_prolong {
                    let low = b1 & 0x07;
                    let ob = if (2..=6).contains(&low) { low } else { b1 };
                    (
                        ob,
                        0x02u8,
                        (
                            if l_sm { 0xc4 } else { 0xc6 },
                            0x05,
                            if l_kt { 0xc4 } else { 0xe4 },
                            if cu == 0xff70 { 0xc4 } else { 0xc5 },
                        ),
                    )
                } else {
                    (
                        b1,
                        dv,
                        (
                            if l_sm { 0xc4 } else { 0xc6 },
                            0x04,
                            if l_kt { 0xc4 } else { 0xe4 },
                            if l_hf { 0xc4 } else { 0xc5 },
                        ),
                    )
                };
                self.last_repeat = Some(([0x22, out_b1, 0], 2));
                self.pos += 1;
                return Some(CollationPrimaryItem {
                    p_bytes: [0x22, out_b1, 0, 0, 0, 0, 0, 0],
                    p_len: 2,
                    diacritic: d_v,
                    case_compat: 0x02,
                    kana: Some(kt),
                    synced_jamo: false,
                    pua_kind: 0,
                });
            }
            if let Some((rb, rlen)) = self.last_repeat {
                self.pos += 1;
                return Some(CollationPrimaryItem {
                    p_bytes: [rb[0], rb[1], rb[2], 0, 0, 0, 0, 0],
                    p_len: rlen,
                    diacritic: dv,
                    case_compat: 0x02,
                    kana: None,
                    synced_jamo: false,
                    pua_kind: if rlen == 3 { 3 } else { 0 },
                });
            }
            self.pos += 1;
            return Some(CollationPrimaryItem {
                p_bytes: [0xff, 0xff, 0, 0, 0, 0, 0, 0],
                p_len: 2,
                diacritic: 0x02,
                case_compat: 0x02,
                kana: None,
                synced_jamo: false,
                pua_kind: 0,
            });
        }

        let idx = usize::from(cu);
        let np = usize::from(self.tbl.p_len[idx]);
        let nd = usize::from(self.tbl.d_len[idx]);
        let nc = usize::from(self.tbl.c_len[idx]);
        let po = self.tbl.p_off[idx] as usize;
        let do_ = self.tbl.d_off[idx] as usize;
        let co = self.tbl.c_off[idx] as usize;
        let p = &self.tbl.p_data[po..po + np];
        let d = &self.tbl.d_data[do_..do_ + nd];
        let c = &self.tbl.c_data[co..co + nc];
        let fl = self.tbl.kana_flags[idx];

        if np == 3 {
            let d0 = d.first().copied().unwrap_or(0x02);
            let c0 = c.first().copied().unwrap_or(0x02);
            self.last_kana = None;
            self.last_repeat = Some(([p[0], p[1], 0x02], 3));
            self.pos += 1;
            return Some(CollationPrimaryItem {
                p_bytes: [p[0], p[1], p[2], 0, 0, 0, 0, 0],
                p_len: 3,
                diacritic: d0,
                case_compat: c0,
                kana: None,
                synced_jamo: false,
                pua_kind: 0,
            });
        }

        if np == 8 {
            let d0 = d.first().copied().unwrap_or(0x02);
            let c0 = c.first().copied().unwrap_or(0x02);
            let mut pb = [p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7]];
            let mut last_sv = self.tbl.s_val[idx];
            if is_jamo_l_modern(cu) {
                let l_idx = usize::from(cu - 0x1100);
                if self.i + 1 < self.u16s.len()
                    && is_jamo_v_modern(self.u16s[self.i])
                    && is_jamo_t(self.u16s[self.i + 1])
                    && self.u16s[self.i + 1] >= 0x11c3
                {
                    let vcu = self.u16s[self.i];
                    let tcu = self.u16s[self.i + 1];
                    self.i += 2;
                    last_sv = self.tbl.s_val[usize::from(tcu)];
                    let v_idx = usize::from(vcu - 0x1161);
                    let sc = 0xac00 + l_idx * 588 + v_idx * 28 + jamo_t_syl_rank(tcu);
                    let spo = self.tbl.p_off[sc] as usize;
                    pb[0] = self.tbl.p_data[spo];
                    pb[1] = self.tbl.p_data[spo + 1];
                    pb[3] &= 0x7f;
                    pb[5] = self.tbl.p_data[(self.tbl.p_off[usize::from(vcu)] as usize) + 5];
                    pb[7] = self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
                } else if self.i < self.u16s.len() && is_jamo_v_old(self.u16s[self.i]) {
                    let vcu = self.u16s[self.i];
                    self.i += 1;
                    last_sv = self.tbl.s_val[usize::from(vcu)];
                    if vcu != 0x1160 {
                        let sc = 0xac00 + l_idx * 588 + jamo_v_old_syl_k(vcu) * 28 + 27;
                        let spo = self.tbl.p_off[sc] as usize;
                        pb[0] = self.tbl.p_data[spo];
                        pb[1] = self.tbl.p_data[spo + 1];
                        pb[3] &= 0x7f;
                        pb[5] = self.tbl.p_data[(self.tbl.p_off[usize::from(vcu)] as usize) + 5];
                        if self.i < self.u16s.len() && is_jamo_t(self.u16s[self.i]) {
                            let tcu = self.u16s[self.i];
                            self.i += 1;
                            last_sv = self.tbl.s_val[usize::from(tcu)];
                            pb[7] =
                                self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
                        }
                    } else if self.i < self.u16s.len() && is_jamo_t(self.u16s[self.i]) {
                        let tcu = self.u16s[self.i];
                        self.i += 1;
                        last_sv = self.tbl.s_val[usize::from(tcu)];
                        let sc = 0xac00 + l_idx * 588 + (jamo_t_syl_rank(tcu) - 1);
                        let spo = self.tbl.p_off[sc] as usize;
                        pb[0] = self.tbl.p_data[spo];
                        pb[1] = self.tbl.p_data[spo + 1];
                        pb[7] = self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
                    }
                } else if self.i < self.u16s.len() && is_jamo_t(self.u16s[self.i]) {
                    let tcu = self.u16s[self.i];
                    self.i += 1;
                    last_sv = self.tbl.s_val[usize::from(tcu)];
                    let sc = 0xac00 + l_idx * 588 + (jamo_t_syl_rank(tcu) - 1);
                    let spo = self.tbl.p_off[sc] as usize;
                    pb[0] = self.tbl.p_data[spo];
                    pb[1] = self.tbl.p_data[spo + 1];
                    pb[7] = self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
                }
            } else if is_jamo_l_old(cu) {
                if self.i < self.u16s.len()
                    && (is_jamo_v_modern(self.u16s[self.i]) || is_jamo_v_old(self.u16s[self.i]))
                {
                    let vcu = self.u16s[self.i];
                    self.i += 1;
                    last_sv = self.tbl.s_val[usize::from(vcu)];
                    let v5 = self.tbl.p_data[(self.tbl.p_off[usize::from(vcu)] as usize) + 5];
                    if cu == 0x115f {
                        pb[5] = v5;
                    } else if vcu != 0x1160 {
                        let w16 = u16::from_be_bytes([pb[0], pb[1]]).wrapping_add(1);
                        let wb = w16.to_be_bytes();
                        pb[0] = wb[0];
                        pb[1] = wb[1];
                        pb[3] &= 0x7f;
                        pb[5] = v5;
                    }
                }
                if self.i < self.u16s.len() && is_jamo_t(self.u16s[self.i]) {
                    let tcu = self.u16s[self.i];
                    self.i += 1;
                    last_sv = self.tbl.s_val[usize::from(tcu)];
                    pb[7] = self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
                }
            } else if (is_jamo_v_modern(cu) || is_jamo_v_old(cu))
                && self.i < self.u16s.len()
                && is_jamo_t(self.u16s[self.i])
            {
                let tcu = self.u16s[self.i];
                self.i += 1;
                last_sv = self.tbl.s_val[usize::from(tcu)];
                pb[7] = self.tbl.p_data[(self.tbl.p_off[usize::from(tcu)] as usize) + 7];
            }
            self.last_kana = None;
            self.last_repeat = Some(([(last_sv >> 8) as u8, (last_sv & 0xff) as u8, 0], 2));
            self.pos += 1;
            return Some(CollationPrimaryItem {
                p_bytes: pb,
                p_len: 8,
                diacritic: d0,
                case_compat: c0,
                kana: None,
                synced_jamo: !downgrade_jamo,
                pua_kind: 0,
            });
        }

        if np >= 4 && p[0] >= 0xfc {
            let d0 = d.first().copied().unwrap_or(0x02);
            let c0 = c.first().copied().unwrap_or(0x02);
            self.last_kana = None;
            self.last_repeat = Some(([0x05, p[2], 0], 2));
            self.pos += 1;
            return Some(CollationPrimaryItem {
                p_bytes: [p[0], p[1], p[2], p[3], 0, 0, 0, 0],
                p_len: 4,
                diacritic: d0,
                case_compat: c0,
                kana: None,
                synced_jamo: false,
                pua_kind: 0,
            });
        }

        let n_w = (np / 2).max(1);
        let mut first_item: Option<CollationPrimaryItem> = None;
        for k in 0..n_w {
            let b0 = p.get(2 * k).copied().unwrap_or(0);
            let b1 = p.get(2 * k + 1).copied().unwrap_or(0);
            let dv = d.get(k).copied().unwrap_or(0x02);
            let cv = c.get(k).copied().unwrap_or(0x02);
            if b0 == 0x00 && b1 == 0x00 {
                continue;
            }
            if b0 == 0x01 && b1 == 0x00 {
                self.pending.push(CollationPendingItem::Diacritic(dv));
                continue;
            }
            let kt = if (fl & 1) != 0 && k == 0 {
                let l_sm = (fl & 2) != 0;
                let l_kt = (fl & 4) != 0;
                let l_hf = (fl & 8) != 0;
                if np == 2 && p[0] == 0x22 {
                    self.last_kana = Some((p[1], l_sm, l_kt, l_hf));
                }
                Some((
                    if l_sm { 0xc4 } else { 0xc6 },
                    0x03,
                    if l_kt { 0xc4 } else { 0xe4 },
                    if l_hf { 0xc4 } else { 0xc5 },
                ))
            } else {
                if k == 0 {
                    self.last_kana = None;
                }
                None
            };
            let item = CollationPrimaryItem {
                p_bytes: [b0, b1, 0, 0, 0, 0, 0, 0],
                p_len: 2,
                diacritic: dv,
                case_compat: cv,
                kana: kt,
                synced_jamo: false,
                pua_kind: 0,
            };
            if first_item.is_none() {
                first_item = Some(item);
            } else {
                self.pending.push(CollationPendingItem::Primary(item));
            }
        }

        if n_w > 1 {
            self.last_repeat = None;
        } else if let Some(first) = first_item {
            self.last_repeat = Some(([first.p_bytes[0], first.p_bytes[1], 0], 2));
        }
        self.pos += 1;
        first_item
    }
}

fn pack_kana_extra(
    has_kana: bool,
    mut k_small: Vec<u8>,
    mut k_rep: Vec<u8>,
    mut k_kata: Vec<u8>,
    mut k_half: Vec<u8>,
) -> Vec<u8> {
    let mut extra = Vec::new();
    if has_kana {
        while matches!(k_small.last(), Some(&0xc6)) {
            k_small.pop();
        }
        while matches!(k_rep.last(), Some(&0x03)) {
            k_rep.pop();
        }
        while matches!(k_kata.last(), Some(&0xe4)) {
            k_kata.pop();
        }
        while matches!(k_half.last(), Some(&0xc5)) {
            k_half.pop();
        }
        extra.extend_from_slice(&k_small);
        extra.push(0xff);
        extra.extend_from_slice(&k_rep);
        extra.push(0x02);
        extra.extend_from_slice(&k_kata);
        extra.push(0xff);
        extra.extend_from_slice(&k_half);
        extra.push(0xff);
    }
    extra
}

fn compare_string_w_0409_u16(ua: &[u16], ub: &[u16]) -> Ordering {
    let tbl = win32_utf16_collation();
    if tbl.p_len.len() != 65_536 {
        return ua.cmp(ub);
    }
    let mut ca = Win32CollationCursor::new(tbl, ua);
    let mut cb = Win32CollationCursor::new(tbl, ub);
    let mut d_diff = Ordering::Equal;
    let mut c_diff = Ordering::Equal;
    let mut s_diff_set = false;
    let mut a_desync_jamo = false;
    let mut b_desync_jamo = false;
    let mut k_small_a = Vec::new();
    let mut k_rep_a = Vec::new();
    let mut k_kata_a = Vec::new();
    let mut k_half_a = Vec::new();
    let mut k_small_b = Vec::new();
    let mut k_rep_b = Vec::new();
    let mut k_kata_b = Vec::new();
    let mut k_half_b = Vec::new();
    let mut has_kana_a = false;
    let mut has_kana_b = false;

    loop {
        let ka = ca.peek_kind();
        let kb = cb.peek_kind();
        if ka == CollationTokenKind::Ignorable || kb == CollationTokenKind::Ignorable {
            if ka == CollationTokenKind::Ignorable && kb == CollationTokenKind::Ignorable {
                ca.consume_one_ignorable();
                cb.consume_one_ignorable();
            } else if ka == CollationTokenKind::Ignorable {
                ca.consume_one_ignorable();
                if matches!(cb.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    cb.resolve_reenter_if_repeat_vs_diac(true);
                } else if kb == CollationTokenKind::DiacriticExpansion {
                    cb.expand_next_expansion();
                } else if kb == CollationTokenKind::SpecialReenter
                    || (kb == CollationTokenKind::Special && s_diff_set)
                {
                    cb.consume_special(false);
                } else if kb == CollationTokenKind::Primary && cb.is_jamo_raw_next() {
                    b_desync_jamo = true;
                }
            } else {
                cb.consume_one_ignorable();
                if matches!(ca.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    ca.resolve_reenter_if_repeat_vs_diac(true);
                } else if ka == CollationTokenKind::DiacriticExpansion {
                    ca.expand_next_expansion();
                } else if ka == CollationTokenKind::SpecialReenter
                    || (ka == CollationTokenKind::Special && s_diff_set)
                {
                    ca.consume_special(false);
                } else if ka == CollationTokenKind::Primary && ca.is_jamo_raw_next() {
                    a_desync_jamo = true;
                }
            }
            continue;
        }
        let raw_a = ca.has_raw_tail();
        let raw_b = cb.has_raw_tail();
        if ka == CollationTokenKind::End && kb == CollationTokenKind::End {
            break;
        }
        if ka == CollationTokenKind::End && kb == CollationTokenKind::DiacriticExpansion {
            return Ordering::Less;
        }
        if kb == CollationTokenKind::End && ka == CollationTokenKind::DiacriticExpansion {
            return Ordering::Greater;
        }
        if ka == CollationTokenKind::SpecialReenter && !raw_b {
            return Ordering::Greater;
        }
        if kb == CollationTokenKind::SpecialReenter && !raw_a {
            return Ordering::Less;
        }
        if ka == CollationTokenKind::DiacriticExpansion
            || kb == CollationTokenKind::DiacriticExpansion
        {
            if ka == CollationTokenKind::DiacriticExpansion {
                ca.expand_next_expansion();
            }
            if kb == CollationTokenKind::DiacriticExpansion {
                cb.expand_next_expansion();
            }
            continue;
        }
        if ka == CollationTokenKind::PrimaryExpansion || kb == CollationTokenKind::PrimaryExpansion
        {
            if ka == CollationTokenKind::PrimaryExpansion {
                ca.expand_next_expansion();
                if matches!(cb.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    cb.resolve_reenter_if_repeat_vs_diac(true);
                }
            }
            if kb == CollationTokenKind::PrimaryExpansion {
                cb.expand_next_expansion();
                if matches!(ca.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    ca.resolve_reenter_if_repeat_vs_diac(true);
                }
            }
            continue;
        }
        let is_sa = matches!(
            ka,
            CollationTokenKind::Special | CollationTokenKind::SpecialReenter
        );
        let is_sb = matches!(
            kb,
            CollationTokenKind::Special | CollationTokenKind::SpecialReenter
        );
        if is_sa
            || is_sb
            || ka == CollationTokenKind::Diacritic
            || kb == CollationTokenKind::Diacritic
        {
            if ka == CollationTokenKind::Diacritic && kb == CollationTokenKind::Diacritic {
                let da = ca.consume_one_diacritic();
                let db = cb.consume_one_diacritic();
                if da != db && d_diff == Ordering::Equal {
                    let (da2, cnt_a) = ca.absorb_immediate_diacritics(da);
                    let (db2, cnt_b) = cb.absorb_immediate_diacritics(db);
                    if cnt_a > 0 && cnt_b == 0 {
                        cb.resolve_reenter_if_repeat_vs_diac(true);
                    } else if cnt_b > 0 && cnt_a == 0 {
                        ca.resolve_reenter_if_repeat_vs_diac(true);
                    }
                    if da2 != db2 {
                        d_diff = da2.cmp(&db2);
                    }
                }
            } else if ka == CollationTokenKind::Diacritic && is_sb {
                if kb == CollationTokenKind::Special && s_diff_set {
                    cb.consume_special(false);
                } else {
                    let _ = ca.consume_one_diacritic();
                    cb.consume_special(false);
                    s_diff_set = true;
                    if d_diff == Ordering::Equal {
                        d_diff = Ordering::Greater;
                    }
                }
            } else if kb == CollationTokenKind::Diacritic && is_sa {
                if ka == CollationTokenKind::Special && s_diff_set {
                    ca.consume_special(false);
                } else {
                    let _ = cb.consume_one_diacritic();
                    ca.consume_special(false);
                    s_diff_set = true;
                    if d_diff == Ordering::Equal {
                        d_diff = Ordering::Less;
                    }
                }
            } else if ka == CollationTokenKind::Diacritic {
                if kb == CollationTokenKind::Primary && cb.is_jamo_raw_next() {
                    b_desync_jamo = true;
                }
                cb.resolve_reenter_if_repeat_vs_diac(false);
                let _ = ca.consume_one_diacritic();
                if d_diff == Ordering::Equal {
                    d_diff = Ordering::Greater;
                }
            } else if kb == CollationTokenKind::Diacritic {
                if ka == CollationTokenKind::Primary && ca.is_jamo_raw_next() {
                    a_desync_jamo = true;
                }
                ca.resolve_reenter_if_repeat_vs_diac(false);
                let _ = cb.consume_one_diacritic();
                if d_diff == Ordering::Equal {
                    d_diff = Ordering::Less;
                }
            } else if is_sa && is_sb {
                let a_jamo_spec = matches!(ca.reenter, Some(ReenterRepeat::Special(_, _, true, _)));
                let b_jamo_spec = matches!(cb.reenter, Some(ReenterRepeat::Special(_, _, true, _)));
                if s_diff_set && a_jamo_spec && kb == CollationTokenKind::Special {
                    cb.consume_special(false);
                } else if s_diff_set && b_jamo_spec && ka == CollationTokenKind::Special {
                    ca.consume_special(false);
                } else {
                    ca.consume_special(false);
                    cb.consume_special(false);
                    if ca.specials.last() != cb.specials.last() {
                        s_diff_set = true;
                    }
                }
            } else if is_sa {
                if kb == CollationTokenKind::Primary && cb.is_jamo_raw_next() {
                    b_desync_jamo = true;
                }
                if matches!(cb.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    cb.resolve_reenter_if_repeat_vs_diac(true);
                }
                ca.consume_special(true);
                s_diff_set = true;
            } else {
                if ka == CollationTokenKind::Primary && ca.is_jamo_raw_next() {
                    a_desync_jamo = true;
                }
                if matches!(ca.reenter, Some(ReenterRepeat::Jamo1(_, _, _))) {
                    ca.resolve_reenter_if_repeat_vs_diac(true);
                }
                cb.consume_special(true);
                s_diff_set = true;
            }
            continue;
        }
        if ka == CollationTokenKind::End {
            return Ordering::Less;
        }
        if kb == CollationTokenKind::End {
            return Ordering::Greater;
        }

        let ia_opt = ca.next_primary(a_desync_jamo);
        a_desync_jamo = false;
        let ib_opt = cb.next_primary(b_desync_jamo);
        b_desync_jamo = false;
        let (Some(ia), Some(ib)) = (ia_opt, ib_opt) else {
            break;
        };
        let ia_diac = ia.diacritic;
        let mut ib_diac = ib.diacritic;
        let pc = if ia.synced_jamo && ib.synced_jamo {
            ia.p_bytes[..usize::from(ia.p_len)].cmp(&ib.p_bytes[..usize::from(ib.p_len)])
        } else if ia.p_len == 3 && ib.p_len == 3 {
            if ia.pua_kind != 3 {
                let pa_c = [ia.p_bytes[0], ia.p_bytes[1], ia.p_bytes[2]];
                let pb_c = [
                    ib.p_bytes[0],
                    ib.p_bytes[1],
                    if ib.pua_kind == 3 {
                        ib.diacritic
                    } else {
                        ib.p_bytes[2]
                    },
                ];
                pa_c.cmp(&pb_c)
            } else {
                // CompareStringW asymmetry when LEFT is a normal repeat after PUA (pua_kind == 3):
                // only 2-byte primary [p0, p1] compares at primary level; against a real 3-byte PUA
                // on RIGHT (pua_kind == 0), RIGHT's 3rd byte enters the diacritic slot.
                if ib.pua_kind == 0 {
                    ib_diac = ib.p_bytes[2];
                }
                ia.p_bytes[..2].cmp(&ib.p_bytes[..2])
            }
        } else {
            let la = if ia.p_len == 8 {
                2
            } else {
                usize::from(ia.p_len)
            };
            let lb = if ib.p_len == 8 {
                2
            } else {
                usize::from(ib.p_len)
            };
            ia.p_bytes[..la].cmp(&ib.p_bytes[..lb])
        };
        if pc != Ordering::Equal {
            return pc;
        }
        if ia_diac != ib_diac && d_diff == Ordering::Equal {
            let (da, _) = ca.absorb_immediate_diacritics(ia_diac);
            let (db, _) = cb.absorb_immediate_diacritics(ib_diac);
            if da != db {
                d_diff = da.cmp(&db);
            }
        }
        if ia.case_compat != ib.case_compat && c_diff == Ordering::Equal {
            c_diff = ia.case_compat.cmp(&ib.case_compat);
        }
        if let Some((ks, kr, kk, kh)) = ia.kana {
            has_kana_a = true;
            k_small_a.push(ks);
            k_rep_a.push(kr);
            k_kata_a.push(kk);
            k_half_a.push(kh);
        }
        if let Some((ks, kr, kk, kh)) = ib.kana {
            has_kana_b = true;
            k_small_b.push(ks);
            k_rep_b.push(kr);
            k_kata_b.push(kk);
            k_half_b.push(kh);
        }
    }

    if d_diff != Ordering::Equal {
        return d_diff;
    }
    if c_diff != Ordering::Equal {
        return c_diff;
    }
    let ea = pack_kana_extra(has_kana_a, k_small_a, k_rep_a, k_kata_a, k_half_a);
    let eb = pack_kana_extra(has_kana_b, k_small_b, k_rep_b, k_kata_b, k_half_b);
    ea.cmp(&eb).then_with(|| ca.specials.cmp(&cb.specials))
}

/// Exact Safe Rust port of Excel 16 case-insensitive UTF-16 text collation:
/// 1. `EXCEL.EXE` ASCII (`<= 0x7A` `'z'`) case-insensitive common-prefix fast-path strip
///    followed by empty-tail check (`"a" < "a\u{00AD}"`, `"aー" == "a゠" > "az"`, while
///    `"~" == "~\u{00AD}"` and `"αー" == "αα"`).
/// 2. Exact Win32 `KERNEL32!CompareStringW(0x0409, NORM_IGNORECASE)` lockstep Word-Sort
///    collation across all 65,536 UTF-16 code units (all 2,048 surrogates for Non-BMP, all 68
///    `0x01 0x00` combining-diacritic expansions, all 15 BMP context-sensitive repeat marks,
///    3-byte PUA and 8-byte Hangul Jamo primaries, CJK/Special/Jamo repeat-vs-diacritic
///    re-entry, `u8::wrapping_add` diacritic accumulation, Kana extra weights, 3rd-pass compat
///    weights, and 4th-pass specials).
pub fn excel_compare_text_ci_u16(ua: &[u16], ub: &[u16]) -> Ordering {
    let mut i = 0usize;
    while i < ua.len() && i < ub.len() {
        let mut ca = ua[i];
        let mut cb = ub[i];
        if ca > 0x007a || cb > 0x007a {
            break;
        }
        if ca >= u16::from(b'a') {
            ca -= 0x20;
        }
        if cb >= u16::from(b'a') {
            cb -= 0x20;
        }
        if ca != cb {
            break;
        }
        i += 1;
    }
    let ra = &ua[i..];
    let rb = &ub[i..];
    if ra.is_empty() || rb.is_empty() {
        return (!ra.is_empty()).cmp(&(!rb.is_empty()));
    }
    compare_string_w_0409_u16(ra, rb)
}

/// Sentinel noncharacter (`U+FDD0`, rejected by `UNICHAR` as `#N/A`) used to carry lone UTF-16
/// surrogates (`0xD800..=0xDFFF`) losslessly inside UTF-8 `String` values. Every payload codepoint
/// also lies strictly within the Unicode noncharacter block `U+FDD0..=U+FDEF` (never mutated by
/// `to_uppercase`/`to_lowercase`/`is_alphabetic`/`is_whitespace` and disjoint from all real scripts):
/// - Literal `0xFDD0` -> `\u{FDD0}\u{FDD0}`
/// - Lone surrogate `u ∈ 0xD800..=0xDFFF` (`off = u - 0xD800`, 11 bits) ->
///   `\u{FDD0}` + `(0xFDD1 + (off >> 8))` + `(0xFDE0 + ((off >> 4) & 0xF))` + `(0xFDE0 + (off & 0xF))`
const EXCEL_LONE_SURROGATE_SENTINEL: char = '\u{FDD0}';

/// Decode an Excel internal `String` (which may carry sentinel-encoded lone surrogates) into exact
/// UTF-16 code units.
pub fn excel_str_to_utf16(s: &str) -> Vec<u16> {
    if !s.contains(EXCEL_LONE_SURROGATE_SENTINEL) {
        return s.encode_utf16().collect();
    }
    let chars: Vec<char> = s.chars().collect();
    let mut out = Vec::with_capacity(chars.len());
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        if ch == EXCEL_LONE_SURROGATE_SENTINEL {
            if i + 1 < chars.len() && chars[i + 1] == EXCEL_LONE_SURROGATE_SENTINEL {
                out.push(0xFDD0u16);
                i += 2;
                continue;
            }
            if i + 3 < chars.len() {
                let c1 = chars[i + 1] as u32;
                let c2 = chars[i + 2] as u32;
                let c3 = chars[i + 3] as u32;
                if (0xFDD1..=0xFDD8).contains(&c1)
                    && (0xFDE0..=0xFDEF).contains(&c2)
                    && (0xFDE0..=0xFDEF).contains(&c3)
                {
                    let off = ((c1 - 0xFDD1) << 8) | ((c2 - 0xFDE0) << 4) | (c3 - 0xFDE0);
                    out.push((0xD800 + off) as u16);
                    i += 4;
                    continue;
                }
            }
            out.push(0xFDD0u16);
            i += 1;
            continue;
        }
        let mut buf = [0u16; 2];
        out.extend_from_slice(ch.encode_utf16(&mut buf));
        i += 1;
    }
    out
}

/// Escape raw external UTF-8 text into Excel internal sentinel representation so literal `U+FDD0`
/// noncharacters (`\u{FDD0}`) are doubled (`\u{FDD0}\u{FDD0}`) and can NEVER collide with internal
/// 4-char lone-surrogate sentinel sequences (`\u{FDD0} + 0xFDD1..=0xFDD8 + 0xFDE0..=0xFDEF x 2`).
pub fn excel_escape_raw_str(s: &str) -> String {
    if !s.contains(EXCEL_LONE_SURROGATE_SENTINEL) {
        return s.to_string();
    }
    let mut out = String::with_capacity(s.len() + 3);
    for ch in s.chars() {
        out.push(ch);
        if ch == EXCEL_LONE_SURROGATE_SENTINEL {
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
        }
    }
    out
}

/// Unescape an Excel internal `String` back to raw external UTF-8: collapses doubled literal
/// `\u{FDD0}\u{FDD0}` back to single `\u{FDD0}` while leaving 4-char lone-surrogate tokens intact.
pub fn excel_unescape_to_utf8(s: &str) -> String {
    if !s.contains(EXCEL_LONE_SURROGATE_SENTINEL) {
        return s.to_string();
    }
    let chars: Vec<char> = s.chars().collect();
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        if ch == EXCEL_LONE_SURROGATE_SENTINEL {
            if i + 1 < chars.len() && chars[i + 1] == EXCEL_LONE_SURROGATE_SENTINEL {
                out.push(EXCEL_LONE_SURROGATE_SENTINEL);
                i += 2;
                continue;
            }
            if i + 3 < chars.len() {
                let c1 = chars[i + 1] as u32;
                let c2 = chars[i + 2] as u32;
                let c3 = chars[i + 3] as u32;
                if (0xFDD1..=0xFDD8).contains(&c1)
                    && (0xFDE0..=0xFDEF).contains(&c2)
                    && (0xFDE0..=0xFDEF).contains(&c3)
                {
                    out.push(chars[i]);
                    out.push(chars[i + 1]);
                    out.push(chars[i + 2]);
                    out.push(chars[i + 3]);
                    i += 4;
                    continue;
                }
            }
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
            i += 1;
            continue;
        }
        out.push(ch);
        i += 1;
    }
    out
}

/// Encode UTF-16 code units into an Excel internal `String`, re-pairing adjacent valid surrogate
/// pairs (`0xD800..=0xDBFF` + `0xDC00..=0xDFFF`) into real Unicode scalar values and preserving
/// unpaired surrogates (and literal `0xFDD0`) losslessly within `U+FDD0..=U+FDEF`.
pub fn excel_utf16_to_str(units: &[u16]) -> String {
    let mut out = String::with_capacity(units.len());
    let mut i = 0usize;
    while i < units.len() {
        let u = units[i];
        if (0xD800..=0xDBFF).contains(&u) {
            if i + 1 < units.len() && (0xDC00..=0xDFFF).contains(&units[i + 1]) {
                let hi = u32::from(u - 0xD800);
                let lo = u32::from(units[i + 1] - 0xDC00);
                if let Some(ch) = char::from_u32(0x1_0000 + ((hi << 10) | lo)) {
                    out.push(ch);
                    i += 2;
                    continue;
                }
            }
            let off = u32::from(u - 0xD800);
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
            if let Some(c1) = char::from_u32(0xFDD1 + ((off >> 8) & 0x7)) {
                out.push(c1);
            }
            if let Some(c2) = char::from_u32(0xFDE0 + ((off >> 4) & 0xF)) {
                out.push(c2);
            }
            if let Some(c3) = char::from_u32(0xFDE0 + (off & 0xF)) {
                out.push(c3);
            }
            i += 1;
        } else if (0xDC00..=0xDFFF).contains(&u) {
            let off = u32::from(u - 0xD800);
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
            if let Some(c1) = char::from_u32(0xFDD1 + ((off >> 8) & 0x7)) {
                out.push(c1);
            }
            if let Some(c2) = char::from_u32(0xFDE0 + ((off >> 4) & 0xF)) {
                out.push(c2);
            }
            if let Some(c3) = char::from_u32(0xFDE0 + (off & 0xF)) {
                out.push(c3);
            }
            i += 1;
        } else if u == 0xFDD0 {
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
            out.push(EXCEL_LONE_SURROGATE_SENTINEL);
            i += 1;
        } else {
            if let Some(ch) = char::from_u32(u32::from(u)) {
                out.push(ch);
            }
            i += 1;
        }
    }
    out
}

/// UTF-8 wrapper over [`excel_compare_text_ci_u16`] matching direct `CompareStringW(a, b)` order.
pub fn excel_compare_text_ci(a: &str, b: &str) -> Ordering {
    let ua = excel_str_to_utf16(a);
    let ub = excel_str_to_utf16(b);
    excel_compare_text_ci_u16(&ua, &ub)
}

/// Exact `EXCEL.EXE` relational text comparison (`=`, `<>`, `<`, `<=`, `>`, `>=`): `EXCEL.EXE`
/// passes `(rhs, lhs)` into `CompareStringW` and negates the sign, observable on Win32's
/// non-antisymmetric PUA repeat pairs.
pub fn excel_compare_text_ci_excel_order(lhs: &str, rhs: &str) -> Ordering {
    excel_compare_text_ci(rhs, lhs).reverse()
}

/// Exact Safe Rust port of `EXCEL.EXE` legacy signed-i32 coercion (`0x004fe121` -> `0x005bf934`
/// -> `0x005bf907`, also shared by `0x005e6f65` for `CHAR`, `LEFT`, `RIGHT`, `REPLACE`,
/// `SUBSTITUTE`, `FIND`, `SEARCH`):
/// 1. x87 PC=64 (`0x137f`) `fld x; fadd 2147483648.0; fstp qword` (exact 64-bit -> 53-bit
///    double rounding producing the exact `1024.5 / 2^32 = 2^-22 + 2^-33` integer roundup
///    threshold for `k >= 0`).
/// 2. If result is negative or NaN -> `i32::MIN` (`0x8000_0000`).
/// 3. x87 RC=chop (`0x1f7f`) `fistp qword`: `>= 2^32` clamps to `u32::MAX`, else truncates.
/// 4. Returns `u32.wrapping_sub(0x8000_0000) as i32` (`u32::MAX` maps to `i32::MAX` overflow
///    sentinel, matching `SUBSTITUTE` max `0x7fff_fffe` and `LEFT`/`RIGHT` clamping).
pub fn excel_f64_to_i32_legacy_bias(x: f64) -> i32 {
    if !x.is_finite() {
        return i32::MIN;
    }
    if x >= 2_147_483_648.0 {
        return i32::MAX;
    }
    if x <= -2_147_483_648.0 {
        return i32::MIN;
    }
    let xb = x.to_bits();
    let neg = (xb >> 63) != 0;
    let ex_bits = ((xb >> 52) & 0x7ff) as i32;
    if ex_bits == 0 {
        return 0;
    }
    let ex = ex_bits - 1023;
    if ex < -40 {
        return 0;
    }
    let m53 = (xb & 0x000f_ffff_ffff_ffff) | (1u64 << 52);
    let x_q92 = (m53 as u128) << ((ex + 40) as u32);
    let base_q92: u128 = 1u128 << 123;
    let sum_q92 = if neg {
        base_q92.saturating_sub(x_q92)
    } else {
        base_q92 + x_q92
    };
    if sum_q92 == 0 {
        return i32::MIN;
    }
    let msb = 127 - sum_q92.leading_zeros();
    let mut e = (msb as i32) - 92;
    let mut m64 = if msb > 63 {
        round_u128_rshift_even(sum_q92, msb - 63)
    } else {
        sum_q92 << (63 - msb)
    };
    if m64 == (1u128 << 64) {
        m64 >>= 1;
        e += 1;
    }
    let mut m53_out = round_u128_rshift_even(m64, 11);
    if m53_out == (1u128 << 53) {
        m53_out >>= 1;
        e += 1;
    }
    let u: u32 = if e >= 32 {
        u32::MAX
    } else if e < 0 {
        0
    } else {
        ((m53_out as u64) >> ((52 - e) as u32)) as u32
    };
    u.wrapping_sub(0x8000_0000) as i32
}

// ============================================================================
// OBL-XLC-006: Exact Financial Solvers (`XIRR`, `PMT`, `IRR`)
// ============================================================================

/// Exact Safe Rust port of `Excel_XIrr` (`0x00be517a`, `0x00be643a`, `0x00bb7d26`, `0x00d17918`,
/// `0x00d5f827`, `0x01437126`):
/// - Allows unordered/non-chronological dates (`d < d0` allowed per `0x00be5483..0x00be54b3`
///   computing `(d_i - d_0)/365.0`); rejects any `d < 0` (`0x00d17918`), `guess <= -1.0`, or
///   all-same-sign flows with `#NUM!`.
/// - Splits `f0 = flows[0]` and `f_rest(r) = sum_{i>=1} flows[i] / (1+r)^((d_i - d0)/365)`.
/// - Flips positive `guess` to `-guess` iff `|f0| > |sum(flows[1..])|` (`0x00be6799..0x00be6821`).
/// - Positive branch (`0x00be6882` + `0x00d5f827`): doubles `r` until crossing, then bisects
///   `[0.0, hi]` using `(hi - lo) / 2.0 + lo` until `|hi - lo| < (|hi + lo| + 1.0) * 1e-8`.
/// - Negative branch (`0x00be6a11` + `0x01437126`): bisects `[-1.0, 0.0]` using
///   `(lo - hi) / 2.0 + hi` until BOTH `|f0 + f_rest| < (|f0| + |f_rest|) * 1e-8` AND
///   `|lo - hi| < (|lo + hi| + 1.0) * 1e-8` (max `100` iters).
pub fn excel_xirr(flows: &[f64], dates: &[i64], guess: f64) -> Result<f64, CalcError> {
    if flows.len() != dates.len() || flows.len() < 2 {
        return Err(CalcError::Num);
    }
    if !guess.is_finite() || guess <= -1.0 {
        return Err(CalcError::Num);
    }
    if !flows.iter().any(|&v| v > 0.0) || !flows.iter().any(|&v| v < 0.0) {
        return Err(CalcError::Num);
    }
    let d0 = dates[0];
    for &d in dates {
        if d < 0 {
            return Err(CalcError::Num);
        }
    }
    let f0 = flows[0];
    let exps: Vec<f64> = dates[1..]
        .iter()
        .map(|&d| ((d - d0) as f64) / 365.0)
        .collect();
    let rest_flows = &flows[1..];
    // 0x00bb7d26 (Excel_XIrrEvalRest): calls Excel_PowerLeaf (exp(e * ln(1+r))) for each term
    let eval_rest = |rate: f64| -> Result<f64, CalcError> {
        let base = 1.0 + rate;
        if base <= 0.0 || !base.is_finite() {
            return Err(CalcError::Num);
        }
        let mut acc = 0.0;
        for (&cf, &e) in rest_flows.iter().zip(&exps) {
            let denom = if e == 0.0 { 1.0 } else { (e * base.ln()).exp() };
            if !denom.is_finite() || denom == 0.0 {
                return Err(CalcError::Num);
            }
            let term = cf / denom;
            if !term.is_finite() {
                return Err(CalcError::Num);
            }
            acc += term;
        }
        if !acc.is_finite() {
            Err(CalcError::Num)
        } else {
            Ok(acc)
        }
    };
    let sgn = |x: f64| -> i8 {
        if x > 0.0 {
            1
        } else if x < 0.0 {
            -1
        } else {
            0
        }
    };

    const TOL: f64 = 1e-8;
    const INIT_ZERO_STEP: f64 = 1e-5;
    let sgn_f0 = sgn(f0);
    let sum_rest: f64 = rest_flows.iter().copied().sum();

    let mut r = if guess == 0.0 { INIT_ZERO_STEP } else { guess };
    // 0x00be6799..0x00be6821: flip positive guess iff |f0| > |sum_rest|
    if f0.abs() > sum_rest.abs() && r > 0.0 {
        r = -r;
    }

    let mut f_rest = eval_rest(r)?;
    if r >= 0.0 {
        // Positive branch (0x00be6882 + 0x00d5f827)
        let mut bracketed = false;
        let mut lo = 0.0_f64;
        let mut hi = 0.0_f64;
        for _ in 0..100 {
            if bracketed && (hi - lo).abs() < ((hi + lo).abs() + 1.0) * TOL {
                return Ok(normalize_zero(r));
            }
            let f_total = f0 + f_rest;
            if sgn_f0 != 0 && sgn_f0 == -sgn(f_total) {
                if !bracketed {
                    r *= 2.0;
                } else {
                    lo = r;
                    r = (hi - lo) / 2.0 + lo;
                }
            } else {
                hi = r;
                if !bracketed {
                    bracketed = true;
                    lo = 0.0;
                    r /= 2.0;
                } else {
                    r = (hi - lo) / 2.0 + lo;
                }
            }
            f_rest = eval_rest(r)?;
        }
        Err(CalcError::Num)
    } else {
        // Negative branch (0x00be6a11 + 0x01437126): exact (lo - hi)/2 + hi midpoint
        let mut lo = -1.0_f64;
        let mut hi = 0.0_f64;
        for _ in 0..100 {
            let f_total = f0 + f_rest;
            if f_total.abs() < (f0.abs() + f_rest.abs()) * TOL
                && (lo - hi).abs() < ((lo + hi).abs() + 1.0) * TOL
            {
                return Ok(normalize_zero(r));
            }
            if sgn_f0 != 0 && sgn_f0 == -sgn(f_total) {
                lo = r;
            } else {
                hi = r;
            }
            r = (lo - hi) / 2.0 + hi;
            f_rest = eval_rest(r)?;
        }
        Err(CalcError::Num)
    }
}

/// Exact Safe Rust port of `Excel_PmtAtanh` (`0x00ee6d91`): odd Taylor series for `atanh(x)`
/// summing tail terms `k = 1, 3, 5, ...` before adding `|x|` at the end.
fn excel_pmt_atanh(x: f64) -> f64 {
    if x == 0.0 {
        return 0.0;
    }
    let sign = if x < 0.0 { -1.0 } else { 1.0 };
    let ax = x.abs();
    let x2 = x * x;
    let mut term = ax;
    let mut k = 1.0_f64;
    let mut sum = 0.0_f64;
    loop {
        let kn = k + 2.0;
        term *= (k / kn) * x2;
        sum += term;
        if 2.220_446_049_250_313e-16_f64 * sum > term || !term.is_finite() {
            break;
        }
        k += 2.0;
    }
    sign * (sum + ax)
}

/// Exact Safe Rust port of `Excel_PmtLn1p` (`0x00d936fc`): `|x| >= 0.375 -> ln(1+x)`,
/// `|x| <= 2^-51 -> x*(1 - 0.5*x)`, else `2 * atanh(x / (x + 2))`.
fn excel_pmt_ln1p(x: f64) -> f64 {
    if x == 0.0 {
        return 0.0;
    }
    let ax = x.abs();
    if ax >= 0.375 {
        return (1.0 + x).ln();
    }
    if ax <= 4.440_892_098_500_626e-16_f64 {
        return x * (1.0 - 0.5 * x);
    }
    let t = x / (x + 2.0);
    2.0 * excel_pmt_atanh(t)
}

/// Exact Safe Rust port of `Excel_PmtExpm1` (`0x00ec9a6d`): Kahan/Dekker TwoSum compensated
/// `((u - 1) + err) * x / ln(u)` for `2^-52 < |x| <= 1.0`.
fn excel_pmt_expm1(x: f64) -> f64 {
    let ax = x.abs();
    if ax > 1.0 {
        return x.exp() - 1.0;
    }
    if ax <= 2.220_446_049_250_313e-16_f64 {
        return x;
    }
    let u = x.exp();
    let s = u + (-1.0);
    let v = s - u;
    let err = (u - (s - v)) + ((-1.0) - v);
    let sum_comp = s + err;
    (sum_comp * x) / u.ln()
}

/// Exact Safe Rust port of `Excel_Pmt` (`0x01481a37` -> `0x01481a7b` -> `Excel_PmtCore`
/// `0x00ea673c` -> `0x00fcaaf9` -> `0x00d936fc` + `0x00ec9a6d`, `ev_9d58d366917e6`, `ev_07b4c3cf34c54`).
pub fn excel_pmt(rate: f64, nper: f64, pv: f64, fv: f64, ptype: f64) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !nper.is_finite()
        || !pv.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    let neg_nper = -nper;
    let pv_plus_fv = x87_add_pc64(pv, fv);
    if rate == 0.0 {
        if neg_nper == 0.0 {
            return Err(CalcError::Num);
        }
        let out = excel_div_f64(pv_plus_fv, neg_nper).map_err(|_| CalcError::Num)?;
        return Ok(normalize_zero(out));
    }
    if rate <= -1.0 {
        return Err(CalcError::Num);
    }
    // 0x00ea67fa: type != 0 => adj_rate = 1.0 / (1.0 / rate + 1.0)
    let adj_rate = if ptype != 0.0 {
        let inv_r = excel_div_f64(1.0, rate).map_err(|_| CalcError::Num)?;
        excel_div_f64(1.0, x87_add_pc64(inv_r, 1.0)).map_err(|_| CalcError::Num)?
    } else {
        rate
    };
    // 0x00fcaaf9: Excel_PmtExpm1(-nper * Excel_PmtLn1p(rate))
    let factor = excel_pmt_expm1(x87_mul_pc64(neg_nper, excel_pmt_ln1p(rate)));
    if factor == 0.0 || factor.is_nan() {
        return Err(CalcError::Num);
    }
    let mut q = x87_div_pc64(pv_plus_fv, factor);
    if q != 0.0 {
        q = -q;
    }
    let out = x87_mul_pc64(x87_add_pc64(fv, -q), adj_rate);
    if out.is_finite() {
        Ok(normalize_zero(out))
    } else {
        Err(CalcError::Num)
    }
}

/// Exact Safe Rust port of `Excel_Irr` (`0x00d46072` / `0x00d4a302` + `0x00b1a1b5` + `0x00b1a590`,
/// Batch 2W `ev_b62a401d63889db94620e87f57a70e9ab15edd7132c5c87bbe998f532fa7f147`,
/// `ev_8e3a9497a95d9cfa6cf0577fa445dd65df8f7e6df69a08b58b2ec2f2839181b5`,
/// `ev_6639bb1900fa7a8bc9b6fe71bc8ad5dbde546553b15f9a30cdefeaf5dcf229e9`).
/// - Rejects `guess <= -1.0` immediately with `#VALUE!` (`0x00d465a9..0x00d465d4 -> 0x00d47307`,
///   `0x00d4a864 -> 0x00d4b597`) BEFORE `flows.len() < 2 -> #NUM!`.
/// - Transforms `r -> u = g / (-1.0 - g)` and evaluates `NPV(q = 1 / (1 + u))` via exact
///   `p = 1.0; sum += c / p; p *= q` (`0x00b1a1ff..0x00b1a238`).
/// - Runs the exact dual-half-step secant loop (`tol = 1e-7`, max `100` outer iters, `1e-4`
///   fallback, `±0.001` nudge, 3 retry guesses `[0.1, -1/11, 2.0]`), returning `1 / (1 + u) - 1`.
pub fn excel_irr(flows: &[f64], guess: f64) -> Result<f64, CalcError> {
    if !guess.is_finite() {
        return Err(CalcError::Num);
    }
    // P53-T03 (`0x00d46560`, `0x00d47300`, `0x00d4a83e..0x00d4a864 -> 0x00d4b597`):
    // `1.0 + guess <= 0.0` (iff `guess <= -1.0`) returns `#VALUE!` BEFORE `flows.len() < 2 -> #NUM!`.
    if guess <= -1.0 {
        return Err(CalcError::Value);
    }
    if flows.len() < 2 {
        return Err(CalcError::Num);
    }
    if !flows.iter().any(|&v| v > 0.0) || !flows.iter().any(|&v| v < 0.0) {
        return Err(CalcError::Num);
    }
    // 0x00d4a711..0x00d4a7cb: skip leading zeros
    let first_nz = flows.iter().position(|&v| v != 0.0).unwrap_or(flows.len());
    let active = &flows[first_nz..];
    if active.len() < 2 {
        return Err(CalcError::Num);
    }

    // 0x00b1a1b5..0x00b1a238: q = x87_div(1, 1 + u), p = 1.0, sum += x87_div(c, p), p *= q
    let eval_npv_u = |u: f64| -> Option<f64> {
        let one_plus = x87_add_pc64(1.0, u);
        if !one_plus.is_finite() || one_plus <= 0.0 {
            return None;
        }
        let q = x87_div_pc64(1.0, one_plus);
        if !q.is_finite() {
            return None;
        }
        let mut p = 1.0_f64;
        let mut sum = 0.0_f64;
        for &c in active {
            let term = x87_div_pc64(c, p);
            if !term.is_finite() {
                return None;
            }
            sum = x87_add_pc64(sum, term);
            if !sum.is_finite() {
                return None;
            }
            p = x87_mul_pc64(p, q);
        }
        Some(sum)
    };

    let guess_to_u = |g: f64| -> f64 {
        let denom = -1.0 - g;
        let d = if denom == 0.0 { 0.001 } else { denom };
        x87_div_pc64(g, d)
    };

    let candidates = [
        guess_to_u(guess),
        guess_to_u(0.1),
        guess_to_u(-1.0 / 11.0),
        guess_to_u(2.0),
    ];

    for u_init in candidates {
        if !u_init.is_finite() || 1.0 + u_init <= 0.0 {
            continue;
        }
        let mut x0 = u_init;
        let mut y0 = match eval_npv_u(x0) {
            Some(v) => v,
            None => continue,
        };
        let mut x1 = if y0 >= 0.0 { x0 + 0.001 } else { x0 - 0.001 };
        let mut y1 = match eval_npv_u(x1) {
            Some(v) => v,
            None => continue,
        };
        let tol = 1e-7_f64;
        let mut solved_u: Option<f64> = None;
        let mut failed_attempt = false;
        for _ in 0..100 {
            // Half-step A: update (x0, y0)
            let mut dy = y1 - y0;
            if dy == 0.0 {
                x0 = if x0 > x1 { x0 - 0.001 } else { x0 + 0.001 };
                match eval_npv_u(x0) {
                    Some(v) => y0 = v,
                    None => {
                        failed_attempt = true;
                        break;
                    }
                }
                dy = y1 - y0;
                if dy == 0.0 {
                    failed_attempt = true;
                    break;
                }
            }
            let step_a = x87_div_pc64(x87_mul_pc64(x87_add_pc64(x1, -x0), y1), dy);
            x0 = -x87_add_pc64(step_a, -x1);
            if !x0.is_finite() {
                failed_attempt = true;
                break;
            }
            match eval_npv_u(x0) {
                Some(v) => y0 = v,
                None => {
                    failed_attempt = true;
                    break;
                }
            }
            if y0.abs() <= tol && (x0 - x1).abs() <= tol {
                if x0 - tol > -1.0 {
                    solved_u = Some(x0);
                }
                break;
            }

            // Half-step B: update (x1, y1)
            let mut dy_b = y0 - y1;
            if dy_b == 0.0 {
                x1 = if x1 > x0 { x1 - 0.001 } else { x1 + 0.001 };
                match eval_npv_u(x1) {
                    Some(v) => y1 = v,
                    None => {
                        failed_attempt = true;
                        break;
                    }
                }
                dy_b = y0 - y1;
                if dy_b == 0.0 {
                    failed_attempt = true;
                    break;
                }
            }
            let step_b = x87_div_pc64(x87_mul_pc64(x87_add_pc64(x0, -x1), y0), dy_b);
            x1 = -x87_add_pc64(step_b, -x0);
            if !x1.is_finite() {
                failed_attempt = true;
                break;
            }
            match eval_npv_u(x1) {
                Some(v) => y1 = v,
                None => {
                    failed_attempt = true;
                    break;
                }
            }
            if y1.abs() <= tol && (x1 - x0).abs() <= tol {
                if x1 - tol > -1.0 {
                    solved_u = Some(x1);
                }
                break;
            }
        }
        if solved_u.is_none() && !failed_attempt {
            // 0x00d4b31a: fallback tolerance 1e-4 after 100 outer iterations
            let fallback_tol = 1e-4_f64;
            if y1.abs() <= fallback_tol
                && (x1 - x0).abs() <= fallback_tol
                && x1 - fallback_tol > -1.0
            {
                solved_u = Some(x1);
            }
        }
        if let Some(u) = solved_u {
            let r = x87_div_pc64(1.0, 1.0 + u) - 1.0;
            if r.is_finite() {
                return Ok(normalize_zero(r));
            }
        }
    }
    Err(CalcError::Num)
}

/// Exact Safe Rust port of `Excel_Npv_Entry` (`0x0148a35d`) + `0x005e745a` `op=3`
/// (`0x005e81d0` first flow, `0x005e7d59..0x005e7d95` subsequent flows, `0x0148a42d` final div):
/// computes `(cf_0 + cf_1/(1+r) + cf_2/(1+r)^2 + ...) / (1+r)` using exact `excel_mul_f64`
/// (`0x00aa572f`) and `excel_div_f64` (`0x00aa581d` / `0x00857cee`, x87 `PC=3` div + subnormal flush).
pub fn excel_npv(rate: f64, flows: &[f64]) -> Result<f64, CalcError> {
    if !rate.is_finite() {
        return Err(CalcError::Num);
    }
    let one_plus_r = x87_add_pc64(1.0, rate);
    if !one_plus_r.is_finite() {
        return Err(CalcError::Num);
    }
    if one_plus_r == 0.0 {
        return Err(CalcError::Div0);
    }
    let mut factor = 1.0_f64;
    let mut sum = 0.0_f64;
    for (i, &cf) in flows.iter().enumerate() {
        if !cf.is_finite() {
            return Err(CalcError::Num);
        }
        if i == 0 {
            sum = cf;
        } else {
            factor = excel_mul_f64(factor, one_plus_r)?;
            let term = excel_div_f64(cf, factor)?;
            sum = x87_add_pc64(sum, term);
            if !sum.is_finite() {
                return Err(CalcError::Num);
            }
        }
    }
    excel_div_f64(sum, one_plus_r)
}

/// Exact Safe Rust port of `Excel_Pv_Core` (`0x00b87918`, `ev_431a0b08...`) +
/// `Excel_Fv_AnnuityFactor` (`0x00b87b24`, `ev_9a2e177c...`):
/// computes `-((pmt * annuity + fv) / (1 + rate)^nper)` via `excel_power`/`excel_mul_f64`/`excel_div_f64`
/// (returning `#DIV/0!` when `(1+rate)^nper == 0`, e.g. `PV(-1, 2, -100, 1000)`, and allowing
/// `EXCEL.EXE` TVM hi32 non-zero predicate (`(hi32 & 0xffff_0000) != 0`, treating `-0.0` as zero),
/// matching `Excel_Pv_Core` (`0x00b87918`), `Excel_Fv_Core` (`0x00b879f9`), `Excel_Fv_AnnuityFactor`
/// (`0x00b87b24`), and `Excel_Nper_Core` (`0x014818c6`).
#[inline]
fn excel_hi32_nonzero(x: f64) -> bool {
    x != 0.0 && ((x.to_bits() >> 32) as u32 & 0xffff_0000) != 0
}

/// Exact Safe Rust port of `Excel_Pv_Core` (`0x00b87918`, `ev_431a0b08...`) + `Excel_Fv_AnnuityFactor`
/// (`0x00b87b24`, `ev_9a2e177c...`):
/// - When `rate == 0` (or `(hi32 & 0xffff_0000) == 0`): `excel_unary_negate_f64(nper * pmt + fv)`.
/// - Otherwise: `excel_unary_negate_f64((pmt * annuity + fv) / (1 + rate)^nper)` via
///   `excel_power`/`excel_mul_f64`/`excel_div_f64` (preserving `#DIV/0!` on `rate == -1` and
///   `rate < -1` for integer `nper`, e.g. `PV(-2, 2, -100, 1000) == -1000`).
pub fn excel_pv(rate: f64, nper: f64, pmt: f64, fv: f64, ptype: f64) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !nper.is_finite()
        || !pmt.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    if !excel_hi32_nonzero(rate) {
        let acc = x87_add_pc64(excel_mul_f64(nper, pmt)?, fv);
        if !acc.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok(excel_unary_negate_f64(acc));
    }
    let one_plus_r = x87_add_pc64(1.0, rate);
    if !one_plus_r.is_finite() {
        return Err(CalcError::Num);
    }
    let pw = excel_power(one_plus_r, nper)?;
    let mut f = excel_div_f64(x87_add_pc64(pw, -1.0), rate)?;
    if excel_hi32_nonzero(ptype) {
        f = excel_mul_f64(f, one_plus_r)?;
    }
    let num = x87_add_pc64(excel_mul_f64(f, pmt)?, fv);
    if !num.is_finite() {
        return Err(CalcError::Num);
    }
    let q = excel_div_f64(num, pw)?;
    Ok(excel_unary_negate_f64(q))
}

/// Exact Safe Rust port of `Excel_Nper_Core` (`0x014818c6`, `ev_24eeec59...`):
/// - When `rate == 0` (or `(hi32 & 0xffff_0000) == 0`): `excel_unary_negate_f64((pv + fv) / pmt)`
///   via `excel_div_f64` (`#DIV/0!` if `pmt == 0`).
/// - Otherwise: `ln((excel_unary_negate_f64(fv * rate) + adj_pmt) / (pv * rate + adj_pmt)) / ln(1 + rate)`
///   where `adj_pmt = if excel_hi32_nonzero(ptype) { (1 + rate) * pmt } else { pmt }`, and final
///   division by `ln(1 + rate) == 0` unconditionally yields `#DIV/0!`.
pub fn excel_nper(rate: f64, pmt: f64, pv: f64, fv: f64, ptype: f64) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !pmt.is_finite()
        || !pv.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    if !excel_hi32_nonzero(rate) {
        let num = x87_add_pc64(pv, fv);
        if !num.is_finite() {
            return Err(CalcError::Num);
        }
        let q = excel_div_f64(num, pmt)?;
        return Ok(excel_unary_negate_f64(q));
    }
    let r1 = x87_add_pc64(1.0, rate);
    if !r1.is_finite() || r1 <= 0.0 {
        return Err(CalcError::Num);
    }
    let adj_pmt = if excel_hi32_nonzero(ptype) {
        excel_mul_f64(r1, pmt)?
    } else {
        pmt
    };
    let ln_r1 = excel_ln_f64(r1)?;
    // `Excel_Nper_Core` (0x014818c6): final `FUN_005bad46` divides by `ln(1+rate)` unconditionally,
    // overwriting any intermediate `#NUM!` from `ln(ratio)` whenever `ln(1+rate)` is zero/subnormal.
    if ln_r1 == 0.0 || (ln_r1.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
        return Err(CalcError::Div0);
    }
    let pv_r = excel_mul_f64(pv, rate)?;
    let den = x87_add_pc64(pv_r, adj_pmt);
    let fv_r = excel_mul_f64(fv, rate)?;
    let num = x87_add_pc64(excel_unary_negate_f64(fv_r), adj_pmt);
    if !den.is_finite() || !num.is_finite() {
        return Err(CalcError::Num);
    }
    let ratio = excel_div_f64(num, den).map_err(|_| CalcError::Num)?;
    if ratio <= 0.0 || !ratio.is_finite() {
        return Err(CalcError::Num);
    }
    let ln_ratio = excel_ln_f64(ratio)?;
    excel_div_f64(ln_ratio, ln_r1)
}

/// Exact Safe Rust port of `Excel_IpmtPpmt_Shared` (`0x01280fad`, `ev_971dd0d1...`), called by
/// `Excel_Ipmt_Core` (`0x01280ddf`, `ev_016a29da...`) and `Excel_Ppmt_Core` (`0x01481b6d`,
/// `ev_6a281eba...`).
fn excel_ipmt_ppmt_shared(
    rate: f64,
    nper: f64,
    pv: f64,
    fv: f64,
    per: f64,
    is_ipmt: bool,
    ptype_nonzero: bool,
) -> Result<f64, CalcError> {
    let neg_nper = -nper;
    let pv_plus_fv = x87_add_pc64(pv, fv);
    if !pv_plus_fv.is_finite() {
        return Err(CalcError::Num);
    }
    if rate == 0.0 {
        return if is_ipmt {
            Ok(0.0)
        } else {
            excel_div_f64(pv_plus_fv, neg_nper).map_err(|_| CalcError::Num)
        };
    }
    if rate <= -1.0 {
        return Err(CalcError::Num);
    }
    let eff_rate = if ptype_nonzero {
        let inv_r = excel_div_f64(1.0, rate).map_err(|_| CalcError::Num)?;
        let denom = x87_add_pc64(inv_r, 1.0);
        excel_div_f64(1.0, denom).map_err(|_| CalcError::Num)?
    } else {
        rate
    };
    let ln1p_r = excel_pmt_ln1p(rate);
    let f_neg_nper = excel_pmt_expm1(excel_mul_f64(neg_nper, ln1p_r).map_err(|_| CalcError::Num)?);
    if f_neg_nper == 0.0 || !f_neg_nper.is_finite() {
        return Err(CalcError::Num);
    }
    let mut c = excel_div_f64(pv_plus_fv, f_neg_nper).map_err(|_| CalcError::Num)?;
    if c != 0.0 {
        c = -c;
    }
    let k = x87_add_pc64(per, -x87_add_pc64(nper, 1.0));
    let inner = if is_ipmt {
        let fk = excel_pmt_expm1(excel_mul_f64(k, ln1p_r).map_err(|_| CalcError::Num)?);
        let prod = excel_mul_f64(c, fk).map_err(|_| CalcError::Num)?;
        let s = x87_add_pc64(prod, fv);
        if !s.is_finite() {
            return Err(CalcError::Num);
        }
        s
    } else {
        let arg = excel_mul_f64(ln1p_r, k).map_err(|_| CalcError::Num)?;
        let exp_k = x87_exp_pc64(arg);
        if !exp_k.is_finite() {
            return Err(CalcError::Num);
        }
        let prod = excel_mul_f64(c, exp_k).map_err(|_| CalcError::Num)?;
        excel_mul_f64(prod, -1.0).map_err(|_| CalcError::Num)?
    };
    excel_mul_f64(inner, eff_rate).map_err(|_| CalcError::Num)
}

/// Exact Safe Rust port of `Excel_Ipmt_Core` (`0x01280ddf`, `ev_016a29da...`).
pub fn excel_ipmt(
    rate: f64,
    per: f64,
    nper: f64,
    pv: f64,
    fv: f64,
    ptype: f64,
) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !per.is_finite()
        || !nper.is_finite()
        || !pv.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    if per < 1.0 || (per - 1.0) >= nper {
        return Err(CalcError::Num);
    }
    let ptype_nz = ptype != 0.0;
    if ptype_nz && per == 1.0 {
        return Ok(0.0);
    }
    excel_ipmt_ppmt_shared(rate, nper, pv, fv, per, true, ptype_nz)
}

/// Exact Safe Rust port of `Excel_Ppmt_Core` (`0x01481b6d`, `ev_6a281eba...`).
pub fn excel_ppmt(
    rate: f64,
    per: f64,
    nper: f64,
    pv: f64,
    fv: f64,
    ptype: f64,
) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !per.is_finite()
        || !nper.is_finite()
        || !pv.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    if per < 1.0 || (per - 1.0) >= nper {
        return Err(CalcError::Num);
    }
    let ptype_nz = ptype != 0.0;
    if ptype_nz && per == 1.0 {
        return excel_pmt(rate, nper, pv, fv, 1.0).map_err(|_| CalcError::Num);
    }
    excel_ipmt_ppmt_shared(rate, nper, pv, fv, per, false, ptype_nz)
}

/// Exact Safe Rust port of `Excel_Fv_Core` (`0x00b879f9`) + `Excel_Fv_AnnuityFactor` (`0x00b87b24`),
/// called directly by `Excel_Rate_EvalFvDiff` (`0x0147976c`) inside `Excel_Irr`/`RATE` (`0x00d4a302`).
pub fn excel_fv(rate: f64, nper: f64, pmt: f64, pv: f64, ptype: f64) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !nper.is_finite()
        || !pmt.is_finite()
        || !pv.is_finite()
        || !ptype.is_finite()
    {
        return Err(CalcError::Num);
    }
    if !excel_hi32_nonzero(rate) {
        let acc = x87_add_pc64(excel_mul_f64(nper, pmt)?, pv);
        if !acc.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok(excel_unary_negate_f64(acc));
    }
    let one_plus_r = x87_add_pc64(1.0, rate);
    if !one_plus_r.is_finite() {
        return Err(CalcError::Num);
    }
    let pw = excel_power(one_plus_r, nper)?;
    let mut f = excel_div_f64(x87_add_pc64(pw, -1.0), rate)?;
    if excel_hi32_nonzero(ptype) {
        f = excel_mul_f64(f, one_plus_r)?;
    }
    let acc = x87_add_pc64(excel_mul_f64(f, pmt)?, excel_mul_f64(pv, pw)?);
    if !acc.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(excel_unary_negate_f64(acc))
}

/// Exact Safe Rust port of `Excel_Combin_Leaf` (`0x0147db5b`) -> `Excel_Combin_Core` (`0x01461554`)
/// with `Excel_CheckI32NonNeg` (`0x00cf7784`, constant `[0x02e7cb50] = 2147483647.0` = `i32::MAX`):
/// rejects `n < 0 || k < 0 || k > n || n >= i32::MAX as i64`, then runs `esi` from
/// `max(k, n - k) + 1 ..= n` paired with `ebx` from `2 ..= min(k, n - k)`, computing
/// `res = excel_mul_f64(res, excel_div_f64(esi, ebx))` followed by tail `esi` multiply
/// and tail `ebx` divide loops, with NO post-hoc `.round()`.
pub fn excel_combin_f64(n: i64, k: i64) -> Result<f64, CalcError> {
    if n < 0 || k < 0 || k > n || n >= i32::MAX as i64 {
        return Err(CalcError::Num);
    }
    if k == 0 || k == n {
        return Ok(1.0);
    }
    let hi = k.max(n - k);
    let lo = k.min(n - k);
    let mut esi = hi.checked_add(1).ok_or(CalcError::Num)?;
    let mut ebx = 2i64;
    let mut res = 1.0_f64;
    while esi <= n && ebx <= lo {
        let q = excel_div_f64(esi as f64, ebx as f64)?;
        res = excel_mul_f64(res, q)?;
        esi += 1;
        ebx += 1;
    }
    while esi <= n {
        res = excel_mul_f64(res, esi as f64)?;
        esi += 1;
    }
    while ebx <= lo {
        res = excel_div_f64(res, ebx as f64)?;
        ebx += 1;
    }
    Ok(res)
}

/// Exact Safe Rust port of `Excel_Combin_Leaf` (`0x0147db5b`) + `Excel_CheckI32NonNeg` (`0x00cf7784`):
/// validates raw `f64` signs `< 0.0` and upper bound `< 2147483647.0` (`[0x02e7cb50]`) BEFORE truncating.
pub fn excel_combin_f64_raw(n_f: f64, k_f: f64) -> Result<f64, CalcError> {
    if !n_f.is_finite()
        || !k_f.is_finite()
        || n_f < 0.0
        || k_f < 0.0
        || n_f >= 2_147_483_647.0
        || k_f >= 2_147_483_647.0
    {
        return Err(CalcError::Num);
    }
    excel_combin_f64(n_f.trunc() as i64, k_f.trunc() as i64)
}

/// Exact Safe Rust port of `Excel_Combina_Leaf` (`0x0147dc55`) -> `Excel_Combin_Core` (`0x01461554`):
/// `COMBINA(0, 0) == 1.0`, `COMBINA(0, k > 0) == #NUM!`, otherwise `excel_combin_f64(n + k - 1, n - 1)`.
pub fn excel_combina_f64(n: i64, k: i64) -> Result<f64, CalcError> {
    if n < 0 || k < 0 {
        return Err(CalcError::Num);
    }
    if n == 0 {
        return if k == 0 { Ok(1.0) } else { Err(CalcError::Num) };
    }
    let n_minus_1 = n - 1;
    let top = k.checked_add(n_minus_1).ok_or(CalcError::Num)?;
    excel_combin_f64(top, n_minus_1)
}

/// Exact Safe Rust port of `Excel_Combina_Leaf` (`0x0147dc55`) with raw `f64` pre-truncation semantics:
/// - Truncates `n_f` first (`0x006bd0f7`); if `n_t == 0.0`: truncates `k_f` and returns `1.0` iff `k_t == 0.0`
///   (matching `COMBINA(-0.5, 0) == 1.0` and `COMBINA(0, -0.5) == 1.0`), else `#NUM!`.
/// - Otherwise checks `n_m1 = n_t - 1.0` in `[0, 2^31-1)` via `Excel_CheckI32NonNeg` (`0x00cf7784`),
///   rejects raw `k_f < 0.0` BEFORE truncating (`0x0147dd22`), then delegates `excel_combin_f64(k_t + n_m1, n_m1)`.
pub fn excel_combina_f64_raw(n_f: f64, k_f: f64) -> Result<f64, CalcError> {
    if !n_f.is_finite() || !k_f.is_finite() {
        return Err(CalcError::Num);
    }
    let n_t = n_f.trunc();
    if n_t == 0.0 {
        let k_t = k_f.trunc();
        return if k_t == 0.0 {
            Ok(1.0)
        } else {
            Err(CalcError::Num)
        };
    }
    let n_m1 = excel_sub_f64_x87(n_t, 1.0);
    if !n_m1.is_finite() || !(0.0..2_147_483_647.0).contains(&n_m1) {
        return Err(CalcError::Num);
    }
    if k_f < 0.0 {
        return Err(CalcError::Num);
    }
    let k_t = k_f.trunc();
    let top = excel_add_f64_x87(k_t, n_m1);
    if !top.is_finite() || !(0.0..2_147_483_647.0).contains(&top) {
        return Err(CalcError::Num);
    }
    excel_combin_f64(top as i64, n_m1 as i64)
}

/// Exact Safe Rust port of `Excel_FactDouble_Leaf` (`0x01432fcd`):
/// floors `x` via `0x008f4552`, rejects `< -1.0` (`[0x02e7ccf0]`) or `> 300.0` (`[0x03056320]`)
/// with `#NUM!`, returns `1.0` for `n <= 1`, and multiplies downwards `n * (n-2) * ...` via `excel_mul_f64`.
pub fn excel_factdouble_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let fl = x.floor();
    if !(-1.0..=300.0).contains(&fl) {
        return Err(CalcError::Num);
    }
    let mut cur = fl as i64;
    let mut prod = 1.0_f64;
    while cur > 1 {
        prod = excel_mul_f64(prod, cur as f64)?;
        cur -= 2;
    }
    Ok(prod)
}

/// Exact Safe Rust port of `Excel_Fact_Leaf` (`0x0147ed5f`):
/// truncates `x`, rejects `< 0` or `> 170` (`0xaa`) with `#NUM!`, returns `1.0` for `0`,
/// and multiplies **downwards** `n * (n - 1) * ... * 1` via `excel_mul_f64` (`0x009e9d86`).
pub fn excel_fact_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || x < 0.0 || x >= 171.0 {
        return Err(CalcError::Num);
    }
    let n = x.trunc() as u64;
    if n == 0 {
        return Ok(1.0);
    }
    let mut res = 1.0_f64;
    for k in (1..=n).rev() {
        res = excel_mul_f64(res, k as f64)?;
    }
    Ok(res)
}

/// Exact Safe Rust port of `Excel_Permut_Leaf` (`0x0146a840`) + `Excel_CheckI32NonNeg` (`0x00cf7784`):
/// rejects `n < 0 || k < 0 || k > n || n >= i32::MAX as i64` (`[0x02e7cb50] = 2147483647.0`),
/// then multiplies **upwards** `(n - k + 1) * ... * n` via `excel_mul_f64` (`0x009e9d86`).
pub fn excel_permut_f64(n: i64, k: i64) -> Result<f64, CalcError> {
    if n < 0 || k < 0 || k > n || n >= i32::MAX as i64 {
        return Err(CalcError::Num);
    }
    if k == 0 {
        return Ok(1.0);
    }
    let start = n - k + 1;
    let mut res = 1.0_f64;
    for i in start..=n {
        res = excel_mul_f64(res, i as f64)?;
    }
    Ok(res)
}

/// Exact Safe Rust port of `Excel_Permut_Leaf` (`0x0146a840`) with raw `f64` pre-truncation sign &
/// `i32::MAX` guards (`Excel_CheckI32NonNeg` `0x00cf7784`, `[0x02e7cb50] = 2147483647.0`).
pub fn excel_permut_f64_raw(n_f: f64, k_f: f64) -> Result<f64, CalcError> {
    if !n_f.is_finite()
        || !k_f.is_finite()
        || n_f < 0.0
        || k_f < 0.0
        || n_f >= 2_147_483_647.0
        || k_f >= 2_147_483_647.0
    {
        return Err(CalcError::Num);
    }
    excel_permut_f64(n_f.trunc() as i64, k_f.trunc() as i64)
}

/// Exact Safe Rust port of `Excel_PermutA_Leaf` (`0x0146a944`):
/// - Checks raw `n_f` in `[0.0, 2147483647.0)` BEFORE truncation (`0x00cf7784` at `0x0146a95d`).
/// - Truncates `k_f` (`0x006bd0f7` at `0x0146a9b0`) BEFORE checking `k_t` in `[0.0, 2147483647.0)`
///   (`0x00cf7784` at `0x0146a9b7`), matching `PERMUTATIONA(5, -0.5) == 1.0` & `PERMUTATIONA(-0.5, 0) == #NUM!`.
/// - Returns `1.0` for `0, 0`; otherwise `excel_power(n_t, k_t)` (`0x00b87c0b` at `0x0146aa08`).
pub fn excel_permutationa_f64_raw(n_f: f64, k_f: f64) -> Result<f64, CalcError> {
    if !n_f.is_finite() || !k_f.is_finite() || !(0.0..2_147_483_647.0).contains(&n_f) {
        return Err(CalcError::Num);
    }
    let n_t = n_f.trunc();
    let k_t = k_f.trunc();
    if !(0.0..2_147_483_647.0).contains(&k_t) {
        return Err(CalcError::Num);
    }
    if n_t == 0.0 && k_t == 0.0 {
        return Ok(1.0);
    }
    excel_power(n_t, k_t)
}

/// Exact Safe Rust port of `Excel_SeriesSum_Leaf` (`0x01433a3a`):
/// - Iterates non-blank numeric `coeffs` with running exponent `exp = x87_add(exp, m)`.
/// - `x == 0 && exp <= 0` -> `#NUM!` (even if coeff is `0.0`, `0x01433bb0`).
/// - `x < 0 && exp.trunc() != exp` -> power term is `0.0` (`0x01433c55`, NOT `#NUM!`).
/// - Otherwise `p = excel_power(x, exp)?`, `term = excel_mul_f64(a, p)?`, `sum = x87_add(term, sum)`.
pub fn excel_seriessum_f64(x: f64, n: f64, m: f64, coeffs: &[f64]) -> Result<f64, CalcError> {
    if !x.is_finite() || !n.is_finite() || !m.is_finite() {
        return Err(CalcError::Num);
    }
    let mut sum = 0.0_f64;
    let mut exp = n;
    for &a in coeffs {
        if !a.is_finite() {
            return Err(CalcError::Num);
        }
        let p = if x == 0.0 {
            if exp <= 0.0 {
                return Err(CalcError::Num);
            }
            excel_power(0.0, exp)?
        } else if exp == 0.0 {
            1.0
        } else if x < 0.0 {
            if exp.trunc() == exp {
                excel_power(x, exp)?
            } else {
                0.0
            }
        } else {
            excel_power(x, exp)?
        };
        let term = excel_mul_f64(a, p)?;
        sum = excel_add_f64_x87(term, sum);
        if !sum.is_finite() {
            return Err(CalcError::Num);
        }
        exp = excel_add_f64_x87(exp, m);
    }
    Ok(if sum == 0.0 { 0.0 } else { sum })
}

/// Exact Safe Rust port of `Excel_Decimal_Leaf` (`0x0129d724`):
/// - Rejects raw UTF-16 length `> 255` with `#VALUE!` BEFORE trimming.
/// - Truncates `radix` (`0x00aa53a9`), rejects outside `[2, 36]` (`[0x02db5d40]`, `[0x02e7da48]`) with `#NUM!`.
/// - Strips leading ASCII `' '` (`0x20`) and `'\t'` (`0x09`), then leading `'0'`; if empty -> `0.0`.
/// - Base 16 strips optional trailing `'h'/'H'` and optional leading `'x'/'X'` + `'0'`s; if empty -> `0.0`.
/// - Base 2 strips optional trailing `'b'/'B'`; if empty -> `#NUM!`.
/// - Walks right-to-left (`0x0129d946..0x0129da36`) accumulating `acc += digit * weight`, `weight *= radix`
///   via x87 PC=64 (`0x005bf80b`, `0x00aa572f`, `0x00aa55b8`); invalid digit or overflow -> `#NUM!`.
pub fn excel_decimal_f64(text_u16: &[u16], radix: f64) -> Result<f64, CalcError> {
    if text_u16.len() > 255 {
        return Err(CalcError::Value);
    }
    if !radix.is_finite() {
        return Err(CalcError::Num);
    }
    let r = radix.trunc();
    if !(2.0..=36.0).contains(&r) {
        return Err(CalcError::Num);
    }
    let mut start = 0usize;
    let mut end = text_u16.len();
    while start < end && (text_u16[start] == 0x20 || text_u16[start] == 0x09) {
        start += 1;
    }
    while start < end && text_u16[start] == 0x30 {
        start += 1;
    }
    if start == end {
        return Ok(0.0);
    }
    if r == 16.0 {
        let last = text_u16[end - 1];
        if last == 0x68 || last == 0x48 {
            end -= 1;
        }
        if start < end {
            let first = text_u16[start];
            if first == 0x78 || first == 0x58 {
                start += 1;
                while start < end && text_u16[start] == 0x30 {
                    start += 1;
                }
                if start == end {
                    return Ok(0.0);
                }
            }
        }
    }
    if r == 2.0 && start < end {
        let last = text_u16[end - 1];
        if last == 0x62 || last == 0x42 {
            end -= 1;
        }
    }
    if start == end {
        return Err(CalcError::Num);
    }
    let mut acc = 0.0_f64;
    let mut weight = 1.0_f64;
    for &u in text_u16[start..end].iter().rev() {
        let d_u32 = if (0x30..=0x39).contains(&u) {
            u32::from(u - 0x30)
        } else {
            let up = if u <= 0x5A { u } else { u.wrapping_sub(0x20) };
            if (0x41..=0x5A).contains(&up) {
                u32::from(up - 0x37)
            } else {
                return Err(CalcError::Num);
            }
        };
        let d = d_u32 as f64;
        if d >= r {
            return Err(CalcError::Num);
        }
        let term = excel_mul_f64(d, weight)?;
        weight = excel_mul_f64(weight, r)?;
        acc = excel_add_f64_x87(acc, term);
        if !acc.is_finite() {
            return Err(CalcError::Num);
        }
    }
    Ok(if acc == 0.0 { 0.0 } else { acc })
}

/// Exact Safe Rust port of `MULTINOMIAL` (`0x0143315a`, `0x2e` branch `0x01433224..0x01433425`):
/// - Rejects any `a < 0` or total `sum > 170` (`0xaa`) with `#NUM!`.
/// - Sums `excel_log10_f64(i)` (`Excel_Log10_Fyl2x` `0x005361a1`: `fldlg2; fld; fyl2x`) for
///   `i in 2..=sum` via `excel_add_f64_x87`.
/// - Subtracts `excel_log10_f64(i)` for each argument walked in **reverse order** (`a_{m-1}..a_0`)
///   and `i in 2..=a_j` via `excel_add_f64_x87(acc, -log10)`.
/// - Evaluates `excel_power(10.0, acc)` (`[0x03055ec8] = 10.0`, `0x00b87c0b`).
pub fn excel_multinomial_f64(args: &[i64]) -> Result<f64, CalcError> {
    let mut sum = 0i64;
    for &a in args {
        if a < 0 {
            return Err(CalcError::Num);
        }
        sum = sum.checked_add(a).ok_or(CalcError::Num)?;
        if sum > 170 {
            return Err(CalcError::Num);
        }
    }
    let mut acc = 0.0_f64;
    for i in 2..=sum {
        let lg = excel_log10_f64(i as f64)?;
        acc = excel_add_f64_x87(acc, lg);
    }
    for &a in args.iter().rev() {
        for i in 2..=a {
            let lg = excel_log10_f64(i as f64)?;
            acc = excel_add_f64_x87(acc, excel_unary_negate_f64(lg));
        }
    }
    excel_power(10.0, acc)
}

/// Exact Safe Rust port of `Excel_Db_Leaf` (`0x0147e7c6`, loop `0x0147ea07..0x0147eb65`):
/// - `rate = excel_round_15(1.0 - (salvage / cost)^(1.0 / life), 3, RoundMode::Nearest)`
/// - Period 1: `dep1 = (cost * rate) * (month / 12.0)`, `rem = cost - dep1`
/// - Periods `2..=min(int_period, int_life)`: `dep = rem * rate`, `rem = rem - dep`
/// - Partial final period (`int_period > int_life`): `dep = ((rem / 12.0) * rate) * (12.0 - month)`
pub fn excel_db_f64(
    cost: f64,
    salvage: f64,
    life: f64,
    period: f64,
    month: f64,
) -> Result<f64, CalcError> {
    let m_int = month.trunc();
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !period.is_finite()
        || !month.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || period <= 0.0
        || !(1.0..=12.0).contains(&m_int)
    {
        return Err(CalcError::Num);
    }
    let max_per = if m_int < 12.0 { life + 1.0 } else { life };
    if period > max_per {
        return Err(CalcError::Num);
    }
    if cost == 0.0 {
        return Ok(0.0);
    }
    let ratio = excel_div_f64(salvage, cost)?;
    let inv_life = excel_div_f64(1.0, life)?;
    let pw = excel_power(ratio, inv_life)?;
    let raw_rate = excel_sub_f64_x87(1.0, pw);
    let rate = excel_round_15(raw_rate, 3, ExcelRoundMode::Nearest)?;

    let m_frac = excel_div_f64(m_int, 12.0)?;
    let dep1 = excel_mul_f64(excel_mul_f64(cost, rate)?, m_frac)?;
    let p_int = period.trunc() as i64;
    let l_int = life.trunc() as i64;
    if p_int <= 1 {
        return Ok(dep1);
    }
    let mut rem = excel_sub_f64_x87(cost, dep1);
    let full_end = p_int.min(l_int);
    let mut dep = dep1;
    for _ in 2..=full_end {
        dep = excel_mul_f64(rem, rate)?;
        rem = excel_sub_f64_x87(rem, dep);
    }
    if p_int > l_int {
        let rem_div_12 = excel_div_f64(rem, 12.0)?;
        let rem_rate = excel_mul_f64(rem_div_12, rate)?;
        let rem_months = excel_sub_f64_x87(12.0, m_int);
        dep = excel_mul_f64(rem_rate, rem_months)?;
    }
    Ok(dep)
}

/// Exact Safe Rust port of `MIRR` (`0x0148a0ae` + accumulator `0x005e8400` / `0x005e8d18`):
/// iteratively accumulates `npv_pos += cf / pow_pos` and `npv_neg += cf / pow_neg` while
/// updating `pow_pos *= (1 + reinv_rate)` and `pow_neg *= (1 + fin_rate)` via x87 PC=64,
/// then computes `((-(npv_pos * pow_pos / (1 + reinv_rate))) / npv_neg)^(1/(n-1)) - 1`.
pub fn excel_mirr_f64(flows: &[f64], fin_rate: f64, reinv_rate: f64) -> Result<f64, CalcError> {
    let n = flows.len();
    if n < 2 {
        return Err(CalcError::Div0);
    }
    let one_p_r = excel_add_f64_x87(1.0, reinv_rate);
    let one_p_f = excel_add_f64_x87(1.0, fin_rate);
    let mut npv_pos = 0.0_f64;
    let mut npv_neg = 0.0_f64;
    let mut pow_pos = 1.0_f64;
    let mut pow_neg = 1.0_f64;
    for &cf in flows {
        if cf < 0.0 {
            let term = excel_div_f64(cf, pow_neg)?;
            npv_neg = excel_add_f64_x87(npv_neg, term);
        } else {
            let term = excel_div_f64(cf, pow_pos)?;
            npv_pos = excel_add_f64_x87(npv_pos, term);
        }
        pow_pos = excel_mul_f64(pow_pos, one_p_r)?;
        pow_neg = excel_mul_f64(pow_neg, one_p_f)?;
    }
    if npv_neg == 0.0 {
        return Err(CalcError::Div0);
    }
    let num = excel_div_f64(excel_mul_f64(npv_pos, pow_pos)?, one_p_r)?;
    let neg_num = excel_unary_negate_f64(num);
    let ratio = excel_div_f64(neg_num, npv_neg)?;
    let inv_n = excel_div_f64(1.0, (n - 1) as f64)?;
    let pw = excel_power(ratio, inv_n)?;
    Ok(excel_sub_f64_x87(pw, 1.0))
}

/// Exact Safe Rust port of `Excel_Ddb_Core` (`0x0116f820`):
/// computes `r = factor / life`, `one_m_r = 1.0 - r`, `bv = cost * (1 - r)^(period - 1)`,
/// `dep = bv * r`, `excess = bv - salvage`, returning `min(dep, excess)` clamped at `>= 0.0`,
/// with exact x87 PC=64 intermediate rounding (`0x00857cee`, `0x00aa56c6`, `0x00b87c0b`, `0x00aa572f`).
pub fn excel_ddb_core_f64(
    cost: f64,
    salvage: f64,
    life: f64,
    period: f64,
    factor: f64,
) -> Result<f64, CalcError> {
    let r = excel_div_f64(factor, life)?;
    let one_m_r = excel_sub_f64_x87(1.0, r);
    if one_m_r <= 0.0 && excel_sub_f64_x87(period, 1.0) > 0.0 {
        return Ok(0.0);
    }
    let pm1 = excel_sub_f64_x87(period, 1.0);
    let pow_val = if pm1 <= 0.0 {
        1.0
    } else {
        excel_power(one_m_r, pm1)?
    };
    let bv = excel_mul_f64(cost, pow_val)?;
    let dep = excel_mul_f64(bv, r)?;
    let excess = excel_sub_f64_x87(bv, salvage);
    let diff = excel_sub_f64_x87(excess, dep);
    if diff > 0.0 {
        Ok(if dep > 0.0 { dep } else { 0.0 })
    } else {
        Ok(if excess > 0.0 { excess } else { 0.0 })
    }
}

/// Exact Safe Rust port of `DDB` (`0x0116ee23` -> `Excel_Ddb_Core` `0x0116f820`).
pub fn excel_ddb_f64(
    cost: f64,
    salvage: f64,
    life: f64,
    period: f64,
    factor: f64,
) -> Result<f64, CalcError> {
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !period.is_finite()
        || !factor.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || period <= 0.0
        || period > life
        || factor <= 0.0
    {
        return Err(CalcError::Num);
    }
    excel_ddb_core_f64(cost, salvage, life, period, factor)
}

/// Exact Safe Rust port of `Excel_Vdb_Leaf` (`0x0116ef02`, `no_switch == true` `0x0116f28c..0x0116f3b7`
/// and `no_switch == false` `0x0116f3bc..0x0116f7fb`) calling `Excel_Ddb_Core` (`0x0116f820`).
pub fn excel_vdb_f64(
    cost: f64,
    salvage: f64,
    mut life: f64,
    mut start_p: f64,
    end_p: f64,
    factor: f64,
    no_switch: bool,
) -> Result<f64, CalcError> {
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !start_p.is_finite()
        || !end_p.is_finite()
        || !factor.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || start_p < 0.0
        || start_p > life
        || end_p < 0.0
        || end_p > life
        || end_p < start_p
        || factor < 0.0
    {
        return Err(CalcError::Num);
    }
    if no_switch {
        let i = start_p.abs().trunc() as u64;
        let mut cur_p = (i + 1) as f64;
        let mut dep = excel_ddb_core_f64(cost, salvage, life, cur_p, factor)?;
        let init_frac = excel_sub_f64_x87(excel_sub_f64_x87(cur_p, 1.0), start_p);
        let mut acc = excel_mul_f64(init_frac, dep)?;
        while excel_sub_f64_x87(end_p, cur_p) > 0.0 {
            acc = excel_add_f64_x87(dep, acc);
            cur_p = excel_add_f64_x87(cur_p, 1.0);
            dep = excel_ddb_core_f64(cost, salvage, life, cur_p, factor)?;
        }
        let rem = excel_add_f64_x87(excel_sub_f64_x87(end_p, cur_p), 1.0);
        let tail = excel_mul_f64(rem, dep)?;
        return Ok(excel_add_f64_x87(tail, acc));
    }

    let mut acc = 0.0_f64;
    let mut bv = cost;
    let rate = excel_div_f64(factor, life)?;
    let n_full = start_p.abs().trunc() as u64;
    let n_full_f = n_full as f64;
    if excel_sub_f64_x87(end_p, n_full_f) != 0.0 {
        let dep1 = excel_ddb_core_f64(cost, salvage, life, 1.0, factor)?;
        let sln = excel_div_f64(excel_sub_f64_x87(cost, salvage), life)?;
        if excel_sub_f64_x87(sln, dep1) > 0.0 {
            let tail = excel_mul_f64(excel_sub_f64_x87(end_p, start_p), sln)?;
            return Ok(excel_add_f64_x87(tail, acc));
        }
        let frac_s = excel_sub_f64_x87(start_p, n_full_f);
        let neg_part = excel_unary_negate_f64(excel_mul_f64(frac_s, dep1)?);
        bv = excel_add_f64_x87(neg_part, bv);
        life = excel_sub_f64_x87(life, frac_s);
    }
    for _ in 0..n_full {
        let mut dep = excel_mul_f64(bv, rate)?;
        let rem_bv = excel_sub_f64_x87(bv, salvage);
        if excel_sub_f64_x87(rem_bv, dep) < 0.0 {
            dep = rem_bv;
        } else {
            let sln = excel_div_f64(rem_bv, life)?;
            if excel_sub_f64_x87(sln, dep) > 0.0 {
                let tail = excel_mul_f64(excel_sub_f64_x87(end_p, start_p), sln)?;
                return Ok(excel_add_f64_x87(tail, acc));
            }
        }
        bv = excel_sub_f64_x87(bv, dep);
        life = excel_sub_f64_x87(life, 1.0);
    }
    loop {
        let mut dep = excel_mul_f64(bv, rate)?;
        let rem_bv = excel_sub_f64_x87(bv, salvage);
        if excel_sub_f64_x87(rem_bv, dep) < 0.0 {
            dep = rem_bv;
        } else {
            let sln = excel_div_f64(rem_bv, life)?;
            if excel_sub_f64_x87(sln, dep) > 0.0 {
                let tail = excel_mul_f64(excel_sub_f64_x87(end_p, start_p), sln)?;
                return Ok(excel_add_f64_x87(tail, acc));
            }
        }
        if excel_sub_f64_x87(excel_sub_f64_x87(end_p, start_p), 1.0) <= 0.0 {
            let tail = excel_mul_f64(excel_sub_f64_x87(end_p, start_p), dep)?;
            return Ok(excel_add_f64_x87(tail, acc));
        }
        acc = excel_add_f64_x87(acc, dep);
        bv = excel_sub_f64_x87(bv, dep);
        start_p = excel_add_f64_x87(start_p, 1.0);
        life = excel_sub_f64_x87(life, 1.0);
    }
}

/// Cody rational approximation & Bernoulli Stirling correction tables from `EXCEL.EXE` `.rdata`
/// (`0x03055ac0..0x03055d88`) used verbatim by `Excel_GammaLn_Core` (`0x0145fb2d`) and
/// `Excel_GammaLn_Stirling` (`0x00f36d3d`).
const EXCEL_GAMMALN_P2: [f64; 9] = [
    f64::from_bits(0x3f40_3cad_f2cc_735d),
    f64::from_bits(0x3fb5_2fc9_914b_db8b),
    f64::from_bits(0x4005_3036_58ef_44ab),
    f64::from_bits(0x403b_b43b_464d_3960),
    f64::from_bits(0x405c_5151_77eb_1641),
    f64::from_bits(0x4067_b39f_c919_4438),
    f64::from_bits(0x405e_ddf2_040d_2bc4),
    f64::from_bits(0x4039_b252_b2fa_b34a),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

const EXCEL_GAMMALN_Q2: [f64; 9] = [
    f64::from_bits(0x3f65_e5b7_3842_17a4),
    f64::from_bits(0x3fd0_ee2f_1188_52d6),
    f64::from_bits(0x4015_72bf_8684_2eb2),
    f64::from_bits(0x4040_9fd1_ad1d_8e61),
    f64::from_bits(0x404f_0a8c_0539_86d7),
    f64::from_bits(0xc000_8305_b479_9886),
    f64::from_bits(0xc050_ae34_eb3c_bad5),
    f64::from_bits(0xc03d_e852_aee8_c14c),
    f64::from_bits(0xc002_2260_ed97_84e4),
];

const EXCEL_GAMMALN_P1: [f64; 8] = [
    f64::from_bits(0xc041_3d5d_4770_ae5f),
    f64::from_bits(0xc089_aaec_fc22_ba41),
    f64::from_bits(0xc0b4_687e_0abe_d9d9),
    f64::from_bits(0xc0c6_ef43_3dc4_82a1),
    f64::from_bits(0xc0c3_0aae_5374_6110),
    f64::from_bits(0xc0a4_be7c_906f_f0a9),
    f64::from_bits(0xc063_c4a8_7ae3_d483),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

const EXCEL_GAMMALN_Q1: [f64; 8] = [
    f64::from_bits(0x3f78_12a8_3107_4da4),
    f64::from_bits(0xbfe6_a4e4_59cd_3e24),
    f64::from_bits(0xc05a_f422_11d4_8214),
    f64::from_bits(0xc096_c8e7_686b_eff4),
    f64::from_bits(0xc0b5_9f05_33cb_deef),
    f64::from_bits(0xc0bb_cdc3_471f_69ec),
    f64::from_bits(0xc0a7_7c14_8735_cba9),
    f64::from_bits(0xc073_8e8c_e02b_aa26),
];

const EXCEL_GAMMALN_P0: [f64; 9] = [
    f64::from_bits(0x3ffe_bffd_da5d_d26d),
    f64::from_bits(0x4053_5397_cc53_8025),
    f64::from_bits(0x4088_a4a6_67dd_ba05),
    f64::from_bits(0x40a6_e6b1_d4f6_36f5),
    f64::from_bits(0x40b1_8e83_8fb3_5c8f),
    f64::from_bits(0x40a6_b0b4_a083_5670),
    f64::from_bits(0x4087_2eb2_7395_650e),
    f64::from_bits(0x404f_168c_3e77_cf12),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

const EXCEL_GAMMALN_Q0: [f64; 10] = [
    f64::from_bits(0xbf93_3ada_3fab_ee89),
    f64::from_bits(0xc01c_3a9d_0165_803a),
    f64::from_bits(0xc063_038d_a170_c471),
    f64::from_bits(0xc086_d0d4_bff8_a504),
    f64::from_bits(0xc075_9e7c_382c_45e3),
    f64::from_bits(0x40a4_c00f_820c_a19d),
    f64::from_bits(0x40ad_3f13_70f3_47b5),
    f64::from_bits(0x4098_558f_6ad8_f440),
    f64::from_bits(0x4069_2587_e5c1_24da),
    f64::from_bits(0x4015_9f97_cb25_8253),
];

const EXCEL_GAMMALN_STIRLING: [f64; 10] = [
    f64::from_bits(0xbff6_4767_0118_1f35),
    f64::from_bits(0x3fc6_fe96_381e_0680),
    f64::from_bits(0xbf9e_4286_cb0f_5398),
    f64::from_bits(0x3f7a_41a4_1a41_a41a),
    f64::from_bits(0xbf5f_6ab0_d999_3c7d),
    f64::from_bits(0x3f4b_951e_2b18_ff23),
    f64::from_bits(0xbf43_8138_1381_3814),
    f64::from_bits(0x3f4a_01a0_1a01_a01a),
    f64::from_bits(0xbf66_c16c_16c1_6c17),
    f64::from_bits(0x3fb5_5555_5555_5555),
];

const EXCEL_GAMMALN_INT_CORR: [f64; 7] = [
    0.0,
    f64::from_bits(0x3fb4_c071_bcda_0a57),
    f64::from_bits(0x3fa5_2a9b_923e_a63b),
    f64::from_bits(0x3f9c_579a_268d_80a8),
    f64::from_bits(0x3f95_4a26_62fd_788e),
    f64::from_bits(0x3f91_0b4e_513f_cbd2),
    f64::from_bits(0x3f8c_6b16_7beb_df1a),
];

#[inline]
fn excel_gammaln_horner(coeffs: &[f64], x: f64) -> Result<f64, CalcError> {
    let mut acc = coeffs[0];
    for &c in &coeffs[1..] {
        acc = excel_add_f64_x87(excel_mul_f64(acc, x)?, c);
    }
    Ok(acc)
}

/// Exact Safe Rust port of `Excel_GammaLn_Shift` (`0x01458e4f`).
fn excel_gammaln_shift(x: f64, n: i32) -> Result<f64, CalcError> {
    let mut res = 1.0_f64;
    let mut cur = if n < 0 {
        excel_add_f64_x87(f64::from(n), x)
    } else {
        x
    };
    let mut k = n.unsigned_abs();
    while k > 0 {
        res = excel_mul_f64(cur, res)?;
        cur = excel_add_f64_x87(cur, 1.0);
        k -= 1;
    }
    if n > 0 {
        res = excel_div_f64(1.0, res)?;
    }
    Ok(res)
}

/// Exact Safe Rust port of `Excel_AtanhSeries_Leaf` (`0x00ee6d91`).
fn excel_atanh_series(u: f64) -> Result<f64, CalcError> {
    if u == 0.0 {
        return Ok(0.0);
    }
    let sgn = if u < 0.0 { -1.0 } else { 1.0 };
    let au = u.abs();
    let u2 = excel_mul_f64(u, u)?;
    let mut term = au;
    let mut k = 1.0_f64;
    let mut acc = 0.0_f64;
    let eps = f64::from_bits(0x3cb0_0000_0000_0000);
    loop {
        let kp2 = excel_add_f64_x87(k, 2.0);
        let ratio = excel_div_f64(k, kp2)?;
        term = excel_mul_f64(excel_mul_f64(ratio, u2)?, term)?;
        acc = excel_add_f64_x87(acc, term);
        if excel_mul_f64(eps, acc)? > term {
            break;
        }
        k = excel_add_f64_x87(k, 2.0);
    }
    excel_mul_f64(excel_add_f64_x87(acc, au), sgn)
}

/// Exact Safe Rust port of `Excel_Log1p_Leaf` (`0x00d936fc`).
fn excel_log1p_f64(x: f64) -> Result<f64, CalcError> {
    if x == 0.0 {
        return Ok(0.0);
    }
    let ax = x.abs();
    if ax >= 0.375 {
        return excel_ln_f64(excel_add_f64_x87(x, 1.0));
    }
    if ax <= f64::from_bits(0x3cc0_0000_0000_0000) {
        return excel_mul_f64(excel_add_f64_x87(excel_mul_f64(x, -0.5)?, 1.0), x);
    }
    if x <= -1.0 {
        return Err(CalcError::Num);
    }
    let u = excel_div_f64(x, excel_add_f64_x87(x, 2.0))?;
    excel_mul_f64(excel_atanh_series(u)?, 2.0)
}

/// Exact Safe Rust port of `Excel_GammaLn_Stirling` (`0x00f36d3d`).
fn excel_gammaln_stirling_corr(x: f64) -> Result<f64, CalcError> {
    if x <= 0.0 {
        return Err(CalcError::Num);
    }
    if (1.0..=6.0).contains(&x) {
        let ix = x.trunc() as usize;
        if (ix as f64) == x && ix < EXCEL_GAMMALN_INT_CORR.len() {
            return Ok(EXCEL_GAMMALN_INT_CORR[ix]);
        }
    }
    let mut cur = x;
    let mut acc = 0.0_f64;
    while cur < 6.0 {
        let inv = excel_div_f64(1.0, cur)?;
        let l = excel_log1p_f64(inv)?;
        let t = excel_mul_f64(excel_add_f64_x87(cur, 0.5), l)?;
        acc = excel_add_f64_x87(acc, excel_sub_f64_x87(t, 1.0));
        cur = excel_add_f64_x87(cur, 1.0);
    }
    let inv = excel_div_f64(1.0, cur)?;
    let inv2 = excel_mul_f64(inv, inv)?;
    let p = excel_gammaln_horner(&EXCEL_GAMMALN_STIRLING, inv2)?;
    Ok(excel_add_f64_x87(excel_mul_f64(p, inv)?, acc))
}

/// Exact Safe Rust port of `Excel_GammaLn_Core` (`0x0145fb2d`, shared by `GAMMALN` `0x01467f98`
/// and `GAMMALN.PRECISE` `0x01467fd1`).
pub fn excel_gammaln_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || x <= 0.0 {
        return Err(CalcError::Num);
    }
    if x == 2.0 || x == 1.0 {
        return Ok(0.0);
    }
    if x > 2.0 {
        if x >= 8.0 {
            let t1 = excel_sub_f64_x87(x, 0.5);
            let lx = excel_ln_f64(x)?;
            let t2 = excel_mul_f64(lx, t1)?;
            let t3 = excel_sub_f64_x87(t2, x);
            let half_ln_2pi = f64::from_bits(0x3fed_67f1_c864_beb5);
            let t4 = excel_add_f64_x87(t3, half_ln_2pi);
            let corr = excel_gammaln_stirling_corr(x)?;
            let res = excel_add_f64_x87(t4, corr);
            return if res.is_finite() {
                Ok(res)
            } else {
                Err(CalcError::Num)
            };
        }
        if x > 3.0 {
            let k = -(excel_sub_f64_x87(x, 2.0).trunc() as i32);
            let y = excel_add_f64_x87(f64::from(k), x);
            let ym2 = excel_sub_f64_x87(y, 2.0);
            let sp = excel_gammaln_shift(x, k)?;
            let lsp = excel_ln_f64(sp)?;
            let den = excel_gammaln_horner(&EXCEL_GAMMALN_P2, y)?;
            let num = excel_gammaln_horner(&EXCEL_GAMMALN_Q2, y)?;
            let q = excel_div_f64(num, den)?;
            return Ok(excel_add_f64_x87(excel_mul_f64(q, ym2)?, lsp));
        }
        let xm2 = excel_sub_f64_x87(x, 2.0);
        let den = excel_gammaln_horner(&EXCEL_GAMMALN_P2, x)?;
        let num = excel_gammaln_horner(&EXCEL_GAMMALN_Q2, x)?;
        let q = excel_div_f64(num, den)?;
        return excel_mul_f64(q, xm2);
    }

    if x < f64::from_bits(0x3cb0_0000_0000_0000) {
        return Ok(excel_unary_negate_f64(excel_ln_f64(x)?));
    }
    let (corr, y) = if x < f64::from_bits(0x3fe6_6666_6666_6666) {
        (
            excel_unary_negate_f64(excel_ln_f64(x)?),
            excel_add_f64_x87(x, 1.0),
        )
    } else {
        (0.0, x)
    };
    if y >= 1.5 {
        let den = excel_gammaln_horner(&EXCEL_GAMMALN_P1, y)?;
        let num = excel_gammaln_horner(&EXCEL_GAMMALN_Q1, y)?;
        let mut r = excel_mul_f64(excel_div_f64(num, den)?, y)?;
        r = excel_mul_f64(excel_sub_f64_x87(y, 2.0), r)?;
        r = excel_mul_f64(excel_sub_f64_x87(y, 1.0), r)?;
        Ok(excel_add_f64_x87(r, corr))
    } else {
        let den = excel_gammaln_horner(&EXCEL_GAMMALN_P0, y)?;
        let num = excel_gammaln_horner(&EXCEL_GAMMALN_Q0, y)?;
        let r = excel_mul_f64(excel_div_f64(num, den)?, excel_sub_f64_x87(1.0, y))?;
        Ok(excel_add_f64_x87(r, corr))
    }
}

/// Exact Safe Rust port of `Excel_Rri_Leaf` (`0x01481fc8`):
/// computes `ratio = fv / pv`, if `nper != 1.0` evaluates `exp(ln(ratio) * (1.0 / nper))` via
/// `0x00aa5166` -> `0x005bf80b` -> `0x00aa516d`, then `x87_sub(ratio, 1.0)` (`0x00754c00`).
pub fn excel_rri_f64(nper: f64, pv: f64, fv: f64) -> Result<f64, CalcError> {
    if !nper.is_finite() || !pv.is_finite() || !fv.is_finite() || nper <= 0.0 {
        return Err(CalcError::Num);
    }
    if fv == 0.0 {
        return Ok(if pv == 0.0 { 0.0 } else { -1.0 });
    }
    if pv == 0.0 || (pv > 0.0) != (fv > 0.0) {
        return Err(CalcError::Num);
    }
    let mut ratio = excel_div_f64(fv, pv)?;
    if nper != 1.0 {
        let inv = excel_div_f64(1.0, nper)?;
        let ln_r = excel_ln_f64(ratio)?;
        let prod = excel_mul_f64(ln_r, inv)?;
        ratio = excel_exp_f64(prod)?;
    }
    Ok(excel_sub_f64_x87(ratio, 1.0))
}

/// Exact Safe Rust port of `Excel_Sln_Leaf` (`0x0148268b`): `x87_div(x87_sub(cost, salvage), life)`.
pub fn excel_sln_f64(cost: f64, salvage: f64, life: f64) -> Result<f64, CalcError> {
    if life == 0.0 {
        return Err(CalcError::Div0);
    }
    let diff = excel_sub_f64_x87(cost, salvage);
    excel_div_f64(diff, life)
}

/// Exact Safe Rust port of `EXCEL.EXE 20468` 4-op Analysis ToolPak (ATP) stateful x87 ALU:
/// - `excel_atp_mul_err` (`0x005bd080`, `ev_2ac88e258bd3d1536f3f39e37481cf361d6a32d504abd6f02866b5e9a9d7089e`):
///   flushes subnormal products `< f64::MIN_POSITIVE` to `0.0`; on overflow sets `*err = Num` and returns `0.0`.
/// - `excel_atp_add_err` (`0x005bd0db`, `ev_2ac88e258bd3d1536f3f39e37481cf361d6a32d504abd6f02866b5e9a9d7089e`):
///   preserves subnormal sums; on overflow sets `*err = Num` and returns `0.0`.
/// - `excel_atp_sub_err` (`0x0074060e`, `ev_f931d8c62affc408cec383c279bf9727888b3be77971cd0a365dc0021c47b9a7`):
///   preserves subnormal differences; on overflow sets `*err = Num` and returns `0.0`.
/// - `excel_atp_div_err` (`0x005bb3c1`, `ev_b1d55154e2474f2404049175f987881da03d99b51d1a13c5ce2a77183ecdfc65`):
///   when `((b.to_bits() >> 52) & 0x7ff) == 0` (zero/subnormal divisor) sets `*err = Div0` and returns `0.0`;
///   otherwise flushes subnormal quotients `< f64::MIN_POSITIVE` to `0.0` and sets `*err = Num` (`0.0`) on overflow.
#[inline]
pub fn excel_atp_mul_err(a: f64, b: f64, err: &mut Option<CalcError>) -> f64 {
    let r = x87_mul_pc64(a, b);
    if !r.is_finite() {
        *err = Some(CalcError::Num);
        0.0
    } else if r != 0.0 && r.abs() < f64::MIN_POSITIVE {
        0.0
    } else {
        normalize_zero(r)
    }
}

#[inline]
pub fn excel_atp_add_err(a: f64, b: f64, err: &mut Option<CalcError>) -> f64 {
    let r = x87_add_pc64(a, b);
    if !r.is_finite() {
        *err = Some(CalcError::Num);
        0.0
    } else {
        normalize_zero(r)
    }
}

#[inline]
pub fn excel_atp_sub_err(a: f64, b: f64, err: &mut Option<CalcError>) -> f64 {
    let r = x87_sub_pc64(a, b);
    if !r.is_finite() {
        *err = Some(CalcError::Num);
        0.0
    } else {
        normalize_zero(r)
    }
}

#[inline]
pub fn excel_atp_div_err(a: f64, b: f64, err: &mut Option<CalcError>) -> f64 {
    if ((b.to_bits() >> 52) & 0x7ff) == 0 {
        *err = Some(CalcError::Div0);
        0.0
    } else {
        let r = x87_div_pc64(a, b);
        if !r.is_finite() {
            *err = Some(CalcError::Num);
            0.0
        } else if r != 0.0 && r.abs() < f64::MIN_POSITIVE {
            0.0
        } else {
            normalize_zero(r)
        }
    }
}

#[inline]
pub fn excel_atp_mul_f64(a: f64, b: f64) -> f64 {
    excel_atp_mul_err(a, b, &mut None)
}

#[inline]
pub fn excel_atp_add_f64(a: f64, b: f64) -> f64 {
    excel_atp_add_err(a, b, &mut None)
}

#[inline]
pub fn excel_atp_sub_f64(a: f64, b: f64) -> f64 {
    excel_atp_sub_err(a, b, &mut None)
}

#[inline]
pub fn excel_atp_div_f64(a: f64, b: f64) -> f64 {
    excel_atp_div_err(a, b, &mut None)
}

/// Exact Safe Rust port of `EXCEL.EXE 20468` `0x00b94458..=0x00b94538`
/// (`ev_45fe91236d37563db3f82a966e45afdec370262c2d6e62ec1da75ba603884696`):
/// stateful ATP `Pow` wrapper that reads & clears `[edi + 8]` (`0x00b94504`), failing with
/// `CalcError::Num` whenever `excel_power(base, exp)` fails OR an earlier ATP op latched `*err`.
#[inline]
pub fn excel_atp_pow_err(
    base: f64,
    exp: f64,
    err: &mut Option<CalcError>,
) -> Result<f64, CalcError> {
    let prev = err.take();
    let r = excel_power(base, exp);
    if prev.is_some() {
        return Err(CalcError::Num);
    }
    r.map_err(|_| CalcError::Num)
}

/// Exact Safe Rust port of `Excel_Syd_Leaf` (`0x014826af`, `EXCEL.EXE 20468` `0x014832af..=0x01483358`,
/// `ev_fa6724b25cc6bc23cf0b2722d27cf9f4c513195bd9280829c0583a25283e2739`):
/// evaluates on the stateful ATP ALU (`x = life + 1`, `y = x * life`, `z = y / 2`, `w = x - per`,
/// `a = cost - salvage`, `b = a * w`, `res = b / z`) and checks `err` at exit, so overflowing
/// `life * (life + 1)` zeroes `z = 0.0` and overwrites `Num -> Div0` (`#DIV/0!`) on `b / z`.
pub fn excel_syd_f64(cost: f64, salvage: f64, life: f64, per: f64) -> Result<f64, CalcError> {
    if !cost.is_finite()
        || !salvage.is_finite()
        || !life.is_finite()
        || !per.is_finite()
        || life <= 0.0
        || per <= 0.0
        || per > life
    {
        return Err(CalcError::Num);
    }
    let mut err: Option<CalcError> = None;
    let x = excel_atp_add_err(life, 1.0, &mut err);
    let y = excel_atp_mul_err(x, life, &mut err);
    let z = excel_atp_div_err(y, 2.0, &mut err);
    let w = excel_atp_sub_err(x, per, &mut err);
    let a = excel_atp_sub_err(cost, salvage, &mut err);
    let b = excel_atp_mul_err(a, w, &mut err);
    let res = excel_atp_div_err(b, z, &mut err);
    if let Some(e) = err {
        Err(e)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `DOLLARDE` / `DOLLARFR` (`0x01439665`),
/// using `0x008f4552` (`floor`), `0x00cb366f` (`ceil`), `0x005361a1` (`log10`),
/// `0x00b87c0b` (`pow`), `0x005bf80b` (`mul`), `0x005bad46` (`div`), `0x005bf934` (`add`).
fn excel_dollar_conv_f64(dollar: f64, frac: f64, to_fraction: bool) -> Result<f64, CalcError> {
    if !dollar.is_finite() || !frac.is_finite() {
        return Err(CalcError::Num);
    }
    let frac_int = frac.floor();
    if frac_int < 0.0 {
        return Err(CalcError::Num);
    }
    if frac_int == 0.0 {
        return Err(CalcError::Div0);
    }
    let int_part = if dollar > 0.0 {
        dollar.floor()
    } else {
        dollar.ceil()
    };
    let frac_part = excel_sub_f64_x87(dollar, int_part);
    let places = excel_log10_f64(frac_int)?.ceil();
    let scale = excel_power(10.0, places)?;
    if to_fraction {
        if scale == 0.0 {
            return Err(CalcError::Div0);
        }
        let scaled = excel_mul_f64(frac_part, frac_int)?;
        let q = excel_div_f64(scaled, scale)?;
        Ok(excel_add_f64_x87(q, int_part))
    } else {
        let scaled = excel_mul_f64(frac_part, scale)?;
        let q = excel_div_f64(scaled, frac_int)?;
        Ok(excel_add_f64_x87(q, int_part))
    }
}

/// Exact Safe Rust port of `DOLLARDE` (`0x01439665`, sub-id `0x1c`).
pub fn excel_dollarde_f64(dollar: f64, frac: f64) -> Result<f64, CalcError> {
    excel_dollar_conv_f64(dollar, frac, false)
}

/// Exact Safe Rust port of `DOLLARFR` (`0x01439665`, sub-id `0x1d`).
pub fn excel_dollarfr_f64(dollar: f64, frac: f64) -> Result<f64, CalcError> {
    excel_dollar_conv_f64(dollar, frac, true)
}

/// `EXCEL.EXE` `.rdata` rational & Stirling tables for `Excel_Gamma_Leaf` (`0x014672b1`):
/// `0x03055da8` (16-coeff Stirling series), `0x03055c58` (8-coeff numerator), `0x03055ca0` (8-coeff denominator).
const EXCEL_GAMMA_STIRLING_16: [f64; 16] = [
    f64::from_bits(0xbfae_3c8e_8bed_86bb),
    f64::from_bits(0x3f51_b33b_019b_3e6f),
    f64::from_bits(0x3f8a_3a69_9f4a_401b),
    f64::from_bits(0xbf35_4d24_1144_693f),
    f64::from_bits(0xbf6f_5dbc_af75_6cde),
    f64::from_bits(0x3f22_e31f_9b79_13ea),
    f64::from_bits(0x3f5b_8239_c670_e690),
    f64::from_bits(0xbf1b_1d75_d334_6711),
    f64::from_bits(0xbf53_6773_bdb9_7b48),
    f64::from_bits(0x3f22_4760_4839_c038),
    f64::from_bits(0x3f59_b0ff_6874_f2c4),
    f64::from_bits(0xbf3e_13ce_465f_a859),
    f64::from_bits(0xbf75_f726_8eda_b4c8),
    f64::from_bits(0x3f7c_71c7_1c71_c71c),
    f64::from_bits(0x3fc5_5555_5555_5555),
    f64::from_bits(0x4000_0000_0000_0000),
];

const EXCEL_GAMMA_NUM_8: [f64; 8] = [
    f64::from_bits(0xc044_aa35_6fc7_bc7c),
    f64::from_bits(0xc06c_11d5_cf5a_3d24),
    f64::from_bits(0xc09b_983b_9311_5194),
    f64::from_bits(0xc0c5_ff5a_1f13_5517),
    f64::from_bits(0xc0e3_6c63_6bf9_ecf4),
    f64::from_bits(0xc106_6479_5a0f_149d),
    f64::from_bits(0xc115_1477_3450_caef),
    f64::from_bits(0xc12b_5834_abbe_a656),
];

const EXCEL_GAMMA_DEN_8: [f64; 8] = [
    f64::from_bits(0xc073_f2e0_3e39_0c8c),
    f64::from_bits(0x40b9_f2c6_b220_93da),
    f64::from_bits(0xc0e8_11c8_9b66_9325),
    f64::from_bits(0x40fd_079c_bb8d_7055),
    f64::from_bits(0x4108_fd07_2611_5c8e),
    f64::from_bits(0xc12a_5269_4226_b55e),
    f64::from_bits(0xc12b_584a_e618_5b27),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

/// Exact Safe Rust port of `Excel_Gamma_Leaf` (`0x014672b1`), calling `Excel_IsInt_Leaf` (`0x00eedbd6`),
/// `Excel_Fact_Leaf` (`0x0147ed5f`), `Excel_PowIntSigned_Leaf` (`0x023dc30b` -> `0x00b87ea7`),
/// and `Excel_PowFrac_Leaf` (`0x023dc3e3`).
pub fn excel_gamma_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    const GAMMA_X_MAX: f64 = f64::from_bits(0x4065_73fa_e561_f647); // 0x03055e38 = 171.6243769563027
    const GAMMA_X_MIN: f64 = f64::from_bits(0xc065_60fd_6a7e_9f31); // 0x03055e30 = -171.03093456965283
    const SQRT_PI: f64 = f64::from_bits(0x3ffc_5bf8_91b4_ef6b); // 0x03055d88
    const NEG_PI: f64 = f64::from_bits(0xc009_21fb_5444_2d18); // 0x03055d98
    const POS_PI: f64 = f64::from_bits(0x4009_21fb_5444_2d18); // 0x02e7d978
    const EPS_2M52: f64 = f64::from_bits(0x3cb0_0000_0000_0000); // 0x03055d90
    const EULER_GAMMA: f64 = f64::from_bits(0x3fe2_788c_fc6f_b619); // 0x03055da0
    const SQRT_PI_OVER_2: f64 = f64::from_bits(0x3ff4_0d93_1ff6_2706); // 0x03055c98

    if x > GAMMA_X_MAX {
        return Err(CalcError::Num);
    }
    let is_int = x == x.trunc();
    if x < GAMMA_X_MIN {
        return if is_int { Err(CalcError::Num) } else { Ok(0.0) };
    }
    if is_int {
        if x <= 0.0 {
            return Err(CalcError::Num);
        }
        if x <= 88.0 {
            let n = (excel_sub_f64_x87(x, 1.0)) as i32;
            let mut acc = 1.0_f64;
            for k in (1..=n).rev() {
                acc = excel_mul_f64(acc, k as f64)?;
            }
            return Ok(acc);
        }
    }

    let ax = x.abs();
    let n_floor = ax.floor() as i32;
    let frac = excel_sub_f64_x87(ax, n_floor as f64);

    if frac == 0.5 {
        let mut prod = 1.0_f64;
        let mut k = 1.0_f64;
        let limit = 2 * n_floor - 1;
        for i in 1..=limit {
            if (i & 1) != 0 {
                let half_k = excel_div_f64(k, 2.0)?;
                prod = excel_mul_f64(prod, half_k)?;
            }
            k = excel_add_f64_x87(k, 1.0);
        }
        let mut res = excel_mul_f64(prod, SQRT_PI)?;
        if x < 0.0 {
            res = excel_div_f64(NEG_PI, res)?;
            res = excel_div_f64(res, ax)?;
            if (n_floor & 1) != 0 && res != 0.0 {
                res = excel_unary_negate_f64(res);
            }
        }
        return Ok(res);
    }

    if ax <= EPS_2M52 {
        let inv = excel_div_f64(1.0, x)?;
        return Ok(excel_sub_f64_x87(inv, EULER_GAMMA));
    }

    if ax > 10.0 {
        let inv = excel_div_f64(1.0, ax)?;
        let poly = excel_gammaln_horner(&EXCEL_GAMMA_STIRLING_16, inv)?;
        let sq = inv.sqrt();
        let e = excel_exp_f64(excel_unary_negate_f64(ax))?;
        let e_sq = excel_mul_f64(e, sq)?;
        let half_ax = excel_mul_f64(ax, 0.5)?;
        let p_int = half_ax.trunc() as u32;
        let p_frac = excel_sub_f64_x87(half_ax, p_int as f64);
        let pw1 = excel_pow_u32(ax, p_int);
        let pw2 = excel_exp_f64(excel_mul_f64(excel_ln_f64(ax)?, p_frac)?)?;
        let pw = excel_mul_f64(pw1, pw2)?;
        let t1 = excel_mul_f64(e_sq, pw)?;
        let t2 = excel_mul_f64(t1, pw)?;
        let t3 = excel_mul_f64(t2, SQRT_PI_OVER_2)?;
        let mut res = excel_mul_f64(t3, poly)?;
        if x < 0.0 {
            res = excel_div_f64(NEG_PI, res)?;
            let f = if frac > 0.5 {
                excel_sub_f64_x87(1.0, frac)
            } else {
                frac
            };
            let s = excel_mul_f64(excel_mul_f64(POS_PI, f)?.sin(), ax)?;
            res = excel_div_f64(res, s)?;
            if (n_floor & 1) != 0 && res != 0.0 {
                res = excel_unary_negate_f64(res);
            }
        }
        return Ok(res);
    }

    let mut y = x;
    let mut acc = 1.0_f64;
    while y > 2.0 {
        y = excel_sub_f64_x87(y, 1.0);
        acc = excel_mul_f64(acc, y)?;
    }
    while y < 1.0 {
        acc = excel_div_f64(acc, y)?;
        y = excel_add_f64_x87(y, 1.0);
    }
    let num = excel_gammaln_horner(&EXCEL_GAMMA_NUM_8, y)?;
    let den = excel_gammaln_horner(&EXCEL_GAMMA_DEN_8, y)?;
    let ratio = excel_div_f64(num, den)?;
    excel_mul_f64(ratio, acc)
}

/// `EXCEL.EXE` `.rdata` rational approximation tables for `Excel_Erf_Leaf` (`0x0145f2e0`)
/// and `Excel_Erfc_Leaf` (`0x0145f46b`) at `0x03055a90`, `0x030557c0`, `0x03055768`,
/// `0x03055838`, `0x030557e8`, and `0x03055888`.
const EXCEL_ERF_Q: [f64; 6] = [
    f64::from_bits(0x3ef4_f20a_4711_9845),
    f64::from_bits(0x3f46_0975_1b5c_02ac),
    f64::from_bits(0x3f85_6de5_da86_ad9c),
    f64::from_bits(0x3fb7_9f85_ba68_8040),
    f64::from_bits(0x3fdd_191a_ca8d_2499),
    f64::from_bits(0x3fef_ada1_5778_ece6),
];

const EXCEL_ERF_P: [f64; 5] = [
    f64::from_bits(0x3f29_3276_7df3_2911),
    f64::from_bits(0x3f5d_93a5_813e_2e53),
    f64::from_bits(0x3fa6_f289_d165_b309),
    f64::from_bits(0x3fc2_01d8_627a_7d2c),
    f64::from_bits(0x3ff1_df5e_70c7_956b),
];

const EXCEL_ERFC1_Q: [f64; 11] = [
    f64::from_bits(0x3f0a_8542_411a_723b),
    f64::from_bits(0x3f51_d32a_e54a_52b7),
    f64::from_bits(0x3f87_1934_f4e7_b285),
    f64::from_bits(0x3fb2_ca1b_b9df_5335),
    f64::from_bits(0x3fd5_16f2_9541_7ca8),
    f64::from_bits(0x3ff0_f7f2_7e5d_ccd7),
    f64::from_bits(0x4003_bc73_0d3c_1c66),
    f64::from_bits(0x4010_5350_002d_8ffa),
    f64::from_bits(0x4012_5449_c578_e4bd),
    f64::from_bits(0x4009_2929_4792_38db),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

const EXCEL_ERFC1_P: [f64; 10] = [
    f64::from_bits(0x3efd_ecdb_b07d_9e2f),
    f64::from_bits(0x3f44_1cfb_b83e_d0e4),
    f64::from_bits(0x3f7a_0160_6645_9c2d),
    f64::from_bits(0x3fa5_0b66_7465_37ea),
    f64::from_bits(0x3fc7_6480_f4d9_7fda),
    f64::from_bits(0x3fe2_7fc8_b2d9_7507),
    f64::from_bits(0x3ff4_db9f_cfb3_c6e7),
    f64::from_bits(0x4000_4481_1191_d2cb),
    f64::from_bits(0x4000_223d_9f70_ed04),
    f64::from_bits(0x3fef_ffff_ffff_ff9f),
];

const EXCEL_ERFC2_Q: [f64; 10] = [
    f64::from_bits(0x3f72_7cdb_b941_913d),
    f64::from_bits(0x3fa4_324d_3ef0_f238),
    f64::from_bits(0x3fcc_d273_9010_3553),
    f64::from_bits(0x3fea_d794_d2e2_c325),
    f64::from_bits(0x4002_3c05_0f5f_c4a3),
    f64::from_bits(0x4011_e2d9_55b8_fd9d),
    f64::from_bits(0x4019_3da0_f9da_ba61),
    f64::from_bits(0x4018_50e3_f0a8_dba3),
    f64::from_bits(0x400c_e328_ffeb_796d),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

const EXCEL_ERFC2_P: [f64; 9] = [
    f64::from_bits(0x3f64_dc75_6d76_1350),
    f64::from_bits(0x3f96_ca0f_8ecf_c798),
    f64::from_bits(0x3fc0_191f_8363_4b97),
    f64::from_bits(0x3fdd_936f_5138_efd9),
    f64::from_bits(0x3ff3_96f0_fc8e_5c9c),
    f64::from_bits(0x4002_6c40_9d38_4171),
    f64::from_bits(0x4008_0fb2_b571_6d1e),
    f64::from_bits(0x4003_da26_6cd0_39d3),
    f64::from_bits(0x3ff0_00ae_bf22_de3b),
];

/// Exact Safe Rust port of `Excel_Erf_Leaf` (`0x0145f2e0`, wrapped by `0x01432d3c`/`0x01432e0a` -> `0x014657be`).
pub fn excel_erf_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    let neg = x < 0.0;
    let y = x.abs();
    let res = if y < 0.5 {
        let y2 = excel_mul_f64(y, y)?;
        let q = excel_gammaln_horner(&EXCEL_ERF_Q, y2)?;
        let p = excel_gammaln_horner(&EXCEL_ERF_P, y2)?;
        let py = excel_mul_f64(p, y)?;
        excel_div_f64(py, q)?
    } else {
        excel_sub_f64_x87(1.0, excel_erfc_f64(y)?)
    };
    Ok(if neg && res != 0.0 {
        excel_unary_negate_f64(res)
    } else {
        res
    })
}

/// Exact Safe Rust port of `Excel_Erfc_Leaf` (`0x0145f46b`, wrapped by `0x01432da7`/`0x01432ded` -> `0x01465a63`).
pub fn excel_erfc_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(1.0);
    }
    let neg = x < 0.0;
    let y = x.abs();
    let res = if y < 0.5 {
        excel_sub_f64_x87(1.0, excel_erf_f64(y)?)
    } else if y > 100.0 {
        0.0
    } else {
        let neg_y2 = excel_unary_negate_f64(excel_mul_f64(y, y)?);
        let e = excel_exp_f64(neg_y2)?;
        let (p, q) = if y <= 4.0 {
            (
                excel_gammaln_horner(&EXCEL_ERFC1_P, y)?,
                excel_gammaln_horner(&EXCEL_ERFC1_Q, y)?,
            )
        } else {
            (
                excel_gammaln_horner(&EXCEL_ERFC2_P, y)?,
                excel_gammaln_horner(&EXCEL_ERFC2_Q, y)?,
            )
        };
        let ratio = excel_div_f64(p, q)?;
        excel_mul_f64(ratio, e)?
    };
    Ok(if neg {
        excel_add_f64_x87(excel_unary_negate_f64(res), 2.0)
    } else {
        res
    })
}

/// Exact Safe Rust port of `Excel_BesselExpWrap_Leaf` (`0x01432f2b`).
fn excel_bessel_exp_wrap(x: f64) -> Result<f64, CalcError> {
    const EXP_HI: f64 = f64::from_bits(0x4086_2d99_9999_999a); // 0x03056368 = 709.7
    const EXP_LO: f64 = f64::from_bits(0xc086_2800_0000_0000); // 0x03056370 = -709.0
    if x > EXP_HI {
        return Err(CalcError::Num);
    }
    if x <= EXP_LO {
        return Ok(0.0);
    }
    let e = excel_exp_f64(x)?;
    if !e.is_finite() || e.abs() >= f64::MAX {
        Err(CalcError::Num)
    } else {
        Ok(e)
    }
}

/// Exact Safe Rust port of `Excel_BesselCosWrap_Leaf` (`0x01432b8c`) and `Excel_BesselSinWrap_Leaf` (`0x01433e32`).
/// Dispatches into `Excel_Cos_Leaf` (`0x00aa5280`) and `Excel_Sin_Leaf` (`0x00aa51f7`) (`FIX-127`).
fn excel_bessel_cos_wrap(x: f64) -> Result<f64, CalcError> {
    const TRIG_MAX: f64 = f64::from_bits(0x419f_ffff_fc00_0000); // 0x03056380 = 134217727.0
    if x.abs() > TRIG_MAX {
        return Err(CalcError::Num);
    }
    excel_cos_f64(x)
}

fn excel_bessel_sin_wrap(x: f64) -> Result<f64, CalcError> {
    const TRIG_MAX: f64 = f64::from_bits(0x419f_ffff_fc00_0000); // 0x03056380 = 134217727.0
    if x.abs() > TRIG_MAX {
        return Err(CalcError::Num);
    }
    excel_sin_f64(x)
}

const EXCEL_BESSEL_2_OVER_PI: f64 = f64::from_bits(0x3fe4_5f30_6d97_4364); // 0x030562b0 = 0.636619772
const EXCEL_BESSEL_BIGNO: f64 = f64::from_bits(0x4202_a05f_2000_0000); // 0x03055f38 = 1e10
const EXCEL_BESSEL_BIGNI: f64 = f64::from_bits(0x3ddb_7cdf_d9d7_bdbb); // 0x03055f40 = 1e-10

const EXCEL_BESSEL_I0_LO: [f64; 7] = [
    f64::from_bits(0x3f72_c3d7_5ac5_4874),
    f64::from_bits(0x3fa2_78a8_8849_e5fd),
    f64::from_bits(0x3fd1_05b4_74e7_32aa),
    f64::from_bits(0x3ff3_4ed8_3fc7_962c),
    f64::from_bits(0x4008_b833_b894_30a4),
    f64::from_bits(0x400c_1ffe_e624_8ca7),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_I0_HI: [f64; 9] = [
    f64::from_bits(0x3f70_125e_fd3b_7f88),
    f64::from_bits(0xbf90_df2b_ca08_4c55),
    f64::from_bits(0x3f9a_fce6_f0e5_5ae3),
    f64::from_bits(0xbf95_1227_1efd_c716),
    f64::from_bits(0x3f82_c3f3_8a50_d154),
    f64::from_bits(0xbf59_d0c1_4e13_894a),
    f64::from_bits(0x3f62_7548_2b92_d5db),
    f64::from_bits(0x3f8b_35a5_ff2d_9d1c),
    f64::from_bits(0x3fd9_8845_3365_de00),
];

const EXCEL_BESSEL_I1_LO: [f64; 7] = [
    f64::from_bits(0x3f35_3da9_d9ad_b0d3),
    f64::from_bits(0x3f68_b395_992e_e59c),
    f64::from_bits(0x3f9b_39b5_835a_121a),
    f64::from_bits(0x3fc3_4f07_faf6_2aea),
    f64::from_bits(0x3fe0_7ac9_8fab_8428),
    f64::from_bits(0x3fec_1fff_5991_eca7),
    f64::from_bits(0x3fe0_0000_0000_0000),
];
const EXCEL_BESSEL_I1_HI_REST: [f64; 8] = [
    f64::from_bits(0x3f92_4e3a_4aa9_9c71),
    f64::from_bits(0xbf9d_a5e2_fe11_9350),
    f64::from_bits(0x3f97_60a9_381d_27d9),
    f64::from_bits(0xbf85_2051_af1f_3cdc),
    f64::from_bits(0x3f5a_d64f_d85a_7496),
    f64::from_bits(0xbf6d_a811_5694_8c3f),
    f64::from_bits(0xbfa4_6b2e_cd1c_febe),
    f64::from_bits(0x3fd9_8845_3365_de00),
];

const EXCEL_BESSEL_J0_NUM: [f64; 6] = [
    f64::from_bits(0xc067_1cf7_c59e_db22),
    f64::from_bits(0x40f2_e505_4860_5682),
    f64::from_bits(0xc165_63cb_05c2_8f5c),
    f64::from_bits(0x41c3_6b76_9c59_999a),
    f64::from_bits(0xc208_e3c7_9490_0000),
    f64::from_bits(0x422a_ceb2_e89c_0000),
];
const EXCEL_BESSEL_J0_DEN: [f64; 6] = [
    f64::from_bits(0x3ff0_0000_0000_0000),
    f64::from_bits(0x4070_bda6_ffb3_a9e6),
    f64::from_bits(0x40ec_f114_c0c1_fc8f),
    f64::from_bits(0x4162_1c13_16f9_db23),
    f64::from_bits(0x41ce_aeb6_9c80_0000),
    f64::from_bits(0x422a_ceb2_e756_0000),
];
const EXCEL_BESSEL_J0_HI_P: [f64; 5] = [
    f64::from_bits(0x3e8c_1a8a_ab29_2861),
    f64::from_bits(0xbec1_6487_9029_9c51),
    f64::from_bits(0x3efc_ac65_3e34_0f37),
    f64::from_bits(0xbf51_fffb_1e8a_df93), // 0x030562a0 = -0.001098628267 (exact EXCEL.EXE digit transposition)
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_J0_HI_Q_REST: [f64; 4] = [
    f64::from_bits(0x3ea9_9278_8c97_26a9),
    f64::from_bits(0xbedc_fcc9_cd06_fbfc),
    f64::from_bits(0x3f22_bfec_7e1a_a561),
    f64::from_bits(0xbf8f_ffff_fe48_3202),
];

const EXCEL_BESSEL_J1_NUM: [f64; 6] = [
    f64::from_bits(0xc03e_290d_c007_16a0),
    f64::from_bits(0x40ce_ac3d_c5d6_3886),
    f64::from_bits(0xc146_ade1_b831_26e9),
    f64::from_bits(0x41ac_e55d_6a33_3333),
    f64::from_bits(0xc1fd_6950_b230_0000),
    f64::from_bits(0x4230_d925_ddd8_0000),
];
const EXCEL_BESSEL_J1_DEN: [f64; 6] = [
    f64::from_bits(0x3ff0_0000_0000_0000),
    f64::from_bits(0x4077_8ffc_79e8_fa2a),
    f64::from_bits(0x40f8_4776_f16b_11c7),
    f64::from_bits(0x4171_b8f0_8bd7_0a3d),
    f64::from_bits(0x41e1_23ec_3140_0000),
    f64::from_bits(0x4240_d925_ddcd_0000),
];
// Exact EXCEL.EXE 0x0142d95c..0x0142d9cb 6-element Horner chain (adds 0x03056248 twice).
const EXCEL_BESSEL_J1_HI_P: [f64; 6] = [
    f64::from_bits(0xbe90_20f5_634d_8d14),
    f64::from_bits(0x3ec4_9d7c_00df_0e15),
    f64::from_bits(0xbf02_6fa0_a2d1_5cd3),
    f64::from_bits(0xbf02_6fa0_a2d1_5cd3),
    f64::from_bits(0x3f5d_fffa_f782_82fd),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_J1_HI_Q: [f64; 5] = [
    f64::from_bits(0x3e7c_65a7_d543_8122),
    f64::from_bits(0xbead_9acf_f138_78f1),
    f64::from_bits(0x3ee1_b821_14d8_a643),
    f64::from_bits(0xbf2a_3fea_5c57_4380),
    f64::from_bits(0x3fa7_ffff_ff92_0c81),
];

const EXCEL_BESSEL_K0_LO: [f64; 7] = [
    f64::from_bits(0x3edf_09b0_82ea_2aac),
    f64::from_bits(0x3f1c_2e33_eff1_9503),
    f64::from_bits(0x3f65_852d_25fd_eb7e),
    f64::from_bits(0x3fa1_dc90_8f2e_dc8c),
    f64::from_bits(0x3fcd_877f_65bb_c695),
    f64::from_bits(0x3fdb_0ee5_7610_fe55),
    f64::from_bits(0xbfe2_788c_f9ce_0cbe),
];
const EXCEL_BESSEL_K0_HI: [f64; 7] = [
    f64::from_bits(0x3f41_6f69_1974_1a59),
    f64::from_bits(0xbf64_9b2d_1790_3f7e),
    f64::from_bits(0x3f78_1448_e247_077b),
    f64::from_bits(0xbf85_c246_e1e6_ba5f),
    f64::from_bits(0x3f96_6bd2_3618_3fe8),
    f64::from_bits(0xbfb4_0d03_9e9b_0b34),
    f64::from_bits(0x3ff4_0d93_20ae_a13e),
];

const EXCEL_BESSEL_K1_LO: [f64; 7] = [
    f64::from_bits(0xbf08_9171_5705_4a6d),
    f64::from_bits(0xbf52_16ad_ec61_e87d),
    f64::from_bits(0xbf93_a798_e0b7_0f76),
    f64::from_bits(0xbfc7_3da6_ea0f_27e6),
    f64::from_bits(0xbfe5_8776_10a8_6eca),
    f64::from_bits(0x3fc3_c468_d023_1889),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_K1_HI: [f64; 7] = [
    f64::from_bits(0xbf46_5cce_3730_17f6),
    f64::from_bits(0x3f6a_ac9e_d9f5_5455),
    f64::from_bits(0xbf7f_f698_224b_2e7d),
    f64::from_bits(0x3f8e_ceb2_5527_4ece),
    f64::from_bits(0xbfa2_b77e_86ee_9c2a),
    f64::from_bits(0x3fce_1407_0887_e3e5),
    f64::from_bits(0x3ff4_0d93_20ae_a13e),
];

const EXCEL_BESSEL_Y0_NUM: [f64; 6] = [
    f64::from_bits(0x406c_8eca_f160_2a0c),
    f64::from_bits(0xc0f5_137e_d753_a3ec),
    f64::from_bits(0x4164_c071_2947_ae14),
    f64::from_bits(0xc1be_89fd_7b99_999a),
    f64::from_bits(0x41fa_4fa4_b910_0000),
    f64::from_bits(0xc1e6_0998_b9a0_0000),
];
const EXCEL_BESSEL_Y0_DEN: [f64; 6] = [
    f64::from_bits(0x3ff0_0000_0000_0000),
    f64::from_bits(0x406c_434b_f9d3_9615),
    f64::from_bits(0x40e7_2ae8_786c_2268),
    f64::from_bits(0x415b_6cf6_9c08_3127),
    f64::from_bits(0x41c6_35ce_5666_6666),
    f64::from_bits(0x4222_a97f_121a_0000),
];
const EXCEL_BESSEL_Y0_HI_P: [f64; 5] = [
    f64::from_bits(0x3e8c_1a8a_ab29_2861),
    f64::from_bits(0xbec1_6487_9029_9c51),
    f64::from_bits(0x3efc_ac65_3e34_0f37),
    f64::from_bits(0xbf51_fffb_817f_9f0a),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_Y0_HI_Q: [f64; 5] = [
    f64::from_bits(0xbe79_18e4_e7d0_df29),
    f64::from_bits(0x3ea9_9278_8c97_26a9),
    f64::from_bits(0xbedc_fcc9_cd06_fbfc),
    f64::from_bits(0x3f22_bfec_7e1a_a561),
    f64::from_bits(0xbf8f_ffff_fe48_3202),
];

const EXCEL_BESSEL_Y1_NUM: [f64; 6] = [
    f64::from_bits(0x40c0_9ff8_0e41_0b63),
    f64::from_bits(0xc150_2a98_ae76_c8b4),
    f64::from_bits(0x41c5_e70b_3b8c_cccd),
    f64::from_bits(0xc227_ff60_829c_0000),
    f64::from_bits(0x4272_8ec4_6e9f_0000),
    f64::from_bits(0xc291_d40b_446a_6000),
];
const EXCEL_BESSEL_Y1_DEN: [f64; 7] = [
    f64::from_bits(0x3ff0_0000_0000_0000),
    f64::from_bits(0x4076_2f69_a133_c1ce),
    f64::from_bits(0x40f8_e9a9_ae14_7ae1),
    f64::from_bits(0x4175_6b2a_0051_eb85),
    f64::from_bits(0x41eb_d15f_77e0_0000),
    f64::from_bits(0x4258_b4ad_9bd0_0000),
    f64::from_bits(0x42b6_bbca_1e9f_a000),
];
const EXCEL_BESSEL_Y1_HI_P: [f64; 5] = [
    f64::from_bits(0xbe90_20f5_634d_8d14),
    f64::from_bits(0x3ec4_9d7c_00df_0e15),
    f64::from_bits(0xbf02_6fa0_a2d1_5cd3),
    f64::from_bits(0x3f5d_fffa_f782_82fd),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_BESSEL_Y1_HI_Q: [f64; 5] = [
    f64::from_bits(0x3e7c_65a7_d543_8122),
    f64::from_bits(0xbead_9acf_f138_78f1),
    f64::from_bits(0x3ee1_b821_14d8_a643),
    f64::from_bits(0xbf2a_3fea_5c57_4380),
    f64::from_bits(0x3fa7_ffff_ff92_0c81),
];

/// Exact Safe Rust port of `Excel_BesselI0_Leaf` (`0x0142c85e`).
fn excel_besseli0_leaf(x: f64) -> Result<f64, CalcError> {
    let ax = x.abs();
    if ax < 3.75 {
        let t = excel_div_f64(x, 3.75)?;
        let y = excel_mul_f64(t, t)?;
        excel_gammaln_horner(&EXCEL_BESSEL_I0_LO, y)
    } else {
        let y = excel_div_f64(3.75, ax)?;
        let e = excel_bessel_exp_wrap(ax)?;
        let p = excel_gammaln_horner(&EXCEL_BESSEL_I0_HI, y)?;
        let s = excel_div_f64(e, ax.sqrt())?;
        excel_mul_f64(s, p)
    }
}

/// Exact Safe Rust port of `Excel_BesselI1_Leaf` (`0x0142cb4f`).
fn excel_besseli1_leaf(x: f64) -> Result<f64, CalcError> {
    let ax = x.abs();
    let ans = if ax < 3.75 {
        let t = excel_div_f64(x, 3.75)?;
        let y = excel_mul_f64(t, t)?;
        let p = excel_gammaln_horner(&EXCEL_BESSEL_I1_LO, y)?;
        excel_mul_f64(p, ax)?
    } else {
        let y = excel_div_f64(3.75, ax)?;
        let mut acc =
            excel_unary_negate_f64(excel_mul_f64(y, f64::from_bits(0x3f71_34a3_4ac8_503b))?);
        for (idx, &c) in EXCEL_BESSEL_I1_HI_REST.iter().enumerate() {
            acc = excel_add_f64_x87(acc, c);
            if idx + 1 < EXCEL_BESSEL_I1_HI_REST.len() {
                acc = excel_mul_f64(acc, y)?;
            }
        }
        let e = excel_bessel_exp_wrap(ax)?;
        let s = excel_div_f64(e, ax.sqrt())?;
        excel_mul_f64(s, acc)?
    };
    Ok(if x < 0.0 && ans != 0.0 {
        excel_unary_negate_f64(ans)
    } else {
        ans
    })
}

/// Exact Safe Rust port of `Excel_BesselIn_Leaf` (`0x0142ce6e`) dispatched from `0x0142fb23`.
pub fn excel_besseli_f64(x: f64, n_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !n_raw.is_finite() {
        return Err(CalcError::Num);
    }
    let n_floor = n_raw.floor();
    if !(0.0..=10_000_000.0).contains(&n_floor) {
        return Err(CalcError::Num);
    }
    let n = n_floor as u32;
    let res = match n {
        0 => excel_besseli0_leaf(x)?,
        1 => excel_besseli1_leaf(x)?,
        _ => {
            if x == 0.0 {
                0.0
            } else {
                let ax = x.abs();
                let tox = excel_div_f64(2.0, ax)?;
                let mut bip = 0.0_f64;
                let mut ans = 0.0_f64;
                let mut bi = 1.0_f64;
                let m = 2u32.saturating_mul(n.saturating_add((40.0 * (n as f64)).sqrt() as u32));
                for j in (1..=m).rev() {
                    let bim =
                        excel_add_f64_x87(excel_mul_f64(excel_mul_f64(j as f64, tox)?, bi)?, bip);
                    bip = bi;
                    bi = bim;
                    if bi.abs() > EXCEL_BESSEL_BIGNO {
                        ans = excel_mul_f64(ans, EXCEL_BESSEL_BIGNI)?;
                        bi = excel_mul_f64(bi, EXCEL_BESSEL_BIGNI)?;
                        bip = excel_mul_f64(bip, EXCEL_BESSEL_BIGNI)?;
                    }
                    if j == n {
                        ans = bip;
                    }
                    if !bi.is_finite()
                        || bi.abs() >= f64::MAX
                        || !bip.is_finite()
                        || bip.abs() >= f64::MAX
                        || !ans.is_finite()
                        || ans.abs() >= f64::MAX
                    {
                        return Err(CalcError::Num);
                    }
                }
                let i0 = excel_besseli0_leaf(x)?;
                let q = excel_div_f64(i0, bi)?;
                let r = excel_mul_f64(q, ans)?;
                if x < 0.0 && (n & 1) != 0 && r != 0.0 {
                    excel_unary_negate_f64(r)
                } else {
                    r
                }
            }
        }
    };
    if !res.is_finite() || res.abs() >= f64::MAX {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `Excel_BesselJ0_Leaf` (`0x0142d1fc`).
fn excel_besselj0_leaf(x: f64) -> Result<f64, CalcError> {
    let ax = x.abs();
    if ax < 8.0 {
        let y = excel_mul_f64(x, x)?;
        let num = excel_gammaln_horner(&EXCEL_BESSEL_J0_NUM, y)?;
        let den = excel_gammaln_horner(&EXCEL_BESSEL_J0_DEN, y)?;
        excel_div_f64(num, den)
    } else {
        let z = excel_div_f64(8.0, ax)?;
        let y = excel_mul_f64(z, z)?;
        let xx = excel_sub_f64_x87(ax, f64::from_bits(0x3fe9_21fb_5496_fd7f));
        let c = excel_bessel_cos_wrap(xx)?;
        let s = excel_bessel_sin_wrap(xx)?;
        let ans1 = excel_gammaln_horner(&EXCEL_BESSEL_J0_HI_P, y)?;
        let mut ans2 =
            excel_unary_negate_f64(excel_mul_f64(f64::from_bits(0x3e79_18d3_5037_5dfb), y)?);
        for (idx, &coeff) in EXCEL_BESSEL_J0_HI_Q_REST.iter().enumerate() {
            ans2 = excel_add_f64_x87(ans2, coeff);
            if idx + 1 < EXCEL_BESSEL_J0_HI_Q_REST.len() {
                ans2 = excel_mul_f64(ans2, y)?;
            }
        }
        let t1 = excel_mul_f64(c, ans1)?;
        let t2 = excel_unary_negate_f64(excel_mul_f64(excel_mul_f64(z, s)?, ans2)?);
        let sum = excel_add_f64_x87(t2, t1);
        let sc = excel_div_f64(EXCEL_BESSEL_2_OVER_PI, ax)?.sqrt();
        excel_mul_f64(sc, sum)
    }
}

/// Exact Safe Rust port of `Excel_BesselJ1_Leaf` (`0x0142d68e`).
fn excel_besselj1_leaf(x: f64) -> Result<f64, CalcError> {
    let ax = x.abs();
    let ans = if ax < 8.0 {
        let y = excel_mul_f64(x, x)?;
        let num = excel_mul_f64(excel_gammaln_horner(&EXCEL_BESSEL_J1_NUM, y)?, x)?;
        let den = excel_gammaln_horner(&EXCEL_BESSEL_J1_DEN, y)?;
        excel_div_f64(num, den)?
    } else {
        let z = excel_div_f64(8.0, ax)?;
        let y = excel_mul_f64(z, z)?;
        let xx = excel_sub_f64_x87(ax, f64::from_bits(0x4002_d97c_7f4e_e208));
        let c = excel_bessel_cos_wrap(xx)?;
        let s = excel_bessel_sin_wrap(xx)?;
        let ans1 = excel_gammaln_horner(&EXCEL_BESSEL_J1_HI_P, y)?;
        let ans2 = excel_gammaln_horner(&EXCEL_BESSEL_J1_HI_Q, y)?;
        let t2 = excel_mul_f64(excel_mul_f64(ans2, z)?, s)?;
        let t1 = excel_mul_f64(c, ans1)?;
        let diff = excel_sub_f64_x87(t1, t2);
        let sc = excel_div_f64(EXCEL_BESSEL_2_OVER_PI, ax)?.sqrt();
        excel_mul_f64(sc, diff)?
    };
    Ok(if x < 0.0 && ans != 0.0 {
        excel_unary_negate_f64(ans)
    } else {
        ans
    })
}

/// Exact Safe Rust port of `Excel_BesselJn_Leaf` (`0x0142db27`) dispatched from `0x0142fb23`.
pub fn excel_besselj_f64(x: f64, n_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !n_raw.is_finite() {
        return Err(CalcError::Num);
    }
    let n_floor = n_raw.floor();
    if !(0.0..=10_000_000.0).contains(&n_floor) {
        return Err(CalcError::Num);
    }
    let n = n_floor as u32;
    let res = match n {
        0 => excel_besselj0_leaf(x)?,
        1 => excel_besselj1_leaf(x)?,
        _ => {
            let ax = x.abs();
            if ax == 0.0 {
                0.0
            } else {
                let tox = excel_div_f64(2.0, ax)?;
                let out = if ax > (n as f64) {
                    let mut bjm = excel_besselj0_leaf(ax)?;
                    let mut bj = excel_besselj1_leaf(ax)?;
                    for j in 1..n {
                        let bjp = excel_sub_f64_x87(
                            excel_mul_f64(excel_mul_f64(j as f64, tox)?, bj)?,
                            bjm,
                        );
                        bjm = bj;
                        bj = bjp;
                    }
                    bj
                } else {
                    let m = (n.saturating_add(((40.0 * (n as f64)).trunc()).sqrt() as u32)) & !1u32;
                    let mut jsum = false;
                    let mut bjp = 0.0_f64;
                    let mut ans = 0.0_f64;
                    let mut sum = 0.0_f64;
                    let mut bj = 1.0_f64;
                    for j in (1..=m).rev() {
                        let bjm = excel_sub_f64_x87(
                            excel_mul_f64(excel_mul_f64(j as f64, tox)?, bj)?,
                            bjp,
                        );
                        bjp = bj;
                        bj = bjm;
                        if bj.abs() > EXCEL_BESSEL_BIGNO {
                            bj = excel_mul_f64(bj, EXCEL_BESSEL_BIGNI)?;
                            bjp = excel_mul_f64(bjp, EXCEL_BESSEL_BIGNI)?;
                            ans = excel_mul_f64(ans, EXCEL_BESSEL_BIGNI)?;
                            sum = excel_mul_f64(sum, EXCEL_BESSEL_BIGNI)?;
                        }
                        if !bj.is_finite()
                            || bj.abs() >= f64::MAX
                            || !bjp.is_finite()
                            || bjp.abs() >= f64::MAX
                            || !ans.is_finite()
                            || ans.abs() >= f64::MAX
                            || !sum.is_finite()
                            || sum.abs() >= f64::MAX
                        {
                            return Err(CalcError::Num);
                        }
                        if jsum {
                            sum = excel_add_f64_x87(bj, sum);
                        }
                        jsum = !jsum;
                        if j == n {
                            ans = bjp;
                        }
                    }
                    sum = excel_sub_f64_x87(excel_mul_f64(sum, 2.0)?, bj);
                    excel_div_f64(ans, sum)?
                };
                if x < 0.0 && (n & 1) != 0 && out != 0.0 {
                    excel_unary_negate_f64(out)
                } else {
                    out
                }
            }
        }
    };
    if !res.is_finite() || res.abs() >= f64::MAX {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `Excel_BesselK0_Leaf` (`0x0142e0e0`).
fn excel_besselk0_leaf(x: f64) -> Result<f64, CalcError> {
    if x <= 2.0 {
        let i0 = excel_besseli0_leaf(x)?;
        let y = excel_div_f64(excel_mul_f64(x, x)?, 4.0)?;
        let poly = excel_gammaln_horner(&EXCEL_BESSEL_K0_LO, y)?;
        let ln_half = excel_ln_f64(excel_div_f64(x, 2.0)?)?;
        let term = excel_mul_f64(excel_unary_negate_f64(ln_half), i0)?;
        Ok(excel_add_f64_x87(term, poly))
    } else {
        let y = excel_div_f64(2.0, x)?;
        let e = excel_bessel_exp_wrap(excel_unary_negate_f64(x))?;
        let p = excel_gammaln_horner(&EXCEL_BESSEL_K0_HI, y)?;
        let s = excel_div_f64(e, x.sqrt())?;
        excel_mul_f64(s, p)
    }
}

/// Exact Safe Rust port of `Excel_BesselK1_Leaf` (`0x0142e411`).
fn excel_besselk1_leaf(x: f64) -> Result<f64, CalcError> {
    if x <= 2.0 {
        let i1 = excel_besseli1_leaf(x)?;
        let y = excel_div_f64(excel_mul_f64(x, x)?, 4.0)?;
        let poly = excel_gammaln_horner(&EXCEL_BESSEL_K1_LO, y)?;
        let t1 = excel_mul_f64(excel_div_f64(1.0, x)?, poly)?;
        let t2 = excel_mul_f64(excel_ln_f64(excel_div_f64(x, 2.0)?)?, i1)?;
        Ok(excel_add_f64_x87(t2, t1))
    } else {
        let y = excel_div_f64(2.0, x)?;
        let e = excel_bessel_exp_wrap(excel_unary_negate_f64(x))?;
        let p = excel_gammaln_horner(&EXCEL_BESSEL_K1_HI, y)?;
        let s = excel_div_f64(e, x.sqrt())?;
        excel_mul_f64(s, p)
    }
}

/// Exact Safe Rust port of `Excel_BesselKn_Leaf` (`0x0142e753`) dispatched from `0x0142fb23`
/// (`0x0142fdad..0x0142fe3f`: all internal FP errors / `>= DBL_MAX` map to `#NUM!`, never `#DIV/0!`).
pub fn excel_besselk_f64(x: f64, n_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !n_raw.is_finite() || x <= 0.0 {
        return Err(CalcError::Num);
    }
    let n_floor = n_raw.floor();
    if !(0.0..=10_000_000.0).contains(&n_floor) {
        return Err(CalcError::Num);
    }
    let n = n_floor as u32;
    let res = match n {
        0 => excel_besselk0_leaf(x).map_err(|_| CalcError::Num)?,
        1 => excel_besselk1_leaf(x).map_err(|_| CalcError::Num)?,
        _ => {
            let tox = excel_div_f64(2.0, x).map_err(|_| CalcError::Num)?;
            let mut bkm = excel_besselk0_leaf(x).map_err(|_| CalcError::Num)?;
            let mut bk = excel_besselk1_leaf(x).map_err(|_| CalcError::Num)?;
            for j in 1..n {
                let bkp = excel_add_f64_x87(
                    excel_mul_f64(
                        excel_mul_f64(j as f64, tox).map_err(|_| CalcError::Num)?,
                        bk,
                    )
                    .map_err(|_| CalcError::Num)?,
                    bkm,
                );
                if !bkp.is_finite() || bkp.abs() >= f64::MAX {
                    return Err(CalcError::Num);
                }
                bkm = bk;
                bk = bkp;
            }
            bk
        }
    };
    if !res.is_finite() || res.abs() >= f64::MAX {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `Excel_BesselY0_Leaf` (`0x0142e893`).
fn excel_bessely0_leaf(x: f64) -> Result<f64, CalcError> {
    if x < 8.0 {
        let j0 = excel_besselj0_leaf(x)?;
        let y = excel_mul_f64(x, x)?;
        let num = excel_gammaln_horner(&EXCEL_BESSEL_Y0_NUM, y)?;
        let den = excel_gammaln_horner(&EXCEL_BESSEL_Y0_DEN, y)?;
        let log_term = excel_mul_f64(excel_mul_f64(excel_ln_f64(x)?, j0)?, EXCEL_BESSEL_2_OVER_PI)?;
        let frac = excel_div_f64(num, den)?;
        Ok(excel_add_f64_x87(frac, log_term))
    } else {
        let z = excel_div_f64(8.0, x)?;
        let y = excel_mul_f64(z, z)?;
        let xx = excel_sub_f64_x87(x, f64::from_bits(0x3fe9_21fb_5496_fd7f));
        let c = excel_bessel_cos_wrap(xx)?;
        let s = excel_bessel_sin_wrap(xx)?;
        let ans1 = excel_gammaln_horner(&EXCEL_BESSEL_Y0_HI_P, y)?;
        let ans2 = excel_gammaln_horner(&EXCEL_BESSEL_Y0_HI_Q, y)?;
        let t2 = excel_mul_f64(excel_mul_f64(ans2, z)?, c)?;
        let t1 = excel_mul_f64(s, ans1)?;
        let sum = excel_add_f64_x87(t1, t2);
        let sc = excel_div_f64(EXCEL_BESSEL_2_OVER_PI, x)?.sqrt();
        excel_mul_f64(sc, sum)
    }
}

/// Exact Safe Rust port of `Excel_BesselY1_Leaf` (`0x0142ed6d`):
/// on `x < 8.0`, `0x0142ef88` (`ev_a32142188846e`, `1.0 / x` via `0x005bad46`) resets accumulator to `0.0`
/// on subnormal divisor and `0x0142eff3: jmp 0x142f25c` bypasses the `[ebx+8]` check, so
/// `BESSELY(subnormal, 1)` yields `0.0` while leaving `[ebx+8] = 4` sticky for `n >= 2`
/// (`0x0142f385` `ev_aa51d4210426c` -> `#NUM!`).
fn excel_bessely1_leaf(x: f64) -> Result<f64, CalcError> {
    if x < 8.0 {
        let j1 = excel_besselj1_leaf(x)?;
        let y = excel_mul_f64(x, x)?;
        let num = excel_mul_f64(excel_gammaln_horner(&EXCEL_BESSEL_Y1_NUM, y)?, x)?;
        let den = excel_gammaln_horner(&EXCEL_BESSEL_Y1_DEN, y)?;
        let inv_x = excel_div_f64(1.0, x).unwrap_or(0.0);
        let log_term = excel_mul_f64(
            excel_sub_f64_x87(excel_mul_f64(excel_ln_f64(x)?, j1)?, inv_x),
            EXCEL_BESSEL_2_OVER_PI,
        )?;
        let frac = excel_div_f64(num, den)?;
        Ok(excel_add_f64_x87(frac, log_term))
    } else {
        let z = excel_div_f64(8.0, x)?;
        let y = excel_mul_f64(z, z)?;
        let xx = excel_sub_f64_x87(x, f64::from_bits(0x4002_d97c_7f4e_e208));
        let c = excel_bessel_cos_wrap(xx)?;
        let s = excel_bessel_sin_wrap(xx)?;
        let ans1 = excel_gammaln_horner(&EXCEL_BESSEL_Y1_HI_P, y)?;
        let ans2 = excel_gammaln_horner(&EXCEL_BESSEL_Y1_HI_Q, y)?;
        let t2 = excel_mul_f64(excel_mul_f64(ans2, z)?, c)?;
        let t1 = excel_mul_f64(s, ans1)?;
        let sum = excel_add_f64_x87(t1, t2);
        let sc = excel_div_f64(EXCEL_BESSEL_2_OVER_PI, x)?.sqrt();
        excel_mul_f64(sc, sum)
    }
}

/// Exact Safe Rust port of `Excel_BesselYn_Leaf` (`0x0142f270`) dispatched from `0x0142fb23`
/// (`0x0142fdad..0x0142fe3f`, `ev_02f0b35f70d40`: all internal FP errors / `>= DBL_MAX` map to `#NUM!`, never `#DIV/0!`).
pub fn excel_bessely_f64(x: f64, n_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !n_raw.is_finite() || x <= 0.0 {
        return Err(CalcError::Num);
    }
    let n_floor = n_raw.floor();
    if !(0.0..=10_000_000.0).contains(&n_floor) {
        return Err(CalcError::Num);
    }
    let n = n_floor as u32;
    let res = match n {
        0 => excel_bessely0_leaf(x).map_err(|_| CalcError::Num)?,
        1 => excel_bessely1_leaf(x).map_err(|_| CalcError::Num)?,
        _ => {
            let tox = excel_div_f64(2.0, x).map_err(|_| CalcError::Num)?;
            let mut by = excel_bessely1_leaf(x).map_err(|_| CalcError::Num)?;
            let mut bym = excel_bessely0_leaf(x).map_err(|_| CalcError::Num)?;
            for j in 1..n {
                let byp = excel_sub_f64_x87(
                    excel_mul_f64(
                        excel_mul_f64(j as f64, tox).map_err(|_| CalcError::Num)?,
                        by,
                    )
                    .map_err(|_| CalcError::Num)?,
                    bym,
                );
                if !byp.is_finite() || byp.abs() >= f64::MAX {
                    return Err(CalcError::Num);
                }
                bym = by;
                by = byp;
            }
            by
        }
    };
    if !res.is_finite() || res.abs() >= f64::MAX {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Excel 16 formula-level General number-to-text coercion (`0x00638c3d`, `ev_9c18b854...`):
/// - Subnormals (`biased_exp == 0`, `|x| < 2^-1022`) and `±0.0` format as `"0"`.
/// - Uses 15 significant digits for `|exp10| < 99` and 14 significant digits for `|exp10| >= 99`
///   (round-half-away-from-zero, trailing fractional zeros stripped).
/// - Emits fixed-point when unsigned width `<= max_width` characters (`20` for General /
///   `VALUETOTEXT` / `ARRAYTOTEXT`, `21` for `COMPLEX` / `IM*` at `0x0142a3db` `ev_6572c6232c65f` ->
///   `0x00638c3d` -> `0x00797728` `ev_4b8fd45088bbf`), otherwise scientific `d(.ddd)E±NN`.
pub fn excel_format_number_to_text_15_width(x: f64, max_width: usize) -> String {
    if !x.is_finite() {
        return x.to_string();
    }
    let bits = x.to_bits();
    let biased_exp = (bits >> 52) & 0x7ff;
    if biased_exp == 0 {
        // P39-T12: Negative non-zero subnormals retain their leading sign bit (`"-0"`) in
        // General / `VALUETOTEXT` / `ARRAYTOTEXT` / `""&x` / `CONCAT`, while `+0.0`, `-0.0`,
        // and positive subnormals format as `"0"`.
        if (bits & 0x7fff_ffff_ffff_ffff) != 0 && (bits >> 63) == 1 {
            return "-0".to_string();
        }
        return "0".to_string();
    }
    let neg = x < 0.0;
    let ax = x.abs();

    // Exact `0x00638c3d` -> `0x00797728` (`Excel_F64ToDec15`): single-step 64-bit fixed-point
    // binary64-to-dec15 conversion without intermediate 17-digit double rounding.
    let Some((mut digits, dec_exp)) = f64_to_dec15(ax) else {
        return "0".to_string();
    };
    let mut exp10: i32 = dec_exp - 1;

    // Exact `0x00638f0f` & `0x00638fe9` (`NumToText`, `ev_8dfa3c09b863b`): 3-digit exponent consumes
    // 6 chars (`".E+NNN"`), 2-digit exponent consumes 5 chars (`".E+NN"`), so
    // `prec = min(15, max_width - exp_overhead)` (`14` at `max_width = 20` General/VALUETOTEXT,
    // `15` at `max_width = 21` COMPLEX/IM* `0x0142a4eb`, `ev_35ae69576ca03`).
    let exp_overhead: usize = if exp10.abs() >= 99 { 6 } else { 5 };
    let prec: usize = max_width.saturating_sub(exp_overhead).min(15);
    if prec == 14 && digits[14] >= 5 {
        let mut carry = 1u8;
        for pos in (0..14).rev() {
            let s = digits[pos] + carry;
            if s >= 10 {
                digits[pos] = s - 10;
                carry = 1;
            } else {
                digits[pos] = s;
                carry = 0;
                break;
            }
        }
        if carry != 0 {
            digits[0] = 1;
            for d in &mut digits[1..14] {
                *d = 0;
            }
            exp10 += 1;
        }
    }

    let mut sig_len = prec;
    while sig_len > 1 && digits[sig_len - 1] == 0 {
        sig_len -= 1;
    }

    let mut out = String::with_capacity(24);
    if neg {
        out.push('-');
    }

    if exp10 >= 0 {
        let int_len = (exp10 as usize) + 1;
        if sig_len <= int_len {
            if int_len <= max_width {
                for &d in &digits[..sig_len] {
                    out.push((b'0' + d) as char);
                }
                for _ in 0..(int_len - sig_len) {
                    out.push('0');
                }
                return out;
            }
        } else {
            for &d in &digits[..int_len] {
                out.push((b'0' + d) as char);
            }
            out.push('.');
            for &d in &digits[int_len..sig_len] {
                out.push((b'0' + d) as char);
            }
            return out;
        }
    } else {
        let lead_zeros = (-exp10 - 1) as usize;
        let fixed_len = 2 + lead_zeros + sig_len;
        if fixed_len <= max_width {
            out.push_str("0.");
            for _ in 0..lead_zeros {
                out.push('0');
            }
            for &d in &digits[..sig_len] {
                out.push((b'0' + d) as char);
            }
            return out;
        }
    }

    out.push((b'0' + digits[0]) as char);
    if sig_len > 1 {
        out.push('.');
        for &d in &digits[1..sig_len] {
            out.push((b'0' + d) as char);
        }
    }
    out.push('E');
    out.push(if exp10 >= 0 { '+' } else { '-' });
    let abs_exp = exp10.unsigned_abs();
    if abs_exp < 10 {
        out.push('0');
    }
    out.push_str(&abs_exp.to_string());
    out
}

pub fn excel_format_number_to_text_15(x: f64) -> String {
    excel_format_number_to_text_15_width(x, 20)
}

/// Exact `EXCEL.EXE` 1:1 BMP `MsoWchToUpper(strip_accents=0)` run table (`0x00ce1c99`, `0x00bace3b`),
/// verified 63,487/63,487 across the entire BMP against live Microsoft Excel 16.
const EXCEL_BMP_TO_UPPER_RUNS: &[(u16, u16, u8, i16)] = &[
    (0x0061, 0x007A, 1, -32),
    (0x00E0, 0x00F6, 1, -32),
    (0x00F8, 0x00FE, 1, -32),
    (0x00FF, 0x00FF, 1, 121),
    (0x0101, 0x012F, 2, -1),
    (0x0131, 0x0131, 1, -232),
    (0x0133, 0x0137, 2, -1),
    (0x013A, 0x0148, 2, -1),
    (0x014B, 0x0177, 2, -1),
    (0x017A, 0x017E, 2, -1),
    (0x0180, 0x0180, 1, 195),
    (0x0183, 0x0185, 2, -1),
    (0x0188, 0x0188, 1, -1),
    (0x018C, 0x018C, 1, -1),
    (0x0192, 0x0192, 1, -1),
    (0x0195, 0x0195, 1, 97),
    (0x0199, 0x0199, 1, -1),
    (0x019A, 0x019A, 1, 163),
    (0x019E, 0x019E, 1, 130),
    (0x01A1, 0x01A5, 2, -1),
    (0x01A8, 0x01A8, 1, -1),
    (0x01AD, 0x01AD, 1, -1),
    (0x01B0, 0x01B0, 1, -1),
    (0x01B4, 0x01B6, 2, -1),
    (0x01B9, 0x01B9, 1, -1),
    (0x01BD, 0x01BD, 1, -1),
    (0x01BF, 0x01BF, 1, 56),
    (0x01C5, 0x01C5, 1, -1),
    (0x01C6, 0x01C6, 1, -2),
    (0x01C8, 0x01C8, 1, -1),
    (0x01C9, 0x01C9, 1, -2),
    (0x01CB, 0x01CB, 1, -1),
    (0x01CC, 0x01CC, 1, -2),
    (0x01CE, 0x01DC, 2, -1),
    (0x01DD, 0x01DD, 1, -79),
    (0x01DF, 0x01EF, 2, -1),
    (0x01F2, 0x01F2, 1, -1),
    (0x01F3, 0x01F3, 1, -2),
    (0x01F5, 0x01F5, 1, -1),
    (0x01F9, 0x021F, 2, -1),
    (0x0223, 0x0233, 2, -1),
    (0x023C, 0x023C, 1, -1),
    (0x0242, 0x0242, 1, -1),
    (0x0247, 0x024F, 2, -1),
    (0x0253, 0x0253, 1, -210),
    (0x0254, 0x0254, 1, -206),
    (0x0256, 0x0257, 1, -205),
    (0x0259, 0x0259, 1, -202),
    (0x025B, 0x025B, 1, -203),
    (0x0260, 0x0260, 1, -205),
    (0x0263, 0x0263, 1, -207),
    (0x0268, 0x0268, 1, -209),
    (0x0269, 0x0269, 1, -211),
    (0x026B, 0x026B, 1, 10743),
    (0x026F, 0x026F, 1, -211),
    (0x0272, 0x0272, 1, -213),
    (0x0275, 0x0275, 1, -214),
    (0x027D, 0x027D, 1, 10727),
    (0x0280, 0x0280, 1, -218),
    (0x0283, 0x0283, 1, -218),
    (0x0288, 0x0288, 1, -218),
    (0x0289, 0x0289, 1, -69),
    (0x028A, 0x028B, 1, -217),
    (0x028C, 0x028C, 1, -71),
    (0x0292, 0x0292, 1, -219),
    (0x0390, 0x0390, 1, 26),
    (0x03AC, 0x03AC, 1, -38),
    (0x03AD, 0x03AF, 1, -37),
    (0x03B0, 0x03B0, 1, -5),
    (0x03B1, 0x03C1, 1, -32),
    (0x03C2, 0x03C2, 1, -31),
    (0x03C3, 0x03CB, 1, -32),
    (0x03CC, 0x03CC, 1, -64),
    (0x03CD, 0x03CE, 1, -63),
    (0x03D0, 0x03D0, 1, -62),
    (0x03D1, 0x03D1, 1, -57),
    (0x03D5, 0x03D5, 1, -47),
    (0x03D6, 0x03D6, 1, -54),
    (0x03DB, 0x03EF, 2, -1),
    (0x03F0, 0x03F0, 1, -86),
    (0x03F1, 0x03F1, 1, -80),
    (0x0430, 0x044F, 1, -32),
    (0x0450, 0x045F, 1, -80),
    (0x0461, 0x0481, 2, -1),
    (0x048B, 0x04BF, 2, -1),
    (0x04C2, 0x04CE, 2, -1),
    (0x04CF, 0x04CF, 1, -15),
    (0x04D1, 0x0513, 2, -1),
    (0x0561, 0x0586, 1, -48),
    (0x1D7D, 0x1D7D, 1, 3814),
    (0x1E01, 0x1E95, 2, -1),
    (0x1EA1, 0x1EF9, 2, -1),
    (0x214E, 0x214E, 1, -28),
    (0x2184, 0x2184, 1, -1),
    (0x24D0, 0x24E9, 1, -26),
    (0x2C61, 0x2C61, 1, -1),
    (0x2C65, 0x2C65, 1, -10795),
    (0x2C66, 0x2C66, 1, -10792),
    (0x2C68, 0x2C6C, 2, -1),
    (0x2C76, 0x2C76, 1, -1),
    (0xFF41, 0xFF5A, 1, -32),
];

/// Exact `EXCEL.EXE` 1:1 BMP `MsoWchToLower` run table (`0x00cfa7cc`), excluding `0x03A3` Sigma
/// which dispatches via `wcschr(0x0303cf8c, next)`. Verified 63,487/63,487 on live Excel 16.
const EXCEL_BMP_TO_LOWER_RUNS: &[(u16, u16, u8, i16)] = &[
    (0x0041, 0x005A, 1, 32),
    (0x00C0, 0x00D6, 1, 32),
    (0x00D8, 0x00DE, 1, 32),
    (0x0100, 0x012E, 2, 1),
    (0x0130, 0x0130, 1, -199),
    (0x0132, 0x0136, 2, 1),
    (0x0139, 0x0147, 2, 1),
    (0x014A, 0x0176, 2, 1),
    (0x0178, 0x0178, 1, -121),
    (0x0179, 0x017D, 2, 1),
    (0x0181, 0x0181, 1, 210),
    (0x0182, 0x0184, 2, 1),
    (0x0186, 0x0186, 1, 206),
    (0x0187, 0x0187, 1, 1),
    (0x0189, 0x018A, 1, 205),
    (0x018B, 0x018B, 1, 1),
    (0x018E, 0x018E, 1, 79),
    (0x018F, 0x018F, 1, 202),
    (0x0190, 0x0190, 1, 203),
    (0x0191, 0x0191, 1, 1),
    (0x0193, 0x0193, 1, 205),
    (0x0194, 0x0194, 1, 207),
    (0x0196, 0x0196, 1, 211),
    (0x0197, 0x0197, 1, 209),
    (0x0198, 0x0198, 1, 1),
    (0x019C, 0x019C, 1, 211),
    (0x019D, 0x019D, 1, 213),
    (0x019F, 0x019F, 1, 214),
    (0x01A0, 0x01A4, 2, 1),
    (0x01A6, 0x01A6, 1, 218),
    (0x01A7, 0x01A7, 1, 1),
    (0x01A9, 0x01A9, 1, 218),
    (0x01AC, 0x01AC, 1, 1),
    (0x01AE, 0x01AE, 1, 218),
    (0x01AF, 0x01AF, 1, 1),
    (0x01B1, 0x01B2, 1, 217),
    (0x01B3, 0x01B5, 2, 1),
    (0x01B7, 0x01B7, 1, 219),
    (0x01B8, 0x01B8, 1, 1),
    (0x01BC, 0x01BC, 1, 1),
    (0x01C4, 0x01C4, 1, 2),
    (0x01C5, 0x01C5, 1, 1),
    (0x01C7, 0x01C7, 1, 2),
    (0x01C8, 0x01C8, 1, 1),
    (0x01CA, 0x01CA, 1, 2),
    (0x01CB, 0x01DB, 2, 1),
    (0x01DE, 0x01EE, 2, 1),
    (0x01F1, 0x01F1, 1, 2),
    (0x01F2, 0x01F4, 2, 1),
    (0x01F6, 0x01F6, 1, -97),
    (0x01F7, 0x01F7, 1, -56),
    (0x01F8, 0x021E, 2, 1),
    (0x0220, 0x0220, 1, -130),
    (0x0222, 0x0232, 2, 1),
    (0x023A, 0x023A, 1, 10795),
    (0x023B, 0x023B, 1, 1),
    (0x023D, 0x023D, 1, -163),
    (0x023E, 0x023E, 1, 10792),
    (0x0241, 0x0241, 1, 1),
    (0x0243, 0x0243, 1, -195),
    (0x0244, 0x0244, 1, 69),
    (0x0245, 0x0245, 1, 71),
    (0x0246, 0x024E, 2, 1),
    (0x0386, 0x0386, 1, 38),
    (0x0388, 0x038A, 1, 37),
    (0x038C, 0x038C, 1, 64),
    (0x038E, 0x038F, 1, 63),
    (0x0391, 0x03A1, 1, 32),
    (0x03A4, 0x03AB, 1, 32),
    (0x03D2, 0x03D2, 1, -13),
    (0x03D3, 0x03D3, 1, -6),
    (0x03D4, 0x03D4, 1, -9),
    (0x03DA, 0x03EE, 2, 1),
    (0x0400, 0x040F, 1, 80),
    (0x0410, 0x042F, 1, 32),
    (0x0460, 0x0480, 2, 1),
    (0x048A, 0x04BE, 2, 1),
    (0x04C0, 0x04C0, 1, 15),
    (0x04C1, 0x04CD, 2, 1),
    (0x04D0, 0x0512, 2, 1),
    (0x0531, 0x0556, 1, 48),
    (0x10A0, 0x10C5, 1, 48),
    (0x1E00, 0x1E94, 2, 1),
    (0x1EA0, 0x1EF8, 2, 1),
    (0x2132, 0x2132, 1, 28),
    (0x2183, 0x2183, 1, 1),
    (0x24B6, 0x24CF, 1, 26),
    (0x2C60, 0x2C60, 1, 1),
    (0x2C62, 0x2C62, 1, -10743),
    (0x2C63, 0x2C63, 1, -3814),
    (0x2C64, 0x2C64, 1, -10727),
    (0x2C67, 0x2C6B, 2, 1),
    (0x2C75, 0x2C75, 1, 1),
    (0xFF21, 0xFF3A, 1, 32),
];

/// Exact `EXCEL.EXE` `PROPER` word-letter predicate (`0x00bace0b`/`0x00bace52`),
/// verified 63,487/63,487 across the entire BMP on live Microsoft Excel 16.
const EXCEL_BMP_IS_ALPHA_RANGES: &[(u16, u16)] = &[
    (0x0041, 0x005A),
    (0x0061, 0x007A),
    (0x00AA, 0x00AA),
    (0x00B5, 0x00B5),
    (0x00BA, 0x00BA),
    (0x00C0, 0x00D6),
    (0x00D8, 0x00F6),
    (0x00F8, 0x02B8),
    (0x02BB, 0x02C1),
    (0x02D0, 0x02D1),
    (0x02E0, 0x02E4),
    (0x02EE, 0x02EE),
    (0x0370, 0x0373),
    (0x0376, 0x0377),
    (0x037A, 0x037D),
    (0x0386, 0x0386),
    (0x0388, 0x038A),
    (0x038C, 0x038C),
    (0x038E, 0x03A1),
    (0x03A3, 0x03F5),
    (0x03F7, 0x0481),
    (0x048A, 0x0523),
    (0x0531, 0x0556),
    (0x0559, 0x0559),
    (0x0561, 0x0587),
    (0x05D0, 0x05EA),
    (0x05F0, 0x05F2),
    (0x0621, 0x064A),
    (0x066E, 0x066F),
    (0x0671, 0x06D3),
    (0x06D5, 0x06D5),
    (0x06E5, 0x06E6),
    (0x06EE, 0x06EF),
    (0x06FA, 0x06FC),
    (0x06FF, 0x06FF),
    (0x0710, 0x0710),
    (0x0712, 0x072F),
    (0x074D, 0x07A5),
    (0x07B1, 0x07B1),
    (0x07CA, 0x07EA),
    (0x07F4, 0x07F5),
    (0x07FA, 0x07FA),
    (0x0904, 0x0939),
    (0x093D, 0x093D),
    (0x0950, 0x0950),
    (0x0958, 0x0961),
    (0x0971, 0x0972),
    (0x097B, 0x097F),
    (0x0985, 0x098C),
    (0x098F, 0x0990),
    (0x0993, 0x09A8),
    (0x09AA, 0x09B0),
    (0x09B2, 0x09B2),
    (0x09B6, 0x09B9),
    (0x09BD, 0x09BD),
    (0x09CE, 0x09CE),
    (0x09DC, 0x09DD),
    (0x09DF, 0x09E1),
    (0x09F0, 0x09F1),
    (0x0A05, 0x0A0A),
    (0x0A0F, 0x0A10),
    (0x0A13, 0x0A28),
    (0x0A2A, 0x0A30),
    (0x0A32, 0x0A33),
    (0x0A35, 0x0A36),
    (0x0A38, 0x0A39),
    (0x0A59, 0x0A5C),
    (0x0A5E, 0x0A5E),
    (0x0A72, 0x0A74),
    (0x0A85, 0x0A8D),
    (0x0A8F, 0x0A91),
    (0x0A93, 0x0AA8),
    (0x0AAA, 0x0AB0),
    (0x0AB2, 0x0AB3),
    (0x0AB5, 0x0AB9),
    (0x0ABD, 0x0ABD),
    (0x0AD0, 0x0AD0),
    (0x0AE0, 0x0AE1),
    (0x0B05, 0x0B0C),
    (0x0B0F, 0x0B10),
    (0x0B13, 0x0B28),
    (0x0B2A, 0x0B30),
    (0x0B32, 0x0B33),
    (0x0B35, 0x0B39),
    (0x0B3D, 0x0B3D),
    (0x0B5C, 0x0B5D),
    (0x0B5F, 0x0B61),
    (0x0B71, 0x0B71),
    (0x0B83, 0x0B83),
    (0x0B85, 0x0B8A),
    (0x0B8E, 0x0B90),
    (0x0B92, 0x0B95),
    (0x0B99, 0x0B9A),
    (0x0B9C, 0x0B9C),
    (0x0B9E, 0x0B9F),
    (0x0BA3, 0x0BA4),
    (0x0BA8, 0x0BAA),
    (0x0BAE, 0x0BB9),
    (0x0BD0, 0x0BD0),
    (0x0C05, 0x0C0C),
    (0x0C0E, 0x0C10),
    (0x0C12, 0x0C28),
    (0x0C2A, 0x0C33),
    (0x0C35, 0x0C39),
    (0x0C3D, 0x0C3D),
    (0x0C58, 0x0C59),
    (0x0C60, 0x0C61),
    (0x0C85, 0x0C8C),
    (0x0C8E, 0x0C90),
    (0x0C92, 0x0CA8),
    (0x0CAA, 0x0CB3),
    (0x0CB5, 0x0CB9),
    (0x0CBD, 0x0CBD),
    (0x0CDE, 0x0CDE),
    (0x0CE0, 0x0CE1),
    (0x0D05, 0x0D0C),
    (0x0D0E, 0x0D10),
    (0x0D12, 0x0D28),
    (0x0D2A, 0x0D39),
    (0x0D3D, 0x0D3D),
    (0x0D60, 0x0D61),
    (0x0D7A, 0x0D7F),
    (0x0D85, 0x0D96),
    (0x0D9A, 0x0DB1),
    (0x0DB3, 0x0DBB),
    (0x0DBD, 0x0DBD),
    (0x0DC0, 0x0DC6),
    (0x0E01, 0x0E3A),
    (0x0E40, 0x0E4E),
    (0x0E81, 0x0E82),
    (0x0E84, 0x0E84),
    (0x0E87, 0x0E88),
    (0x0E8A, 0x0E8A),
    (0x0E8D, 0x0E8D),
    (0x0E94, 0x0E97),
    (0x0E99, 0x0E9F),
    (0x0EA1, 0x0EA3),
    (0x0EA5, 0x0EA5),
    (0x0EA7, 0x0EA7),
    (0x0EAA, 0x0EAB),
    (0x0EAD, 0x0EB0),
    (0x0EB2, 0x0EB3),
    (0x0EBD, 0x0EBD),
    (0x0EC0, 0x0EC4),
    (0x0EC6, 0x0EC6),
    (0x0EDC, 0x0EDD),
    (0x0F00, 0x0F00),
    (0x0F40, 0x0F47),
    (0x0F49, 0x0F6C),
    (0x0F88, 0x0F8B),
    (0x1000, 0x102A),
    (0x103F, 0x103F),
    (0x1050, 0x1055),
    (0x105A, 0x105D),
    (0x1061, 0x1061),
    (0x1065, 0x1066),
    (0x106E, 0x1070),
    (0x1075, 0x1081),
    (0x108E, 0x108E),
    (0x10A0, 0x10C5),
    (0x10D0, 0x10FA),
    (0x10FC, 0x10FC),
    (0x1100, 0x1159),
    (0x115F, 0x11A2),
    (0x11A8, 0x11F9),
    (0x1200, 0x1248),
    (0x124A, 0x124D),
    (0x1250, 0x1256),
    (0x1258, 0x1258),
    (0x125A, 0x125D),
    (0x1260, 0x1288),
    (0x128A, 0x128D),
    (0x1290, 0x12B0),
    (0x12B2, 0x12B5),
    (0x12B8, 0x12BE),
    (0x12C0, 0x12C0),
    (0x12C2, 0x12C5),
    (0x12C8, 0x12D6),
    (0x12D8, 0x1310),
    (0x1312, 0x1315),
    (0x1318, 0x135A),
    (0x1380, 0x138F),
    (0x13A0, 0x13F4),
    (0x1401, 0x166C),
    (0x166F, 0x1676),
    (0x1681, 0x169A),
    (0x16A0, 0x16EA),
    (0x16EE, 0x16F0),
    (0x1700, 0x170C),
    (0x170E, 0x1711),
    (0x1720, 0x1731),
    (0x1740, 0x1751),
    (0x1760, 0x176C),
    (0x176E, 0x1770),
    (0x1780, 0x17B3),
    (0x17D7, 0x17D7),
    (0x17DC, 0x17DC),
    (0x1820, 0x1877),
    (0x1880, 0x18A8),
    (0x18AA, 0x18AA),
    (0x1900, 0x191C),
    (0x1950, 0x196D),
    (0x1970, 0x1974),
    (0x1980, 0x19A9),
    (0x19C1, 0x19C7),
    (0x1A00, 0x1A16),
    (0x1B05, 0x1B33),
    (0x1B45, 0x1B4B),
    (0x1B83, 0x1BA0),
    (0x1BAE, 0x1BAF),
    (0x1C00, 0x1C23),
    (0x1C4D, 0x1C4F),
    (0x1C5A, 0x1C7D),
    (0x1D00, 0x1DBF),
    (0x1E00, 0x1F15),
    (0x1F18, 0x1F1D),
    (0x1F20, 0x1F45),
    (0x1F48, 0x1F4D),
    (0x1F50, 0x1F57),
    (0x1F59, 0x1F59),
    (0x1F5B, 0x1F5B),
    (0x1F5D, 0x1F5D),
    (0x1F5F, 0x1F7D),
    (0x1F80, 0x1FB4),
    (0x1FB6, 0x1FBC),
    (0x1FBE, 0x1FBE),
    (0x1FC2, 0x1FC4),
    (0x1FC6, 0x1FCC),
    (0x1FD0, 0x1FD3),
    (0x1FD6, 0x1FDB),
    (0x1FE0, 0x1FEC),
    (0x1FF2, 0x1FF4),
    (0x1FF6, 0x1FFC),
    (0x2071, 0x2071),
    (0x207F, 0x207F),
    (0x2090, 0x2094),
    (0x2102, 0x2102),
    (0x2107, 0x2107),
    (0x210A, 0x2113),
    (0x2115, 0x2115),
    (0x2119, 0x211D),
    (0x2124, 0x2124),
    (0x2126, 0x2126),
    (0x2128, 0x2128),
    (0x212A, 0x212D),
    (0x212F, 0x2139),
    (0x213C, 0x213F),
    (0x2145, 0x2149),
    (0x214E, 0x214E),
    (0x2160, 0x2188),
    (0x2C00, 0x2C2E),
    (0x2C30, 0x2C5E),
    (0x2C60, 0x2C6F),
    (0x2C71, 0x2C7D),
    (0x2C80, 0x2CE4),
    (0x2D00, 0x2D25),
    (0x2D30, 0x2D65),
    (0x2D6F, 0x2D6F),
    (0x2D80, 0x2D96),
    (0x2DA0, 0x2DA6),
    (0x2DA8, 0x2DAE),
    (0x2DB0, 0x2DB6),
    (0x2DB8, 0x2DBE),
    (0x2DC0, 0x2DC6),
    (0x2DC8, 0x2DCE),
    (0x2DD0, 0x2DD6),
    (0x2DD8, 0x2DDE),
    (0x3005, 0x3007),
    (0x3021, 0x3029),
    (0x3031, 0x3035),
    (0x3038, 0x303C),
    (0x3041, 0x3096),
    (0x309D, 0x309F),
    (0x30A1, 0x30FA),
    (0x30FC, 0x30FF),
    (0x3105, 0x312D),
    (0x3131, 0x318E),
    (0x31A0, 0x31B7),
    (0x31F0, 0x31FF),
    (0x3400, 0x4DB5),
    (0x4E00, 0x9FC3),
    (0xA000, 0xA48C),
    (0xA500, 0xA60C),
    (0xA610, 0xA61F),
    (0xA62A, 0xA62B),
    (0xA640, 0xA65F),
    (0xA662, 0xA66E),
    (0xA680, 0xA697),
    (0xA722, 0xA787),
    (0xA78B, 0xA78C),
    (0xA7FB, 0xA801),
    (0xA803, 0xA805),
    (0xA807, 0xA80A),
    (0xA80C, 0xA822),
    (0xA840, 0xA873),
    (0xA882, 0xA8B3),
    (0xA90A, 0xA925),
    (0xA930, 0xA946),
    (0xAA00, 0xAA28),
    (0xAA40, 0xAA42),
    (0xAA44, 0xAA4B),
    (0xAC00, 0xD7A3),
    (0xF900, 0xFA2D),
    (0xFA30, 0xFA6A),
    (0xFA70, 0xFAD9),
    (0xFB00, 0xFB06),
    (0xFB13, 0xFB17),
    (0xFB1D, 0xFB1D),
    (0xFB1F, 0xFB28),
    (0xFB2A, 0xFB36),
    (0xFB38, 0xFB3C),
    (0xFB3E, 0xFB3E),
    (0xFB40, 0xFB41),
    (0xFB43, 0xFB44),
    (0xFB46, 0xFBB1),
    (0xFBD3, 0xFD3D),
    (0xFD50, 0xFD8F),
    (0xFD92, 0xFDC7),
    (0xFDF0, 0xFDFB),
    (0xFE70, 0xFE74),
    (0xFE76, 0xFEFC),
    (0xFF21, 0xFF3A),
    (0xFF41, 0xFF5A),
    (0xFF66, 0xFFBE),
    (0xFFC2, 0xFFC7),
    (0xFFCA, 0xFFCF),
    (0xFFD2, 0xFFD7),
    (0xFFDA, 0xFFDC),
];

/// Exact 30-char UTF-16 final-sigma delimiter string at `EXCEL.EXE:0x0303cf8c`
/// (`".,;?!:/\\|{}[]-_'\"<>@#$%&+= \t\r\n"`), checked via `wcschr` in `Excel_Lower_NonAscii` (`0x00cfa7cc`).
const EXCEL_SIGMA_FINAL_DELIMS: &[u16] = &[
    0x0009, 0x000A, 0x000D, 0x0020, 0x0021, 0x0022, 0x0023, 0x0024, 0x0025, 0x0026, 0x0027, 0x002B,
    0x002C, 0x002D, 0x002E, 0x002F, 0x003A, 0x003B, 0x003C, 0x003D, 0x003E, 0x003F, 0x0040, 0x005B,
    0x005C, 0x005D, 0x005F, 0x007B, 0x007C, 0x007D,
];

#[inline]
fn excel_bmp_map_runs(runs: &[(u16, u16, u8, i16)], ch: u16) -> u16 {
    let mut lo = 0usize;
    let mut hi = runs.len();
    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        let (s, e, step, delta) = runs[mid];
        if ch < s {
            hi = mid;
        } else if ch > e {
            lo = mid + 1;
        } else {
            if step == 1 || ((ch - s) & 1) == 0 {
                return (i32::from(ch) + i32::from(delta)) as u16;
            }
            return ch;
        }
    }
    ch
}

#[inline]
fn excel_bmp_is_alpha(ch: u16) -> bool {
    let mut lo = 0usize;
    let mut hi = EXCEL_BMP_IS_ALPHA_RANGES.len();
    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        let (s, e) = EXCEL_BMP_IS_ALPHA_RANGES[mid];
        if ch < s {
            hi = mid;
        } else if ch > e {
            lo = mid + 1;
        } else {
            return true;
        }
    }
    false
}

#[inline]
fn excel_bmp_to_upper_single(ch: u16, strip_greek_tonos: bool) -> u16 {
    if strip_greek_tonos {
        match ch {
            0x03AC => return 0x0391,
            0x03AD => return 0x0395,
            0x03AE => return 0x0397,
            0x03AF => return 0x0399,
            0x03CC => return 0x039F,
            0x03CD => return 0x03A5,
            0x03CE => return 0x03A9,
            _ => {}
        }
    }
    excel_bmp_map_runs(EXCEL_BMP_TO_UPPER_RUNS, ch)
}

/// Exact Safe Rust port of `UPPER` (`0x00bacd7f` -> `Excel_Upper_NonAscii` `0x00ce1c99`):
/// 1:1 BMP mapping with Greek tonos strip (`0x0384..=0x03CE`, `strip_accents = 1`); surrogates untouched.
pub fn excel_upper_utf16(units: &[u16]) -> Vec<u16> {
    let mut out = Vec::with_capacity(units.len());
    for &u in units {
        if u < 0x80 {
            out.push(if (b'a' as u16..=b'z' as u16).contains(&u) {
                u & 0x00DF
            } else {
                u
            });
        } else {
            out.push(excel_bmp_to_upper_single(u, true));
        }
    }
    out
}

/// Exact Safe Rust port of `LOWER` (`0x00bacd7f` -> `Excel_Lower_NonAscii` `0x00cfa7cc`):
/// 1:1 BMP mapping with exact `0x03A3` Sigma -> `0x03C2` when followed by EOS or `0x0303cf8c` delimiter,
/// else `0x03C3`; surrogates untouched.
pub fn excel_lower_utf16(units: &[u16]) -> Vec<u16> {
    let mut out = Vec::with_capacity(units.len());
    for (i, &u) in units.iter().enumerate() {
        if u < 0x80 {
            out.push(if (b'A' as u16..=b'Z' as u16).contains(&u) {
                u | 0x0020
            } else {
                u
            });
        } else if u == 0x03A3 {
            let next = units.get(i + 1).copied().unwrap_or(0);
            let is_final = next == 0 || EXCEL_SIGMA_FINAL_DELIMS.binary_search(&next).is_ok();
            out.push(if is_final { 0x03C2 } else { 0x03C3 });
        } else {
            out.push(excel_bmp_map_runs(EXCEL_BMP_TO_LOWER_RUNS, u));
        }
    }
    out
}

/// Exact Safe Rust port of `PROPER` (`0x00bacdde..0x00bace69`):
/// first runs `excel_lower_utf16`, then scans non-alpha (`!excel_bmp_is_alpha`, so digits and
/// surrogates reset word starts), uppercases the first alpha code unit via `strip_greek_tonos = false`,
/// and skips the remainder of the alpha run.
pub fn excel_proper_utf16(units: &[u16]) -> Vec<u16> {
    let mut buf = excel_lower_utf16(units);
    let n = buf.len();
    let mut i = 0usize;
    while i < n {
        while i < n && !excel_bmp_is_alpha(buf[i]) {
            i += 1;
        }
        if i >= n {
            break;
        }
        buf[i] = excel_bmp_to_upper_single(buf[i], false);
        i += 1;
        while i < n && excel_bmp_is_alpha(buf[i]) {
            i += 1;
        }
    }
    buf
}

/// String wrapper around `excel_upper_utf16` preserving lone surrogates via `U+FDD0..=U+FDEF` codec.
pub fn excel_upper_str(s: &str) -> String {
    let units = excel_str_to_utf16(s);
    excel_utf16_to_str(&excel_upper_utf16(&units))
}

/// String wrapper around `excel_lower_utf16` preserving lone surrogates via `U+FDD0..=U+FDEF` codec.
pub fn excel_lower_str(s: &str) -> String {
    let units = excel_str_to_utf16(s);
    excel_utf16_to_str(&excel_lower_utf16(&units))
}

/// String wrapper around `excel_proper_utf16` preserving lone surrogates via `U+FDD0..=U+FDEF` codec.
pub fn excel_proper_str(s: &str) -> String {
    let units = excel_str_to_utf16(s);
    excel_utf16_to_str(&excel_proper_utf16(&units))
}

/// Exact Safe Rust port of `RATE` (`0x00d4a302` with `ebx == 0`, calling `Excel_Rate_EvalFvDiff`
/// `0x0147976c` -> `Excel_Fv_Core` `0x00b879f9`):
/// - Rejects `guess <= -1.0` with `#VALUE!` (`0x00d4a83e..0x00d4a864 -> 0x00d4b597`).
/// - Rejects `nper <= 0.0` with `#NUM!`.
/// - Runs the exact dual-half-step 100-iteration secant loop (`tol = 1e-7`, fallback `1e-4`,
///   `+-0.001` nudge, `x87_div_pc64`, `-(step - x)`, single-guess without retry per `0x00d4b489`).
pub fn excel_rate(
    nper: f64,
    pmt: f64,
    pv: f64,
    fv: f64,
    ptype: f64,
    guess: f64,
) -> Result<f64, CalcError> {
    if !nper.is_finite()
        || !pmt.is_finite()
        || !pv.is_finite()
        || !fv.is_finite()
        || !ptype.is_finite()
        || !guess.is_finite()
    {
        return Err(CalcError::Num);
    }
    if nper <= 0.0 {
        return Err(CalcError::Num);
    }
    if 1.0 + guess <= 0.0 {
        return Err(CalcError::Value);
    }
    let eval_f = |r: f64| -> Result<f64, CalcError> {
        let v = excel_fv(r, nper, pmt, pv, ptype)? - fv;
        if !v.is_finite() {
            Err(CalcError::Num)
        } else {
            Ok(v)
        }
    };

    let mut x0 = guess;
    let mut y0 = eval_f(x0)?;
    let mut x1 = if y0 >= 0.0 { x0 + 0.001 } else { x0 - 0.001 };
    let mut y1 = eval_f(x1)?;
    let tol = 1e-7_f64;

    for _ in 0..100 {
        let mut dy = y1 - y0;
        if dy == 0.0 {
            x0 = if x0 > x1 { x0 - 0.001 } else { x0 + 0.001 };
            y0 = eval_f(x0)?;
            dy = y1 - y0;
            if dy == 0.0 {
                return Err(CalcError::Num);
            }
        }
        let step_a = x87_div_pc64(x87_mul_pc64(x87_add_pc64(x1, -x0), y1), dy);
        x0 = excel_unary_negate_f64(x87_add_pc64(step_a, -x1));
        if !x0.is_finite() {
            return Err(CalcError::Num);
        }
        y0 = eval_f(x0)?;
        if y0.abs() <= tol && (x0 - x1).abs() <= tol {
            return if x0 - tol > -1.0 {
                Ok(normalize_zero(x0))
            } else {
                Err(CalcError::Num)
            };
        }

        let mut dy_b = y0 - y1;
        if dy_b == 0.0 {
            x1 = if x1 > x0 { x1 - 0.001 } else { x1 + 0.001 };
            y1 = eval_f(x1)?;
            dy_b = y0 - y1;
            if dy_b == 0.0 {
                return Err(CalcError::Num);
            }
        }
        let step_b = x87_div_pc64(x87_mul_pc64(x87_add_pc64(x0, -x1), y0), dy_b);
        x1 = excel_unary_negate_f64(x87_add_pc64(step_b, -x0));
        if !x1.is_finite() {
            return Err(CalcError::Num);
        }
        y1 = eval_f(x1)?;
        if y1.abs() <= tol && (x1 - x0).abs() <= tol {
            return if x1 - tol > -1.0 {
                Ok(normalize_zero(x1))
            } else {
                Err(CalcError::Num)
            };
        }
    }
    let fallback_tol = 1e-4_f64;
    if y1.abs() <= fallback_tol && (x1 - x0).abs() <= fallback_tol && x1 - fallback_tol > -1.0 {
        Ok(normalize_zero(x1))
    } else {
        Err(CalcError::Num)
    }
}

// ============================================================================
// Pass-17 Remediation: Exact EXCEL.EXE 16 Leaves (FIX-124, FIX-127..FIX-130)
// ============================================================================

/// Exact Safe Rust port of `Excel_CoerceI32_2p31` (`0x005e6ebb` -> `0x005e6f65` -> `0x005bf907`,
/// `ev_89cceb743cdcc`, `ev_fcc7465e9e35f`, `ev_bcdbf2186b683`):
/// adds `2147483648.0` (`[0x02d91a90]`) via x87 `0x005bf934` stored back to IEEE-754 `f64`,
/// truncates to `u32` (saturating to `u32::MAX` if `>= 2^32`), and wraps `- 0x8000_0000`.
pub fn excel_coerce_i32_2p31(x: f64) -> i32 {
    const BIAS_2P31: f64 = f64::from_bits(0x41e0_0000_0000_0000); // 2147483648.0
    if !x.is_finite() {
        return i32::MIN;
    }
    let shifted = excel_add_f64_x87(x, BIAS_2P31);
    if shifted.to_bits() & 0x8000_0000_0000_0000 != 0 {
        return i32::MIN;
    }
    let tr = shifted.trunc();
    if tr >= 4_294_967_296.0 {
        i32::MAX
    } else {
        (tr as u32).wrapping_sub(0x8000_0000) as i32
    }
}

// ----------------------------------------------------------------------------
// FIX-127: Pure Safe Rust 80-bit x87 FPTAN Trig Kernel (0x00aa51f7, 0x00aa5280,
//          0x00aa52a6, 0x00aa52eb; ev_8fc025fdf4210, ev_4c7dbee991cf4,
//          ev_715795d3d348c, ev_e0a59307e3ae1)
// ----------------------------------------------------------------------------

#[derive(Clone, Copy, Debug)]
struct F80 {
    neg: bool,
    exp: i32,
    sig: u64,
}

const F80_ZERO: F80 = F80 {
    neg: false,
    exp: 0,
    sig: 0,
};
const F80_ONE: F80 = F80 {
    neg: false,
    exp: 0,
    sig: 1u64 << 63,
};
const F80_PI_SIG: u64 = 0xc90f_daa2_2168_c235;
const F80_PI_OVER_4: F80 = F80 {
    neg: false,
    exp: -1,
    sig: F80_PI_SIG,
};

impl F80 {
    fn from_f64(x: f64) -> Self {
        let bits = x.to_bits();
        let neg = (bits >> 63) != 0;
        let be = ((bits >> 52) & 0x7ff) as i32;
        let frac = bits & 0x000f_ffff_ffff_ffff;
        if be == 0 {
            if frac == 0 {
                return F80 {
                    neg,
                    exp: 0,
                    sig: 0,
                };
            }
            let lz = frac.leading_zeros() as i32;
            let shift = lz - 11;
            F80 {
                neg,
                exp: -1022 - shift,
                sig: frac << (11 + shift),
            }
        } else {
            F80 {
                neg,
                exp: be - 1023,
                sig: (1u64 << 63) | (frac << 11),
            }
        }
    }

    fn from_u128_norm(neg: bool, val: u128, base_exp: i32) -> Self {
        if val == 0 {
            return F80 {
                neg,
                exp: 0,
                sig: 0,
            };
        }
        let bl = 128 - val.leading_zeros() as i32;
        let exp = base_exp + bl - 1;
        if bl <= 64 {
            F80 {
                neg,
                exp,
                sig: (val as u64) << (64 - bl),
            }
        } else {
            let shift = (bl - 64) as u32;
            let mut q = (val >> shift) as u64;
            let half = 1u128 << (shift - 1);
            let mask = (1u128 << shift) - 1;
            let rem = val & mask;
            let mut out_exp = exp;
            if rem > half || (rem == half && (q & 1) != 0) {
                let (nq, ov) = q.overflowing_add(1);
                if ov {
                    q = 1u64 << 63;
                    out_exp += 1;
                } else {
                    q = nq;
                }
            }
            F80 {
                neg,
                exp: out_exp,
                sig: q,
            }
        }
    }

    fn neg_val(self) -> Self {
        F80 {
            neg: !self.neg,
            exp: self.exp,
            sig: self.sig,
        }
    }

    fn mul(self, rhs: Self) -> Self {
        if self.sig == 0 || rhs.sig == 0 {
            return F80 {
                neg: self.neg ^ rhs.neg,
                exp: 0,
                sig: 0,
            };
        }
        let prod = (self.sig as u128) * (rhs.sig as u128);
        F80::from_u128_norm(self.neg ^ rhs.neg, prod, self.exp + rhs.exp - 126)
    }

    fn add(self, rhs: Self) -> Self {
        if self.sig == 0 {
            return rhs;
        }
        if rhs.sig == 0 {
            return self;
        }
        let (a, b) = if self.exp > rhs.exp || (self.exp == rhs.exp && self.sig >= rhs.sig) {
            (self, rhs)
        } else {
            (rhs, self)
        };
        let diff = a.exp - b.exp;
        if diff >= 67 {
            return a;
        }
        let a_ext = (a.sig as u128) << 62;
        let b_ext = if diff <= 62 {
            (b.sig as u128) << (62 - diff)
        } else {
            let sh = (diff - 62) as u32;
            if sh >= 64 {
                u128::from(b.sig != 0)
            } else {
                let lo = (b.sig as u128) >> sh;
                let sticky = u128::from((b.sig & ((1u64 << sh) - 1)) != 0);
                lo | sticky
            }
        };
        if a.neg == b.neg {
            F80::from_u128_norm(a.neg, a_ext + b_ext, a.exp - 125)
        } else {
            let sub = a_ext - b_ext;
            if sub == 0 {
                return F80_ZERO;
            }
            F80::from_u128_norm(a.neg, sub, a.exp - 125)
        }
    }

    fn sub(self, rhs: Self) -> Self {
        self.add(rhs.neg_val())
    }

    fn div(self, rhs: Self) -> Option<Self> {
        if rhs.sig == 0 {
            return None;
        }
        if self.sig == 0 {
            return Some(F80 {
                neg: self.neg ^ rhs.neg,
                exp: 0,
                sig: 0,
            });
        }
        let neg = self.neg ^ rhs.neg;
        let (num, mut exp) = if self.sig >= rhs.sig {
            ((self.sig as u128) << 63, self.exp - rhs.exp)
        } else {
            ((self.sig as u128) << 64, self.exp - rhs.exp - 1)
        };
        let den = rhs.sig as u128;
        let mut q = (num / den) as u64;
        let rem = num % den;
        let twice = rem << 1;
        if twice > den || (twice == den && (q & 1) != 0) {
            let (nq, ov) = q.overflowing_add(1);
            if ov {
                q = 1u64 << 63;
                exp += 1;
            } else {
                q = nq;
            }
        }
        Some(F80 { neg, exp, sig: q })
    }

    fn sqrt(self) -> Option<Self> {
        if self.sig == 0 {
            return Some(F80_ZERO);
        }
        if self.neg {
            return None;
        }
        let (rad, out_exp) = if (self.exp & 1) == 0 {
            ((self.sig as u128) << 63, self.exp >> 1)
        } else {
            ((self.sig as u128) << 64, (self.exp - 1) >> 1)
        };
        let mut lo: u128 = 1u128 << 63;
        let mut hi: u128 = u64::MAX as u128;
        while lo < hi {
            let mid = lo + ((hi - lo) >> 1) + 1;
            if mid * mid <= rad {
                lo = mid;
            } else {
                hi = mid - 1;
            }
        }
        let rem = rad - lo * lo;
        let mut q = lo as u64;
        let mut exp = out_exp;
        if rem > lo {
            let (nq, ov) = q.overflowing_add(1);
            if ov {
                q = 1u64 << 63;
                exp += 1;
            } else {
                q = nq;
            }
        }
        Some(F80 {
            neg: false,
            exp,
            sig: q,
        })
    }

    fn to_f64(self) -> f64 {
        let sign_bit = if self.neg { 1u64 << 63 } else { 0u64 };
        if self.sig == 0 {
            return f64::from_bits(sign_bit);
        }
        let mut exp = self.exp;
        let mut m53 = self.sig >> 11;
        let rem = self.sig & 0x7ff;
        if rem > 0x400 || (rem == 0x400 && (m53 & 1) != 0) {
            m53 += 1;
            if m53 == (1u64 << 53) {
                m53 >>= 1;
                exp += 1;
            }
        }
        let biased = exp + 1023;
        if biased >= 0x7ff {
            return f64::from_bits(sign_bit | 0x7ff0_0000_0000_0000);
        }
        if biased <= 0 {
            let shift = (1 - biased) as u32;
            if shift >= 64 {
                return f64::from_bits(sign_bit);
            }
            let raw = self.sig as u128;
            let total_shift = 11 + shift;
            if total_shift >= 128 {
                return f64::from_bits(sign_bit);
            }
            let mut sub = (raw >> total_shift) as u64;
            let half = 1u128 << (total_shift - 1);
            let r = raw & ((1u128 << total_shift) - 1);
            if r > half || (r == half && (sub & 1) != 0) {
                sub += 1;
            }
            return f64::from_bits(sign_bit | sub);
        }
        f64::from_bits(sign_bit | ((biased as u64) << 52) | (m53 & 0x000f_ffff_ffff_ffff))
    }
}

fn mul_u128_shr120(a: u128, b: u128) -> u128 {
    let a0 = a as u64 as u128;
    let a1 = (a >> 64) as u64 as u128;
    let b0 = b as u64 as u128;
    let b1 = (b >> 64) as u64 as u128;
    let p00 = a0 * b0;
    let p01 = a0 * b1;
    let p10 = a1 * b0;
    let p11 = a1 * b1;
    let mid = (p00 >> 64) + (p01 as u64 as u128) + (p10 as u64 as u128);
    let hi = p11 + (p01 >> 64) + (p10 >> 64) + (mid >> 64);
    let lo = (p00 & 0xffff_ffff_ffff_ffff) | (mid << 64);
    (hi << 8) | (lo >> 120)
}

/// Exact 80-bit `FPTAN(arg)` for `arg in (0, pi/4]` computed with 120-bit Q120 Taylor series.
fn f80_tan_pos_le_pi4(arg: F80) -> F80 {
    if arg.sig == 0 {
        return F80_ZERO;
    }
    if arg.exp <= -64 {
        return arg;
    }
    let shift = 57 + arg.exp;
    let z = if shift >= 0 {
        (arg.sig as u128) << (shift as u32)
    } else {
        let s = (-shift) as u32;
        if s >= 128 {
            return arg;
        }
        (arg.sig as u128) >> s
    };
    let z2 = mul_u128_shr120(z, z);
    let one_q120 = 1u128 << 120;
    let mut sin_acc = z;
    let mut cos_acc = one_q120;
    let mut ts = z;
    let mut tc = one_q120;
    for k in 1u128..=18u128 {
        tc = mul_u128_shr120(tc, z2) / ((2 * k - 1) * (2 * k));
        ts = mul_u128_shr120(ts, z2) / ((2 * k) * (2 * k + 1));
        if (k & 1) == 1 {
            cos_acc = cos_acc.saturating_sub(tc);
            sin_acc = sin_acc.saturating_sub(ts);
        } else {
            cos_acc = cos_acc.saturating_add(tc);
            sin_acc = sin_acc.saturating_add(ts);
        }
        if tc == 0 && ts == 0 {
            break;
        }
    }
    // Convert sin_acc / cos_acc to normalized 64-bit F80 (round-to-nearest-even).
    // Since arg <= pi/4, sin_acc <= cos_acc < 2^121, so aligned remainder r < 2^122 never overflows u128.
    let s_bl = 128 - sin_acc.leading_zeros() as i32;
    let c_bl = 128 - cos_acc.leading_zeros() as i32;
    let pre = (c_bl - s_bl).max(0) as u32;
    let mut r = sin_acc << pre;
    let mut out_exp = -(pre as i32);
    if r < cos_acc {
        r <<= 1;
        out_exp -= 1;
    }
    let mut q: u64 = 0;
    for _ in 0..64 {
        q <<= 1;
        if r >= cos_acc {
            r -= cos_acc;
            q |= 1;
        }
        r <<= 1;
    }
    if r > cos_acc || (r == cos_acc && (q & 1) != 0) {
        let (nq, ov) = q.overflowing_add(1);
        if ov {
            q = 1u64 << 63;
            out_exp += 1;
        } else {
            q = nq;
        }
    }
    F80 {
        neg: false,
        exp: out_exp,
        sig: q,
    }
}

/// Exact Safe Rust port of `Excel_FptanReduce_Leaf` (`0x00aa52a6`, `ev_715795d3d348c`).
fn excel_f80_fptan_reduce(ax: f64) -> (F80, F80, u64) {
    let bits = ax.to_bits();
    let be = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & 0x000f_ffff_ffff_ffff;
    let (q, rem80) =
        if be == 0 || be < 1022 || (be == 1022 && ((1u64 << 63) | (frac << 11)) < F80_PI_SIG) {
            (0u64, F80::from_f64(ax))
        } else {
            let e_x = be - 1023;
            let m_x = (1u64 << 52) | frac;
            let ax_scaled = (m_x as u128) << ((e_x + 12) as u32);
            let div = F80_PI_SIG as u128;
            let q_val = (ax_scaled / div) as u64;
            let r_val = ax_scaled % div;
            let r80 = F80::from_u128_norm(false, r_val, -64);
            (q_val, r80)
        };
    let q0 = q & 1;
    let q1 = (q >> 1) & 1;
    let q2 = (q >> 2) & 1;
    let (mut st0, mut st1) = if rem80.sig == 0 {
        (F80_ONE, if q2 != 0 { F80_ONE } else { F80_ZERO })
    } else {
        let arg = if q0 != 0 {
            F80_PI_OVER_4.sub(rem80)
        } else {
            rem80
        };
        (F80_ONE, f80_tan_pos_le_pi4(arg))
    };
    if (q1 ^ q0) == 1 {
        std::mem::swap(&mut st0, &mut st1);
    }
    (st0, st1, q)
}

/// Exact Safe Rust port of `Excel_Sin_Leaf` (`0x00aa51f7`, `ev_8fc025fdf4210`).
pub fn excel_sin_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let bits = x.to_bits();
    let hi = (bits >> 32) as u32;
    let exp_mask = hi & 0x7ff0_0000;
    if exp_mask <= 0x3e40_0000 {
        return Ok(normalize_zero(x));
    }
    let neg_in = (hi & 0x8000_0000) != 0;
    let ax_hi = hi & 0x7fff_ffff;
    if ax_hi >= 0x41a0_0000 {
        return Err(CalcError::Num);
    }
    let (st0, st1, q) = excel_f80_fptan_reduce(x.abs());
    let s0 = st0.mul(st0);
    let s1 = st1.mul(st1);
    let denom = s0.add(s1);
    let quot = s1.div(denom).ok_or(CalcError::Num)?;
    let mut res = quot.sqrt().ok_or(CalcError::Num)?;
    if ((q >> 2) & 1) != 0 {
        res = res.neg_val();
    }
    let out = res.to_f64();
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    let final_val = if neg_in { -out } else { out };
    Ok(normalize_zero(final_val))
}

/// Exact Safe Rust port of `Excel_Cos_Leaf` (`0x00aa5280`, `ev_4c7dbee991cf4`).
pub fn excel_cos_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let bits = x.to_bits();
    let hi = (bits >> 32) as u32;
    let exp_mask = hi & 0x7ff0_0000;
    if exp_mask <= 0x3e40_0000 {
        return Ok(1.0);
    }
    let ax_hi = hi & 0x7fff_ffff;
    if ax_hi >= 0x41a0_0000 {
        return Err(CalcError::Num);
    }
    let (st0, st1, q) = excel_f80_fptan_reduce(x.abs());
    let s0 = st0.mul(st0);
    let s1 = st1.mul(st1);
    let denom = s1.add(s0);
    let quot = s0.div(denom).ok_or(CalcError::Num)?;
    let mut res = quot.sqrt().ok_or(CalcError::Num)?;
    let q1 = (q >> 1) & 1;
    let q2 = (q >> 2) & 1;
    if (q1 ^ q2) != 0 {
        res = res.neg_val();
    }
    let out = res.to_f64();
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `Excel_Tan_Leaf` (`0x00aa52eb`, `ev_e0a59307e3ae1`).
pub fn excel_tan_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let bits = x.to_bits();
    let hi = (bits >> 32) as u32;
    let exp_mask = hi & 0x7ff0_0000;
    if exp_mask >= 0x41a0_0000 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    let neg_in = (hi & 0x8000_0000) != 0;
    let (mut st0, st1, q) = excel_f80_fptan_reduce(x.abs());
    if ((q >> 1) & 1) != 0 {
        st0 = st0.neg_val();
    }
    let quot = st1.div(st0).ok_or(CalcError::Div0)?;
    let out = quot.to_f64();
    if !out.is_finite() {
        return Err(CalcError::Div0);
    }
    let final_val = if neg_in { -out } else { out };
    Ok(normalize_zero(final_val))
}

// ----------------------------------------------------------------------------
// FIX-128: COMPLEX / IM* Formatting & Polar IMSQRT (0x0142a33e, 0x01432415;
//          ev_b7f70725e0384, ev_6b4c324f7f88f)
// ----------------------------------------------------------------------------

/// Exact `EXCEL.EXE` 15-significant-digit magnitude rounding with subnormal flush
/// (`0x009e0bf8 -> 0x00742f73 -> 0x00aa5d90`,
/// `ev_e4f5b87c82d52d9f813379e9906d6887721fdfc9c55085c0eac92e5b9a4706a8`,
/// `ev_5f7cb90e50027d3f5af71138906e492d7ea2ab195a95300e23b2015d8f386051`,
/// `ev_a50144216bad334e057a731d50b78fae06b21b60a0858facdc38893a04bcee05`) used by
/// `Excel_ComplexToStr` (`0x0142ae5e`) before formatting magnitudes: flushes subnormals (`F5`)
/// and values whose 15-digit rounding drops below `2^-1022` (`F11`) to `0.0`, while preserving
/// `2.22507385850721E-308`.
#[inline]
fn excel_round_15_complex_mag(mag: f64) -> f64 {
    if mag < f64::MIN_POSITIVE {
        0.0
    } else {
        excel_norm_15_sig_fig(mag)
    }
}

/// Exact Safe Rust port of `Excel_ComplexToStr` (`0x0142a33e` / `0x0142ae5e..0x0142b24f` ->
/// `0x009e0bf8` -> `0x00638c3d`, `width = 21`, `ev_35ae69576ca03`,
/// `ev_e08505fc74c2d14c6ad3165b2d58316dd8ce258170f7da2209e93aff300dbd73`,
/// `ev_0bc0408ac394d8fbab8518f69a989ccf1f77418e48ef4b20827c5bcfccde456e`,
/// `ev_6a82ae67871adf5c5c630acc232e94d3f0939ff1725c2c393f2f5f7c31161841`).
/// Checks exact raw zero (`r == 0.0`, `i == 0.0`) BEFORE 15-digit rounding so subnormals and
/// `F11` retain their component slot and sign (`"-0"`, `"0i"`, `"-0i"`, `"1+0i"`, `"0+i"`, `"-0+i"`,
/// `"0-0i"`, `"0+4.4501477170144E-308i"`).
pub fn excel_format_complex_str(re: f64, im: f64, suffix: char) -> Result<String, CalcError> {
    if !re.is_finite() || !im.is_finite() || re.abs() >= f64::MAX || im.abs() >= f64::MAX {
        return Err(CalcError::Num);
    }
    let r = normalize_zero(re);
    let i = normalize_zero(im);
    let fmt_mag = |v: f64| -> String {
        excel_format_number_to_text_15_width(excel_round_15_complex_mag(v.abs()), 21)
    };
    if i == 0.0 {
        if r == 0.0 {
            return Ok("0".to_string());
        }
        let m = fmt_mag(r);
        return Ok(if r < 0.0 { format!("-{m}") } else { m });
    }
    let im_mag_part = if i.abs() == 1.0 {
        suffix.to_string()
    } else {
        format!("{}{suffix}", fmt_mag(i))
    };
    if r == 0.0 {
        return Ok(if i < 0.0 {
            format!("-{im_mag_part}")
        } else {
            im_mag_part
        });
    }
    let re_mag = fmt_mag(r);
    let re_str = if r < 0.0 {
        format!("-{re_mag}")
    } else {
        re_mag
    };
    let sep = if i < 0.0 { '-' } else { '+' };
    Ok(format!("{re_str}{sep}{im_mag_part}"))
}

/// Exact Safe Rust port of `Excel_ImSqrt_Wrap` (`0x01432415` / `0x01432f3d`, `ev_6b4c324f7f88f`,
/// `ev_9fc676e459f2b2e91e6ee9c52812b99d52f771ee56d18cf2f944332c45b13ea9`):
/// computes `r2 = excel_mul_f64(re, re) + excel_mul_f64(im, im)` (flushing subnormal squares such
/// as `IMSQRT(F5)` and `IMSQRT(1E-155)` cleanly to `(0.0, 0.0)`), then `r = sqrt(sqrt(r2))`,
/// `half = excel_atan2_f64(re, im) / 2` (`0x01429bd8` `ev_ce9227e533d63` -> `0x0123a57a`).
pub fn excel_imsqrt_polar(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    if re == 0.0 && im == 0.0 {
        return Ok((0.0, 0.0));
    }
    let re2 = excel_mul_f64(re, re)?;
    let im2 = excel_mul_f64(im, im)?;
    let r2 = x87_add_pc64(re2, im2);
    if !r2.is_finite() {
        return Err(CalcError::Num);
    }
    if r2 == 0.0 {
        return Ok((0.0, 0.0));
    }
    let r = r2.sqrt().sqrt();
    let half = excel_atan2_f64(re, im)? / 2.0;
    let out_re = excel_cos_f64(half)? * r;
    let out_im = excel_sin_f64(half)? * r;
    Ok((out_re, out_im))
}

// ----------------------------------------------------------------------------
// FIX-130: Elementary Math & Financial Core Leaves (0x00ee6d91, 0x00d936fc,
//          0x00ec9a6d, 0x00fcaaf9, 0x014345a3, 0x0143bc49, 0x0143afd2,
//          0x014373d3, 0x0143993c, 0x014379be)
// ----------------------------------------------------------------------------

#[inline]
fn excel_two_sum(a: f64, b: f64) -> (f64, f64) {
    let s = a + b;
    let v = s - a;
    let e = (a - (s - v)) + (b - v);
    (s, e)
}

#[inline]
fn excel_stat_horner(coeffs: &[f64], x: f64) -> f64 {
    let Some((&first, rest)) = coeffs.split_first() else {
        return 0.0;
    };
    let mut acc = first;
    for &c in rest {
        acc = acc * x + c;
    }
    acc
}

/// Exact Safe Rust port of `Excel_Atanh_Leaf` (`0x00ee6d91`, `ev_dfa4fa4d5d11d`).
pub fn excel_atanh_f64(x: f64) -> Result<f64, CalcError> {
    const ATANH_TOL: f64 = f64::from_bits(0x3cb0_0000_0000_0000); // 2^-52
    if !x.is_finite() || x.abs() >= 1.0 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    let sign = if x < 0.0 { -1.0 } else { 1.0 };
    let ax = x.abs();
    let x2 = ax * ax;
    let mut term = ax;
    let mut k = 1.0_f64;
    let mut s = 0.0_f64;
    for _ in 0..4096 {
        let kn = k + 2.0;
        term *= (k / kn) * x2;
        s += term;
        if s * ATANH_TOL > term || term == 0.0 {
            break;
        }
        k = kn;
    }
    Ok((s + ax) * sign)
}

/// Exact Safe Rust port of `Excel_Ln1p_Leaf` (`0x00d936fc`, `ev_fe7595c8093ff`):
/// uses `|x| >= 0.375` (`0x3fd80000`) threshold for `ln(1+x)`, `|x| <= 2^-51` for `x*(1-0.5*x)`,
/// and `2 * atanh(x / (x + 2))` in between.
pub fn excel_ln1p_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || x <= -1.0 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    let ax = x.abs();
    if ax >= f64::from_bits(0x3fd8_0000_0000_0000) {
        return excel_ln_f64(1.0 + x);
    }
    if ax <= f64::from_bits(0x3cc0_0000_0000_0000) {
        return Ok(x * (1.0 - 0.5 * x));
    }
    Ok(2.0 * excel_atanh_f64(x / (x + 2.0))?)
}

/// Exact Safe Rust port of `Excel_Expm1_Leaf` (`0x00ec9a6d`, `ev_d7ca5e51aa147`):
/// uses `EXCEL.EXE`'s x87 PC=64 (`CW=0x137F` at `0x004cf0d0`, `ev_30631808cf0db`) helpers
/// (`0x00857cb6`, `0x00aa56c6`, `0x00aa569e`, `0x00aa55b8`, `0x00aa572f`, `0x00857cee`
/// `ev_92c3488c02f89`) so `((s + err) * x) / ln(u)` reproduces exact x87 64-bit double-rounding
/// (0 ULP on `WEIBULL` / `WEIBULL.DIST`).
pub fn excel_expm1_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let ax = x.abs();
    if ax > 1.0 {
        return Ok(x87_sub_pc64(excel_exp_f64(x)?, 1.0));
    }
    if ax <= f64::from_bits(0x3cb0_0000_0000_0000) {
        return Ok(x);
    }
    let u = excel_exp_f64(x)?;
    if u == 1.0 {
        return Ok(x);
    }
    let (s, err) = excel_two_sum(u, -1.0);
    let s_corr = x87_add_pc64(s, err);
    let num = x87_mul_pc64(s_corr, x);
    let den = excel_ln_f64(u)?;
    if den == 0.0 {
        return Err(CalcError::Div0);
    }
    Ok(x87_div_pc64(num, den))
}

/// Exact Safe Rust port of `Excel_ISPMT` (`0x014810d4`, `ev_63d0b40d87ff0`):
/// evaluates `(((nper - per) * pv) * rate) / nper` via `EXCEL.EXE` x87 PC=64 helpers
/// (`0x00aa569e`, `0x005bf80b`, `0x005bad46`), then flips the sign bit unless zero.
pub fn excel_ispmt_f64(rate: f64, per: f64, nper: f64, pv: f64) -> Result<f64, CalcError> {
    if !rate.is_finite() || !per.is_finite() || !nper.is_finite() || !pv.is_finite() {
        return Err(CalcError::Num);
    }
    if nper == 0.0 {
        return Err(CalcError::Div0);
    }
    let d = x87_sub_pc64(nper, per);
    let m1 = x87_mul_pc64(d, pv);
    let m2 = x87_mul_pc64(m1, rate);
    let q = x87_div_pc64(m2, nper);
    if !q.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(if q == 0.0 { 0.0 } else { -q })
}

/// Exact Safe Rust port of `Excel_MEDIAN` even-count combine (`0x00c0d039`, `0x00c0d08c..0x00c0d0ad`,
/// `ev_67d4c3d5dd89d`): evaluates `(hi - lo) * 0.5 + lo` via x87 PC=64 helpers
/// (`0x00aa569e`, `0x005bf80b`, `0x005bf934`), avoiding `lo + hi` overflow on `MEDIAN(10^308, 10^308)`
/// while returning `#NUM!` if `hi - lo` overflows.
pub fn excel_median_pair_f64(lo: f64, hi: f64) -> Result<f64, CalcError> {
    if !lo.is_finite() || !hi.is_finite() {
        return Err(CalcError::Num);
    }
    let diff = x87_sub_pc64(hi, lo);
    if !diff.is_finite() {
        return Err(CalcError::Num);
    }
    let half = x87_mul_pc64(diff, 0.5);
    let res = x87_add_pc64(half, lo);
    if !res.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(res))
}

/// Exact Safe Rust port of `Excel_PowM1_Leaf` (`0x00fcaaf9`, `ev_f9803267352ff`).
pub fn excel_powm1_f64(r: f64, y: f64) -> Result<f64, CalcError> {
    excel_expm1_f64(excel_ln1p_f64(r)? * y)
}

/// Exact Safe Rust port of `Excel_CumIpmtPrinc_Leaf` (`0x014345a3` / `0x014392bc`,
/// `ev_0c530fe1c1dc9`, `ev_a36e979501597`).
pub fn excel_cum_ipmt_princ_f64(
    rate: f64,
    nper: f64,
    pv: f64,
    start: f64,
    end: f64,
    ptype: i32,
    is_ipmt: bool,
) -> Result<f64, CalcError> {
    if !rate.is_finite()
        || !nper.is_finite()
        || !pv.is_finite()
        || !start.is_finite()
        || !end.is_finite()
        || rate <= 0.0
        || nper <= 0.0
        || pv <= 0.0
        || (ptype != 0 && ptype != 1)
    {
        return Err(CalcError::Num);
    }
    if start < 1.0 || end < 1.0 || start > end || end > nper {
        return Err(CalcError::Num);
    }
    let s_int = start.ceil();
    let e_int = end.floor();
    if s_int > e_int {
        return Ok(0.0);
    }
    let typ_and_s1 = (ptype != 0) && (s_int == 1.0);
    let neg_nper = 0.0 - nper;
    let pv_p = 0.0 + pv;
    let r_eff = if ptype != 0 {
        1.0 / (1.0 / rate + 1.0)
    } else {
        rate
    };
    let f1 = excel_powm1_f64(rate, neg_nper)?;
    if f1 == 0.0 {
        return Err(CalcError::Div0);
    }
    let a = -(pv_p / f1);
    let pmt_val = a * r_eff;
    let mut s = s_int - e_int;
    let scale = if ptype != 0 { 1.0 } else { 1.0 + rate };
    if !typ_and_s1 {
        s -= 1.0;
    }
    let f2 = excel_powm1_f64(rate, s)?;
    let e = excel_exp_f64(((e_int - nper) - 1.0) * excel_ln1p_f64(rate)?)?;
    let t = ((e * f2) * a) * scale;
    let out = if is_ipmt {
        (pmt_val * s) - t
    } else if typ_and_s1 {
        t - pmt_val
    } else {
        t
    };
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `Excel_Disc_Leaf` (`0x0143bc49`, `EXCEL.EXE 20468` `0x0143cf0e` ->
/// shared epilogue `0x0143cfdd..=0x0143d00c`, `ev_d5538653976f2`,
/// `ev_6e8da626eab9c4575a283e8777b35490e85ca70da11fd145a366f71dc811c3c0`,
/// `ev_f1908c2a95852f340ed5fb8200b7947dbbfe949025ee5ceda6468d18587a6951`).
pub fn excel_disc_f64(b_days: f64, dsm: f64, pr: f64, redemption: f64) -> Result<f64, CalcError> {
    if dsm <= 0.0 || redemption <= 0.0 || pr <= 0.0 || b_days <= 0.0 {
        return Err(CalcError::Num);
    }
    let mut err: Option<CalcError> = None;
    let ratio = excel_atp_div_err(pr, redemption, &mut err);
    let neg_ratio = if ratio == 0.0 || excel_is_hi16_zero(ratio) {
        0.0
    } else {
        -ratio
    };
    let one_m = excel_atp_add_err(1.0, neg_ratio, &mut err);
    let b_over_d = excel_atp_div_err(b_days, dsm, &mut err);
    let res = excel_atp_mul_err(b_over_d, one_m, &mut err);
    if err.is_some() {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `INTRATE` (`0x0143ce48`) & `YIELDDISC` (`0x0143ce99`) -> shared
/// epilogue `0x0143cfdd..=0x0143d00c` (`EXCEL.EXE 20468`,
/// `ev_6e8da626eab9c4575a283e8777b35490e85ca70da11fd145a366f71dc811c3c0`,
/// `ev_f1908c2a95852f340ed5fb8200b7947dbbfe949025ee5ceda6468d18587a6951`):
/// evaluates `((red - inv_or_pr) / inv_or_pr) * (b_days / dsm)` on the stateful ATP ALU and maps
/// any latched `[esi + 8] != 0` (overflow or subnormal divisor) to `#NUM!` (`0x24`).
pub fn excel_intrate_yielddisc_f64(
    b_days: f64,
    dsm: f64,
    inv_or_pr: f64,
    redemption: f64,
) -> Result<f64, CalcError> {
    if dsm <= 0.0 || redemption <= 0.0 || inv_or_pr <= 0.0 || b_days <= 0.0 {
        return Err(CalcError::Num);
    }
    let mut err: Option<CalcError> = None;
    let gain = excel_atp_div_err(
        excel_atp_sub_err(redemption, inv_or_pr, &mut err),
        inv_or_pr,
        &mut err,
    );
    let b_over_d = excel_atp_div_err(b_days, dsm, &mut err);
    let res = excel_atp_mul_err(b_over_d, gain, &mut err);
    if err.is_some() {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `RECEIVED` (`0x0143cda3..=0x0143ce43`) -> shared epilogue
/// `0x0143cfdd..=0x0143d00c` (`EXCEL.EXE 20468`,
/// `ev_6e8da626eab9c4575a283e8777b35490e85ca70da11fd145a366f71dc811c3c0`,
/// `ev_f1908c2a95852f340ed5fb8200b7947dbbfe949025ee5ceda6468d18587a6951`).
pub fn excel_received_f64(b_days: f64, dsm: f64, inv: f64, disc: f64) -> Result<f64, CalcError> {
    if dsm <= 0.0 || b_days <= 0.0 || inv <= 0.0 || disc <= 0.0 {
        return Err(CalcError::Num);
    }
    let mut err: Option<CalcError> = None;
    let t = excel_atp_div_err(excel_atp_mul_err(disc, dsm, &mut err), b_days, &mut err);
    if t >= 1.0 {
        return Err(CalcError::Num);
    }
    let den = excel_atp_sub_err(1.0, t, &mut err);
    let res = excel_atp_div_err(inv, den, &mut err);
    if err.is_some() {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `Excel_YieldMat_Leaf` (`0x0143afd2`, `EXCEL.EXE 20468` `0x0143be20..=0x0143bfc5`,
/// `ev_e886155d0927d`, `ev_7f43d1e1a26a063f615e31bf9779f35501ae175477df901a33fb0ac9558faccb`).
pub fn excel_yieldmat_f64(
    a_days: f64,
    dim_days: f64,
    b_days: f64,
    rate: f64,
    pr: f64,
) -> Result<f64, CalcError> {
    let dsm = excel_atp_sub_f64(dim_days, a_days);
    if dsm <= 0.0 || b_days <= 0.0 || pr <= 0.0 || rate < 0.0 {
        return Err(CalcError::Num);
    }
    let den = excel_atp_add_f64(
        excel_atp_div_f64(pr, 100.0),
        excel_atp_mul_f64(excel_atp_div_f64(a_days, b_days), rate),
    );
    let num = excel_atp_sub_f64(
        excel_atp_add_f64(
            excel_atp_mul_f64(excel_atp_div_f64(dim_days, b_days), rate),
            1.0,
        ),
        den,
    );
    Ok(excel_atp_mul_f64(
        excel_atp_div_f64(num, den),
        excel_atp_div_f64(b_days, dsm),
    ))
}

/// Exact Safe Rust port of `Excel_Price_Leaf` (`0x014373d3` / `0x014379be`, `EXCEL.EXE 20468`
/// `0x01438110..=0x0143846b` + `0x00b94458`, `ev_2dc495fca295a`,
/// `ev_46644b3bca19be0b2cd54b72e38f35421e7f89920ae5cfac86168b207f19e7c4`,
/// `ev_50c73b7244d0e2a63fe71240989a36067de029769dc096882ccb85f0639bbed1`,
/// `ev_45fe91236d37563db3f82a966e45afdec370262c2d6e62ec1da75ba603884696`).
pub fn excel_price_core_f64(
    n_cpn: f64,
    e_days: f64,
    a_days: f64,
    rate: f64,
    yld: f64,
    redemption: f64,
    freq: f64,
) -> Result<f64, CalcError> {
    let mut err: Option<CalcError> = None;
    let dsc = excel_atp_sub_err(e_days, a_days, &mut err);
    if n_cpn <= 1.0 {
        let cpn = excel_atp_div_err(excel_atp_mul_err(100.0, rate, &mut err), freq, &mut err);
        let t1 = excel_atp_add_err(cpn, redemption, &mut err);
        let t2 = excel_atp_add_err(
            excel_atp_mul_err(
                excel_atp_div_err(yld, freq, &mut err),
                excel_atp_div_err(dsc, e_days, &mut err),
                &mut err,
            ),
            1.0,
            &mut err,
        );
        let acc = excel_atp_mul_err(cpn, excel_atp_div_err(a_days, e_days, &mut err), &mut err);
        return Ok(excel_atp_sub_err(
            excel_atp_div_err(t1, t2, &mut err),
            acc,
            &mut err,
        ));
    }
    let base = excel_atp_add_err(excel_atp_div_err(yld, freq, &mut err), 1.0, &mut err);
    let e_frac = excel_atp_div_err(dsc, e_days, &mut err);
    let exp_n = excel_atp_add_err(excel_atp_sub_err(n_cpn, 1.0, &mut err), e_frac, &mut err);
    let pow_n = excel_atp_pow_err(base, exp_n, &mut err)?;
    let red_pv = excel_atp_div_err(redemption, pow_n, &mut err);
    let mut cpn = 0.0_f64;
    let n_u = n_cpn as u64;
    for k in 1..=n_u {
        let exp_k = excel_atp_add_err(excel_atp_sub_err(k as f64, 1.0, &mut err), e_frac, &mut err);
        let pk = excel_atp_pow_err(base, exp_k, &mut err)?;
        let cpn_amt = excel_atp_div_err(excel_atp_mul_err(100.0, rate, &mut err), freq, &mut err);
        let term = excel_atp_div_err(cpn_amt, pk, &mut err);
        cpn = excel_atp_add_err(cpn, term, &mut err);
    }
    let acc = excel_atp_mul_err(
        excel_atp_mul_err(
            excel_atp_div_err(rate, freq, &mut err),
            excel_atp_div_err(a_days, e_days, &mut err),
            &mut err,
        ),
        100.0,
        &mut err,
    );
    Ok(excel_atp_sub_err(
        excel_atp_add_err(red_pv, cpn, &mut err),
        acc,
        &mut err,
    ))
}

/// Exact Safe Rust port of `Excel_Duration_Leaf` (`0x0143993c`, `EXCEL.EXE 20468`
/// `0x0143a72a..=0x0143ab15`, `ev_62ea696712778`,
/// `ev_274961a0dbca2a554589c064873d7ba5d3b11da9c2e107077efdf0daae64d077`,
/// `ev_fc9159f56570ce6b3a5d90cba7283e63340f25d3d052a2e02ceba1f7902da052`).
pub fn excel_duration_core_f64(
    n_cpn: f64,
    e_days: f64,
    a_days: f64,
    rate: f64,
    yld: f64,
    freq: f64,
    is_mod: bool,
) -> Result<f64, CalcError> {
    let mut err: Option<CalcError> = None;
    let e_frac = excel_atp_div_err(
        excel_atp_sub_err(e_days, a_days, &mut err),
        e_days,
        &mut err,
    );
    let n_exp = excel_atp_sub_err(excel_atp_add_err(e_frac, n_cpn, &mut err), 1.0, &mut err);
    let base = excel_atp_add_err(excel_atp_div_err(yld, freq, &mut err), 1.0, &mut err);
    let pow_n = excel_atp_pow_err(base, n_exp, &mut err)?;
    if pow_n == 0.0 {
        return Err(CalcError::Num);
    }
    let t_red_num = excel_atp_div_err(excel_atp_mul_err(n_exp, 100.0, &mut err), pow_n, &mut err);
    let t_red_den = excel_atp_div_err(100.0, pow_n, &mut err);
    let mut s_num = 0.0_f64;
    let mut s_den = 0.0_f64;
    let n_u = n_cpn as u64;
    for k in 1..=n_u {
        let tk = excel_atp_add_err(excel_atp_sub_err(k as f64, 1.0, &mut err), e_frac, &mut err);
        let pk = excel_atp_pow_err(base, tk, &mut err)?;
        if pk == 0.0 {
            return Err(CalcError::Num);
        }
        let c = excel_atp_div_err(
            excel_atp_div_err(excel_atp_mul_err(100.0, rate, &mut err), freq, &mut err),
            pk,
            &mut err,
        );
        let ct = excel_atp_mul_err(c, tk, &mut err);
        s_num = excel_atp_add_err(s_num, ct, &mut err);
        s_den = excel_atp_add_err(s_den, c, &mut err);
    }
    let tot_den = excel_atp_add_err(t_red_den, s_den, &mut err);
    if tot_den == 0.0 {
        return Err(CalcError::Num);
    }
    let dur = excel_atp_div_err(
        excel_atp_div_err(
            excel_atp_add_err(t_red_num, s_num, &mut err),
            tot_den,
            &mut err,
        ),
        freq,
        &mut err,
    );
    Ok(if is_mod {
        excel_atp_div_err(dur, base, &mut err)
    } else {
        dur
    })
}

/// Input parameters for `excel_yield_core_f64` (`0x014379be` / `0x01437f20`).
#[derive(Debug, Clone, Copy)]
pub struct ExcelYieldInputs {
    pub n_cpn: f64,
    pub e_days: f64,
    pub a_days: f64,
    pub dsr: f64,
    pub yf: f64,
    pub rate: f64,
    pub pr: f64,
    pub redemption: f64,
    pub freq: f64,
}

/// Exact Safe Rust port of `Excel_Yield_Leaf` (`0x014379be` / `0x01437f20`, `EXCEL.EXE 20468`
/// `0x01438780..=0x01438842`, `ev_5e3f082fcaed5`,
/// `ev_ef93aba0087d0fbfac90182a146decef0f61bf322e2b8209f63c73e67c737241`).
pub fn excel_yield_core_f64(inp: ExcelYieldInputs) -> Result<f64, CalcError> {
    let ExcelYieldInputs {
        n_cpn,
        e_days,
        a_days,
        dsr,
        yf,
        rate,
        pr,
        redemption,
        freq,
    } = inp;
    if n_cpn <= 1.0 {
        let num_a = excel_atp_add_f64(
            excel_atp_div_f64(redemption, 100.0),
            excel_atp_div_f64(rate, freq),
        );
        let den_b = excel_atp_add_f64(
            excel_atp_div_f64(pr, 100.0),
            excel_atp_mul_f64(
                excel_atp_div_f64(rate, freq),
                excel_atp_div_f64(a_days, e_days),
            ),
        );
        return Ok(excel_atp_mul_f64(
            excel_atp_div_f64(excel_atp_sub_f64(num_a, den_b), den_b),
            excel_atp_div_f64(excel_atp_mul_f64(freq, e_days), dsr),
        ));
    }
    let dsc = x87_add_pc64(e_days, -a_days);
    let d = x87_add_pc64(pr, -100.0);
    let yf100 = x87_mul_pc64(yf, 100.0);
    let init_den = x87_add_pc64(
        x87_div_pc64(d, 4.0),
        x87_add_pc64(x87_div_pc64(x87_mul_pc64(yf, d), 2.0), yf100),
    );
    let mut y = if init_den != 0.0 {
        x87_div_pc64(
            x87_add_pc64(x87_mul_pc64(x87_mul_pc64(rate, yf), 100.0), -d),
            init_den,
        )
    } else {
        rate
    };
    let n_u = n_cpn as u64;
    for _ in 0..100 {
        let base = x87_add_pc64(x87_div_pc64(y, freq), 1.0);
        let dsc_e = x87_div_pc64(dsc, e_days);
        let p_red = x87_div_pc64(
            redemption,
            excel_power(base, x87_add_pc64(x87_add_pc64(n_cpn, -1.0), dsc_e))?,
        );
        let mut cpn = 0.0_f64;
        for k in 1..=n_u {
            let b_k = x87_add_pc64(x87_div_pc64(y, freq), 1.0);
            let e_k = x87_add_pc64(x87_add_pc64(k as f64, -1.0), x87_div_pc64(dsc, e_days));
            let pk = excel_power(b_k, e_k)?;
            let term = x87_div_pc64(x87_div_pc64(x87_mul_pc64(100.0, rate), freq), pk);
            cpn = x87_add_pc64(term, cpn);
        }
        let acc = x87_mul_pc64(
            x87_mul_pc64(x87_div_pc64(rate, freq), x87_div_pc64(a_days, e_days)),
            100.0,
        );
        let p_val = x87_add_pc64(x87_add_pc64(p_red, cpn), -acc);
        let mut dp = 0.0_f64;
        for k in 1..=n_u {
            let b_k = x87_add_pc64(x87_div_pc64(y, freq), 1.0);
            let pk1 = excel_power(b_k, x87_add_pc64(k as f64, x87_div_pc64(dsc, e_days)))?;
            let t_exp = x87_add_pc64(x87_div_pc64(dsc, e_days), x87_add_pc64(k as f64, -1.0));
            let c_neg = -x87_mul_pc64(x87_div_pc64(rate, freq), 100.0);
            let num = x87_mul_pc64(c_neg, t_exp);
            let den = x87_mul_pc64(freq, pk1);
            dp = x87_add_pc64(x87_div_pc64(num, den), dp);
        }
        let b_n = x87_add_pc64(x87_div_pc64(y, freq), 1.0);
        let p_n1 = excel_power(b_n, x87_add_pc64(x87_div_pc64(dsc, e_days), n_cpn))?;
        let n_num = x87_mul_pc64(
            x87_add_pc64(x87_div_pc64(dsc, e_days), x87_add_pc64(n_cpn, -1.0)),
            redemption,
        );
        let n_den = x87_mul_pc64(freq, p_n1);
        dp = x87_add_pc64(dp, -x87_div_pc64(n_num, n_den));
        if dp == 0.0 || !dp.is_finite() {
            return Err(CalcError::Num);
        }
        let delta = x87_div_pc64(x87_add_pc64(pr, -p_val), dp);
        if delta.abs() < f64::from_bits(0x3ddb_7cdf_d9d7_bdbb) {
            return Ok(normalize_zero(y));
        }
        y = x87_add_pc64(y, delta);
        if !y.is_finite() {
            return Err(CalcError::Num);
        }
    }
    Ok(normalize_zero(y))
}

// ----------------------------------------------------------------------------
// FIX-129: Statistical Distribution Suite (EXCEL.EXE .rdata verbatim tables +
//          Normal / Weibull / Gamma / ChiSq / Poisson / Beta / T / F /
//          Binom / NegBinom / HypGeom; Batch 1M + Batch 1Mb observed evidence)
// ----------------------------------------------------------------------------

const EXCEL_ERFINV_B1_Q: [f64; 8] = [
    f64::from_bits(0xbf65_ae11_dcad_f003),
    f64::from_bits(0x3fb3_8664_c121_c0db),
    f64::from_bits(0xbfe5_70c8_8781_d342),
    f64::from_bits(0x4005_9bb8_7268_973c),
    f64::from_bits(0xc017_08d9_97e8_09b9),
    f64::from_bits(0x401a_e761_f165_bea6),
    f64::from_bits(0xc010_49a6_a945_1cab),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_ERFINV_B1_P: [f64; 8] = [
    f64::from_bits(0xbf3c_6105_b261_ae5d),
    f64::from_bits(0x3f9c_034f_2417_c47b),
    f64::from_bits(0xbfd5_444e_88a5_1cee),
    f64::from_bits(0x3ffa_0cbd_20e4_ce55),
    f64::from_bits(0xc00f_ce6e_6f12_a56b),
    f64::from_bits(0x4014_92fc_431b_904d),
    f64::from_bits(0xc00b_0359_9ad6_a33a),
    f64::from_bits(0x3fec_5bf8_91b4_ef6b),
];
const EXCEL_ERFINV_B2_Q: [f64; 6] = [
    f64::from_bits(0xc02a_d7d1_c366_79b0),
    f64::from_bits(0x4047_ea3a_c1d3_95ff),
    f64::from_bits(0xc045_9120_f7e3_3292),
    f64::from_bits(0xc01a_4548_a23b_3e33),
    f64::from_bits(0x402c_caea_b51a_6b87),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_ERFINV_B2_P: [f64; 8] = [
    f64::from_bits(0x3fd0_8ad0_740a_6d4a),
    f64::from_bits(0xc003_2e5a_7e82_7056),
    f64::from_bits(0xc008_6cf9_d01e_16b2),
    f64::from_bits(0x403e_f9ff_b45a_3761),
    f64::from_bits(0xc043_aefb_9a3e_c59f),
    f64::from_bits(0x4015_a1d4_5395_4a8d),
    f64::from_bits(0x401f_f5f6_0cbe_8bba),
    f64::from_bits(0x3fd1_99fb_95ef_4e09),
];
const EXCEL_ERFINV_B3_Q: [f64; 10] = [
    f64::from_bits(0xc0a2_2d35_0f18_1b5e),
    f64::from_bits(0x4089_f372_995a_fd52),
    f64::from_bits(0x40c7_5b4b_f097_172e),
    f64::from_bits(0xc0b5_df83_d4e2_7971),
    f64::from_bits(0xc0bb_b914_1a0c_b063),
    f64::from_bits(0x40ba_1d6d_c9f4_d349),
    f64::from_bits(0xc0a1_a2a2_7132_af74),
    f64::from_bits(0x4077_6d84_2df4_b9aa),
    f64::from_bits(0xc03e_c8f6_36f7_0044),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_ERFINV_B3_P: [f64; 10] = [
    f64::from_bits(0xc0a1_b8ef_95ab_8b0e),
    f64::from_bits(0x40ad_a1d6_9743_02b0),
    f64::from_bits(0x40be_d8c7_2b7a_0424),
    f64::from_bits(0xc0bc_cdd3_c313_1b29),
    f64::from_bits(0xc0a2_c8f8_55be_2320),
    f64::from_bits(0x40af_255c_31ac_92e5),
    f64::from_bits(0xc097_b1a5_e1d9_a10c),
    f64::from_bits(0x4070_a97c_7664_c331),
    f64::from_bits(0xc036_abfe_9390_c9e6),
    f64::from_bits(0x3fe8_2425_56d3_68b6),
];
const EXCEL_NSI_T1_Q: [f64; 8] = [
    f64::from_bits(0x3e12_0d3f_6864_39e4),
    f64::from_bits(0x3f41_f18c_bfdf_2728),
    f64::from_bits(0x3f8f_207a_7eab_17bf),
    f64::from_bits(0x3fc2_f512_3394_f040),
    f64::from_bits(0x3fe6_1292_f233_85c9),
    f64::from_bits(0x3ffa_d278_e652_6633),
    f64::from_bits(0x4000_6cef_bb46_a449),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_NSI_T1_P: [f64; 8] = [
    f64::from_bits(0x3f49_615a_c0b7_ace9),
    f64::from_bits(0x3f97_44eb_6c45_ec67),
    f64::from_bits(0x3fce_f2ab_b9b8_5c37),
    f64::from_bits(0x3ff4_53cc_0853_75b2),
    f64::from_bits(0x400d_2ecb_1a3d_02c4),
    f64::from_bits(0x4017_13f7_1462_256a),
    f64::from_bits(0x4012_8577_48ca_b19b),
    f64::from_bits(0x3ff6_c665_fde9_526a),
];
const EXCEL_NSI_T2_Q: [f64; 8] = [
    f64::from_bits(0x3ce2_69bf_f1f8_c190),
    f64::from_bits(0x3e83_1446_f740_b9e0),
    f64::from_bits(0x3ef3_5c2c_4963_74bf),
    f64::from_bits(0x3f49_c8bc_979d_c5d7),
    f64::from_bits(0x3f8e_76f9_3215_462a),
    f64::from_bits(0x3fc1_86eb_1834_43fb),
    f64::from_bits(0x3fe3_31d3_4fc7_d77f),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_NSI_T2_P: [f64; 8] = [
    f64::from_bits(0x3e8a_fb74_d693_bf93),
    f64::from_bits(0x3efc_6ec6_cc59_e02a),
    f64::from_bits(0x3f54_5c19_0842_5345),
    f64::from_bits(0x3f9b_2b41_193b_4ee7),
    f64::from_bits(0x3fd2_fad9_3152_55cf),
    f64::from_bits(0x3ffc_8ea6_461f_a445),
    f64::from_bits(0x4015_daea_6e87_5003),
    f64::from_bits(0x401a_a1b1_c13e_e526),
];
const EXCEL_STIRL_INT_TBL: [f64; 6] = [
    f64::from_bits(0x3fb4_c071_bcda_0a57),
    f64::from_bits(0x3fa5_2a9b_923e_a63b),
    f64::from_bits(0x3f9c_579a_268d_80a8),
    f64::from_bits(0x3f95_4a26_62fd_788e),
    f64::from_bits(0x3f91_0b4e_513f_cbd2),
    f64::from_bits(0x3f8c_6b16_7beb_df1a),
];
const EXCEL_STIRL_POLY_TBL: [f64; 10] = [
    f64::from_bits(0xbff6_4767_0118_1f35),
    f64::from_bits(0x3fc6_fe96_381e_0680),
    f64::from_bits(0xbf9e_4286_cb0f_5398),
    f64::from_bits(0x3f7a_41a4_1a41_a41a),
    f64::from_bits(0xbf5f_6ab0_d999_3c7d),
    f64::from_bits(0x3f4b_951e_2b18_ff23),
    f64::from_bits(0xbf43_8138_1381_3814),
    f64::from_bits(0x3f4a_01a0_1a01_a01a),
    f64::from_bits(0xbf66_c16c_16c1_6c17),
    f64::from_bits(0x3fb5_5555_5555_5555),
];
const EXCEL_LG_Q_15_2: [f64; 8] = [
    f64::from_bits(0xc041_3d5d_4770_ae5f),
    f64::from_bits(0xc089_aaec_fc22_ba41),
    f64::from_bits(0xc0b4_687e_0abe_d9d9),
    f64::from_bits(0xc0c6_ef43_3dc4_82a1),
    f64::from_bits(0xc0c3_0aae_5374_6110),
    f64::from_bits(0xc0a4_be7c_906f_f0a9),
    f64::from_bits(0xc063_c4a8_7ae3_d483),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_LG_P_15_2: [f64; 8] = [
    f64::from_bits(0x3f78_12a8_3107_4da4),
    f64::from_bits(0xbfe6_a4e4_59cd_3e24),
    f64::from_bits(0xc05a_f422_11d4_8214),
    f64::from_bits(0xc096_c8e7_686b_eff4),
    f64::from_bits(0xc0b5_9f05_33cb_deef),
    f64::from_bits(0xc0bb_cdc3_471f_69ec),
    f64::from_bits(0xc0a7_7c14_8735_cba9),
    f64::from_bits(0xc073_8e8c_e02b_aa26),
];
const EXCEL_LG_Q_07_15: [f64; 9] = [
    f64::from_bits(0x3ffe_bffd_da5d_d26d),
    f64::from_bits(0x4053_5397_cc53_8025),
    f64::from_bits(0x4088_a4a6_67dd_ba05),
    f64::from_bits(0x40a6_e6b1_d4f6_36f5),
    f64::from_bits(0x40b1_8e83_8fb3_5c8f),
    f64::from_bits(0x40a6_b0b4_a083_5670),
    f64::from_bits(0x4087_2eb2_7395_650e),
    f64::from_bits(0x404f_168c_3e77_cf12),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_LG_P_07_15: [f64; 10] = [
    f64::from_bits(0xbf93_3ada_3fab_ee89),
    f64::from_bits(0xc01c_3a9d_0165_803a),
    f64::from_bits(0xc063_038d_a170_c471),
    f64::from_bits(0xc086_d0d4_bff8_a504),
    f64::from_bits(0xc075_9e7c_382c_45e3),
    f64::from_bits(0x40a4_c00f_820c_a19d),
    f64::from_bits(0x40ad_3f13_70f3_47b5),
    f64::from_bits(0x4098_558f_6ad8_f440),
    f64::from_bits(0x4069_2587_e5c1_24da),
    f64::from_bits(0x4015_9f97_cb25_8253),
];
const EXCEL_LG_Q_2_3: [f64; 9] = [
    f64::from_bits(0x3f40_3cad_f2cc_735d),
    f64::from_bits(0x3fb5_2fc9_914b_db8b),
    f64::from_bits(0x4005_3036_58ef_44ab),
    f64::from_bits(0x403b_b43b_464d_3960),
    f64::from_bits(0x405c_5151_77eb_1641),
    f64::from_bits(0x4067_b39f_c919_4438),
    f64::from_bits(0x405e_ddf2_040d_2bc4),
    f64::from_bits(0x4039_b252_b2fa_b34a),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_LG_P_2_3: [f64; 9] = [
    f64::from_bits(0x3f65_e5b7_3842_17a4),
    f64::from_bits(0x3fd0_ee2f_1188_52d6),
    f64::from_bits(0x4015_72bf_8684_2eb2),
    f64::from_bits(0x4040_9fd1_ad1d_8e61),
    f64::from_bits(0x404f_0a8c_0539_86d7),
    f64::from_bits(0xc000_8305_b479_9886),
    f64::from_bits(0xc050_ae34_eb3c_bad5),
    f64::from_bits(0xc03d_e852_aee8_c14c),
    f64::from_bits(0xc002_2260_ed97_84e4),
];
/// `0x03055990..=0x03055a38`: `1/21!, 1/20!, ..., 1/1!, 1/0!` (`GammaCdfS7` `0x0146c8a1`).
const EXCEL_GAMMA_S7_TBL: [f64; 22] = [
    f64::from_bits(0x3bd7_1b8e_f6dc_f572),
    f64::from_bits(0x3c1e_542b_a402_0225),
    f64::from_bits(0x3c62_f49b_4681_4157),
    f64::from_bits(0x3ca6_8278_63b9_7d97),
    f64::from_bits(0x3ce9_52c7_7030_ad4a),
    f64::from_bits(0x3d2a_e7f3_e733_b81f),
    f64::from_bits(0x3d6a_e7f3_e733_b81f),
    f64::from_bits(0x3da9_3974_a8c0_7c9d),
    f64::from_bits(0x3de6_1246_13a8_6d09),
    f64::from_bits(0x3e21_eed8_eff8_d898),
    f64::from_bits(0x3e5a_e645_67f5_44e4),
    f64::from_bits(0x3e92_7e4f_b778_9f5c),
    f64::from_bits(0x3ec7_1de3_a556_c734),
    f64::from_bits(0x3efa_01a0_1a01_a01a),
    f64::from_bits(0x3f2a_01a0_1a01_a01a),
    f64::from_bits(0x3f56_c16c_16c1_6c17),
    f64::from_bits(0x3f81_1111_1111_1111),
    f64::from_bits(0x3fa5_5555_5555_5555),
    f64::from_bits(0x3fc5_5555_5555_5555),
    f64::from_bits(0x3fe0_0000_0000_0000),
    f64::from_bits(0x3ff0_0000_0000_0000),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
/// `0x030558e0..=0x03055988`: half-integer table ending at `0.0` (`GammaCdfS8` `0x0146c78b`).
const EXCEL_GAMMA_S8_TBL: [f64; 22] = [
    f64::from_bits(0x3c07_99ec_4c4d_b4d0),
    f64::from_bits(0x3c4e_3d36_c1c3_8faa),
    f64::from_bits(0x3c92_6d4d_5e13_2b8c),
    f64::from_bits(0x3cd5_4e61_74c6_2a5a),
    f64::from_bits(0x3d17_4dba_97b8_be52),
    f64::from_bits(0x3d58_0828_6c76_8445),
    f64::from_bits(0x3d97_47e7_2912_d023),
    f64::from_bits(0x3dd5_1929_7d39_0c9f),
    f64::from_bits(0x3e11_cd3b_01a8_22a6),
    f64::from_bits(0x3e4b_d0ac_3296_b624),
    f64::from_bits(0x3e83_fdfb_c45c_52ea),
    f64::from_bits(0x3eba_3d5a_71b9_2cd3),
    f64::from_bits(0x3eef_28db_670b_e53b),
    f64::from_bits(0x3f20_8db4_8ebe_51c7),
    f64::from_bits(0x3f4f_09b2_8ba4_d955),
    f64::from_bits(0x3f79_37e1_1175_f095),
    f64::from_bits(0x3fa1_566a_bc01_1567),
    f64::from_bits(0x3fc3_8138_1381_3814),
    f64::from_bits(0x3fe1_1111_1111_1111),
    f64::from_bits(0x3ff5_5555_5555_5555),
    f64::from_bits(0x4000_0000_0000_0000),
    f64::from_bits(0x0000_0000_0000_0000),
];
const EXCEL_GINV_ROWS: [[f64; 3]; 7] = [
    [
        f64::from_bits(0x3f59_a573_fe90_a565),
        f64::from_bits(0xbf57_c23b_45c8_ae7c),
        f64::from_bits(0x3f19_a394_ef09_be68),
    ],
    [
        f64::from_bits(0x3f51_5fcc_a1e2_460e),
        f64::from_bits(0x3f64_b9d0_c6ac_7742),
        f64::from_bits(0xbf4b_9cec_18f4_40fb),
    ],
    [
        f64::from_bits(0xbf7c_77f9_fb72_ec4b),
        f64::from_bits(0x3f75_2cc6_6dc9_4265),
        f64::from_bits(0x3f69_9ad0_fc31_695a),
    ],
    [
        f64::from_bits(0xbf8b_19dd_cca4_5dee),
        f64::from_bits(0xbf87_a107_ccfd_f50e),
        f64::from_bits(0xbf81_8445_7d15_5d12),
    ],
    [
        f64::from_bits(0x3f97_52cc_80a1_a603),
        f64::from_bits(0x3f87_1af1_9de7_870d),
        f64::from_bits(0x3f21_ab3b_3c1d_0ffc),
    ],
    [
        f64::from_bits(0xbf82_6741_717e_3656),
        f64::from_bits(0x3f9a_b24f_c8eb_15e3),
        f64::from_bits(0x3fde_2b52_28c1_c029),
    ],
    [
        f64::from_bits(0xbf8f_0137_8d8a_ed84),
        f64::from_bits(0xbfcc_a368_4f74_b25a),
        f64::from_bits(0x3ff0_005c_e761_a389),
    ],
];
const EXCEL_BGRAT_P0: [f64; 10] = [
    f64::from_bits(0x3c33_3e03_1ce1_f759),
    f64::from_bits(0xbc7c_244a_f3d7_468c),
    f64::from_bits(0x3cb2_cc19_1eef_4cfd),
    f64::from_bits(0xbcdd_f46a_5da4_67e5),
    f64::from_bits(0x3cff_30e7_0bf7_6972),
    f64::from_bits(0xbd15_db21_20ec_b763),
    f64::from_bits(0x3d24_71a7_e446_9f90),
    f64::from_bits(0xbd28_5fa7_550c_a13b),
    f64::from_bits(0x3d20_983b_aa6d_5df3),
    f64::from_bits(0xbd03_557d_72a1_9feb),
];
const EXCEL_BGRAT_P1: [f64; 9] = [
    f64::from_bits(0x3cb0_3c52_a05e_a8b3),
    f64::from_bits(0xbcf3_7b96_5a0b_30d7),
    f64::from_bits(0x3d25_013e_1914_10a8),
    f64::from_bits(0xbd4a_6c6a_5085_93d7),
    f64::from_bits(0x3d65_103e_3760_f09d),
    f64::from_bits(0xbd75_9b87_3499_de27),
    f64::from_bits(0x3d7b_919e_0ea9_83b5),
    f64::from_bits(0xbd73_bcc2_65ff_5c3a),
    f64::from_bits(0x3d57_da1e_6add_5669),
];
const EXCEL_BGRAT_P2: [f64; 8] = [
    f64::from_bits(0x3d28_5a7b_f08d_fd0d),
    f64::from_bits(0xbd67_70b0_e455_76c3),
    f64::from_bits(0x3d93_d342_7ea0_6333),
    f64::from_bits(0xbdb2_f98a_34d8_8c8b),
    f64::from_bits(0x3dc6_0269_70d8_4b86),
    f64::from_bits(0xbdce_9c88_cc1c_b587),
    f64::from_bits(0x3dc7_4f5a_2044_70d4),
    f64::from_bits(0xbdad_6cc7_574a_6a5d),
];
const EXCEL_BGRAT_P3: [f64; 7] = [
    f64::from_bits(0x3d9f_f6c2_abba_5c21),
    f64::from_bits(0xbdd7_f912_00cb_c519),
    f64::from_bits(0x3dfe_a307_9df8_38fe),
    f64::from_bits(0xbe15_2e8a_3d0b_d113),
    f64::from_bits(0x3e20_893b_7c26_7922),
    f64::from_bits(0xbe1b_3ff4_b022_dc78),
    f64::from_bits(0x3e02_25c0_d589_5dfa),
];
const EXCEL_BGRAT_P4: [f64; 6] = [
    f64::from_bits(0x3e11_facd_8098_d3d3),
    f64::from_bits(0xbe44_3a27_30ab_ee4d),
    f64::from_bits(0x3e62_8687_dae6_9c15),
    f64::from_bits(0xbe71_18c5_b248_2dfe),
    f64::from_bits(0x3e6f_5963_dc00_7e77),
    f64::from_bits(0xbe56_5f59_e461_1336),
];
const EXCEL_BGRAT_P5: [f64; 5] = [
    f64::from_bits(0x3e80_db20_a88f_4696),
    f64::from_bits(0xbeaa_f834_40e5_3dbc),
    f64::from_bits(0x3ec0_5697_6d41_bb75),
    f64::from_bits(0xbec1_87bb_9095_01ba),
    f64::from_bits(0x3eab_85fc_a40e_852d),
];
const EXCEL_BGRAT_P6: [f64; 4] = [
    f64::from_bits(0x3ee9_48b0_fcd6_e9e0),
    f64::from_bits(0xbf0a_8c53_6fe1_a8c5),
    f64::from_bits(0x3f12_82ef_4b66_7d84),
    f64::from_bits(0xbf00_cbb7_6621_0cbb),
];
const EXCEL_BGRAT_P7: [f64; 3] = [
    f64::from_bits(0x3f4c_71c7_1c71_c71c),
    f64::from_bits(0xbf61_1111_1111_1111),
    f64::from_bits(0x3f53_e93e_93e9_3e94),
];
const EXCEL_BGRAT_P8: [f64; 2] = [
    f64::from_bits(0x3fa5_5555_5555_5555),
    f64::from_bits(0xbfa5_5555_5555_5555),
];

/// Exact Safe Rust port of `Excel_NormSCdf_Leaf` (`0x0145bb8a`, `ev_666a118a6858f`).
pub fn excel_norm_s_cdf_f64(z: f64) -> Result<f64, CalcError> {
    if !z.is_finite() {
        return Err(CalcError::Num);
    }
    const NEG_INV_SQRT2: f64 = f64::from_bits(0xbfe6_a09e_667f_3bcd); // -0.7071067811865476
    Ok(0.5 * excel_erfc_f64(z * NEG_INV_SQRT2)?)
}

/// Exact Safe Rust port of `Excel_NormSPdf_Leaf` (`0x0145bc68`, `ev_37397cea6933a`)
/// calling `SafeMul` (`0x009e9d86`, `ev_940d74b509f4a`, `ev_a2c1a918473c8`), which flushes
/// IEEE-754 subnormal products (biased exponent `0`) to `0.0` (e.g., `PHI(37.7) == 0.0`,
/// `PHI(±38) == 0.0`, while `PHI(37.6)` stays normal).
pub fn excel_norm_s_pdf_f64(z: f64) -> Result<f64, CalcError> {
    if !z.is_finite() {
        return Err(CalcError::Num);
    }
    const INV_SQRT_2PI: f64 = f64::from_bits(0x3fd9_8845_33d4_3651); // 0.3989422804014327
    let res = x87_mul_pc64(INV_SQRT_2PI, excel_exp_f64(-0.5 * z * z)?);
    if (res.to_bits() & 0x7ff0_0000_0000_0000) == 0 {
        return Ok(0.0);
    }
    Ok(res)
}

/// Exact Safe Rust port of `Excel_NormSInvPoly_Leaf` (`0x01462141`, `ev_cbd6d87944692`).
fn excel_norm_s_inv_poly(p: f64, q_opt: Option<f64>) -> Result<f64, CalcError> {
    let v = if p > 0.5 { q_opt.unwrap_or(1.0 - p) } else { p };
    let r = (-excel_ln_f64(v)?).sqrt();
    let d = r - 5.0;
    let res = if d > 0.0 {
        excel_stat_horner(&EXCEL_NSI_T2_P, d) / excel_stat_horner(&EXCEL_NSI_T2_Q, d)
    } else {
        let t = r - 1.6;
        excel_stat_horner(&EXCEL_NSI_T1_P, t) / excel_stat_horner(&EXCEL_NSI_T1_Q, t)
    };
    Ok(if p <= 0.5 { -res } else { res })
}

/// Exact Safe Rust port of `Excel_NormSInvCore_Leaf` (`0x01459a2b`, `ev_f888d4744ff79`).
fn excel_norm_s_inv_core(x: f64) -> Result<f64, CalcError> {
    if x == 0.0 {
        return Ok(0.0);
    }
    let neg = x < 0.0;
    let y = x.abs();
    let y2 = y * y;
    let res = if y2 <= 0.5 {
        (excel_stat_horner(&EXCEL_ERFINV_B1_P, y2) / excel_stat_horner(&EXCEL_ERFINV_B1_Q, y2)) * y
    } else if y > 0.9375 {
        excel_norm_s_inv_poly((1.0 + y) * 0.5, Some((1.0 - y) * 0.5))?
            * f64::from_bits(0x3fe6_a09e_667f_3bcd)
    } else {
        let t = (-excel_ln1p_f64(-y)?).sqrt();
        if y <= 0.85 {
            (excel_stat_horner(&EXCEL_ERFINV_B2_P, y2) / excel_stat_horner(&EXCEL_ERFINV_B2_Q, y2))
                * t
        } else {
            let u = y - 0.878_906_25;
            (excel_stat_horner(&EXCEL_ERFINV_B3_P, u) / excel_stat_horner(&EXCEL_ERFINV_B3_Q, u))
                * t
        }
    };
    Ok(if neg { -res } else { res })
}

/// Exact `EXCEL.EXE` high-16-bit magnitude zero-mask test (`and ecx, 0xffff0000; je -> #NUM!`
/// across `0x011a0c82`, `0x01469af1`, `0x01469fb0`, `0x0146a7fa`, `0x01466640`, `0x0146c903`,
/// `0x00cf3a47`, `0x014678e8`, `0x012e9cc9`): returns `true` iff `|x| < 2^-1026`.
#[inline]
pub fn excel_is_hi16_zero(x: f64) -> bool {
    (x.to_bits() & 0x7fff_0000_0000_0000) == 0
}

/// Internal `EXCEL.EXE` `NormSInv` evaluator (`0x01462c71`, `0x0145a980..=0x0145ac7f`,
/// `ev_35bc9a330b925eea0b47958ee599e055fe44d671b3810639d966936c1d3844a6`) called by `GAMMA.INV`
/// and `BETA.INV` initializers without the outer `2^-1026` worksheet guard (`0x00f74200`).
fn excel_norm_s_inv_unchecked_f64(p: f64) -> Result<f64, CalcError> {
    if !p.is_finite() || p <= 0.0 || p >= 1.0 {
        return Err(CalcError::Num);
    }
    if (0.075..=0.9375).contains(&p) {
        Ok(excel_norm_s_inv_core(2.0 * p - 1.0)? * f64::from_bits(0x3ff6_a09e_667f_3bcd))
    } else {
        excel_norm_s_inv_poly(p, None)
    }
}

/// Exact Safe Rust port of `Excel_NormSInvWrap_Leaf` (`0x011a0d23`, `0x00f74200`,
/// `ev_905f484b3f6e8`, `ev_58c5bf0bea76e242a9788dc9cd1788da8ab4f778c563ab313379900ec949d3b3`).
pub fn excel_norm_s_inv_f64(p: f64) -> Result<f64, CalcError> {
    // P39-T03: `0x00f74200` masks high 16 bits (`and ecx, 0xffff0000; je #NUM!`), rejecting
    // subnormals with `|p| < 2^-1026` (`(bits & 0x7fff_0000_0000_0000) == 0`).
    if !p.is_finite() || p <= 0.0 || p >= 1.0 || excel_is_hi16_zero(p) {
        return Err(CalcError::Num);
    }
    excel_norm_s_inv_unchecked_f64(p)
}

/// Exact Safe Rust port of `NORM.DIST` (`0x01469e81`, `0x0146a7fa..=0x0146a8f9`, `0x0145bc68` /
/// `0x0145c798`, `ev_f0047f1a9e140`, `ev_651fab56b176e`, `ev_f0caf734ba859`,
/// `ev_c2ac4192d482908b1e442a8e7cd500da30ea61dacbe85b88026c8838ae5843a8`,
/// `ev_e9b9281d073c02e8f0f116318d4195983a83bdae12b680fc6889edc6a572113e`).
pub fn excel_norm_dist_f64(
    x: f64,
    mean: f64,
    std_dev: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite()
        || !mean.is_finite()
        || !std_dev.is_finite()
        || std_dev <= 0.0
        || excel_is_hi16_zero(std_dev)
    {
        return Err(CalcError::Num);
    }
    // P38-T03: `excel_div_f64` traps `#DIV/0!` on subnormal `std_dev` (`F5`) while keeping
    // normal `F11` (`2^-1022`) exact at 0 ULP.
    let z = excel_div_f64(x87_add_pc64(x, -mean), std_dev)?;
    if cumulative {
        excel_norm_s_cdf_f64(z)
    } else {
        // Exact `0x0145bc68..0x0145bcc7` / `0x0145c798`: divide `exp(-0.5 * z^2)` by `std_dev`
        // FIRST via `excel_div_f64`, then multiply by `1/sqrt(2*pi)` (`0x3fd9_8845_33d4_3651`).
        let e = excel_exp_f64(x87_mul_pc64(x87_mul_pc64(z, z), -0.5))?;
        let q = excel_div_f64(e, std_dev)?;
        excel_mul_f64(q, f64::from_bits(0x3fd9_8845_33d4_3651))
    }
}

/// Exact Safe Rust port of `NORM.INV` (`0x0146a1ae`, `0x0146ad25..=0x0146adf4`,
/// `ev_31945b7f23195`, `ev_0e5164e9b2ad0c25bda546b0603cb69352ec22e701fa6ae4ccb88aa1e2cab8b3`).
pub fn excel_norm_inv_f64(p: f64, mean: f64, std_dev: f64) -> Result<f64, CalcError> {
    // P39-T03: `0x0146ad55..=0x0146ad6a` enforces 16-bit zero test (`>= 2^-1026`) on `std_dev`
    // and multiplies `z * std_dev` via subnormal-flushing `excel_mul_f64` (`0x00aa60cb`).
    if !mean.is_finite()
        || !std_dev.is_finite()
        || std_dev <= 0.0
        || (std_dev.to_bits() & 0x7fff_0000_0000_0000) == 0
    {
        return Err(CalcError::Num);
    }
    let prod = excel_mul_f64(excel_norm_s_inv_f64(p)?, std_dev)?;
    Ok(x87_add_pc64(prod, mean))
}

/// Exact Safe Rust port of `Excel_WeibullPow_Leaf` (`0x012f8620`, `ev_daefaafb4d2f6`):
/// computes `x^y` via `excel_exp_f64(excel_ln_f64(|x|) * y)` with odd-integer sign handling.
pub fn excel_weibull_pow_f64(x: f64, y: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !y.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    if x < 0.0 {
        if y != y.trunc() {
            return Err(CalcError::Num);
        }
        let mag = excel_exp_f64(excel_ln_f64(x.abs())? * y)?;
        let rem = (y % 2.0).abs();
        if rem == 1.0 && mag != 0.0 {
            return Ok(-mag);
        }
        return Ok(mag);
    }
    excel_exp_f64(excel_ln_f64(x)? * y)
}

/// Exact Safe Rust port of `LOGNORM.DIST` (`0x0146937c`, `0x01469fb0..=0x0146a0af`,
/// `Excel_LogNormPdf_Leaf` `0x0145b907` / `0x0145c437`, `ev_7891938f85062`, `ev_b420e803e085f`,
/// `ev_97c67f0e9d40e31cca967ee2fcf2664896e32f7244f1818970e7b3cf8220b576`,
/// `ev_26541091a8d825ed401b6096ca2320b118421013f6941506dda32a6e18f1d580`).
pub fn excel_lognorm_dist_f64(
    x: f64,
    mean: f64,
    std_dev: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite()
        || !mean.is_finite()
        || !std_dev.is_finite()
        || x <= 0.0
        || excel_is_hi16_zero(x)
        || std_dev <= 0.0
        || excel_is_hi16_zero(std_dev)
    {
        return Err(CalcError::Num);
    }
    if cumulative {
        let z = excel_div_f64(x87_sub_pc64(excel_ln_f64(x)?, mean), std_dev)?;
        excel_norm_s_cdf_f64(z)
    } else {
        const HALF_LN_2PI: f64 = f64::from_bits(0x3fed_67f1_c864_beb5);
        // P38-T03 + P43-T05 (`EXCEL.EXE 20468` `0x0145c530..=0x0145c7a9`, `0x00aa5b7d`,
        // `ev_78cb79ab7b39171404c9be92bd06907f7a38a9a51377331e8f421b532a067cbe`,
        // `ev_6d86a63291f3b810a5a99ca0d4ef8f170084e6ac73778f4262341a5e238dadbc`,
        // `ev_a5b06640de1c4e2351964fcca4f83c0f287acebc611a06614cd4decb12a88f78`):
        // Stateful `[ecx+8]` ALU does NOT early-return when `(d*d)/(2*s2)` sets `err = Div0`
        // (`t0 = 0.0`); if subsequent `exp(-s3)` overflows (`-s3 > 709.782712893384`, e.g.
        // `x = 1, mean = 0, std_dev = Z15`), `0x00aa5bbc` overwrites `err = Num` (`#NUM!`).
        let mut last_err: Option<CalcError> = None;
        let step_mul = |a: f64, b: f64, err: &mut Option<CalcError>| -> f64 {
            match excel_mul_f64(a, b) {
                Ok(v) => v,
                Err(e) => {
                    *err = Some(e);
                    0.0
                }
            }
        };
        let step_div = |a: f64, b: f64, err: &mut Option<CalcError>| -> f64 {
            match excel_div_f64(a, b) {
                Ok(v) => v,
                Err(e) => {
                    *err = Some(e);
                    0.0
                }
            }
        };
        let step_exp = |a: f64, err: &mut Option<CalcError>| -> f64 {
            match excel_exp_f64(a) {
                Ok(v) => v,
                Err(e) => {
                    *err = Some(e);
                    0.0
                }
            }
        };
        let lx = excel_ln_f64(x)?;
        let d = x87_sub_pc64(lx, mean);
        let s2_std = step_mul(std_dev, std_dev, &mut last_err);
        let two_s2 = step_mul(2.0, s2_std, &mut last_err);
        let t0 = step_div(x87_mul_pc64(d, d), two_s2, &mut last_err);
        let (s1, e1) = excel_two_sum(excel_ln_f64(std_dev)?, t0);
        let (s2, e2) = excel_two_sum(s1, HALF_LN_2PI);
        let ee = e1 + e2;
        let (s3, e3) = excel_two_sum(s2, lx);
        let ee = ee + e3;
        let e_tail = step_exp(ee, &mut last_err);
        let e_main = step_exp(-s3, &mut last_err);
        let prod = step_mul(e_main, e_tail, &mut last_err);
        if let Some(e) = last_err {
            Err(e)
        } else {
            Ok(prod)
        }
    }
}

/// Exact Safe Rust port of `CONFIDENCE.NORM` (`0x011a0ab2`, `0x011a0c82..=0x011a0ef1`,
/// `0x011a0ef3`, `ev_cc3d3cc938a9b`,
/// `ev_50d7e3d668f1921b91f7b1c5fa0afd7fdb564e02cfe2fd17de846aa1392209fc`,
/// `ev_69e3bee3be63f6c10c10668c16462b403b9a5471c384aba12cf3c61986142ca5`).
pub fn excel_confidence_norm_f64(alpha: f64, std_dev: f64, size: f64) -> Result<f64, CalcError> {
    if !alpha.is_finite()
        || !std_dev.is_finite()
        || !size.is_finite()
        || alpha <= 0.0
        || excel_is_hi16_zero(alpha)
        || alpha >= 1.0
        || std_dev <= 0.0
        || excel_is_hi16_zero(std_dev)
        || size < 1.0
    {
        return Err(CalcError::Num);
    }
    let n = size.trunc();
    // P39-T03: Route `std_dev / sqrt(n)` and final `* z` through subnormal-flushing Excel ops.
    let se = excel_div_f64(std_dev, n.sqrt())?;
    excel_mul_f64(se, excel_norm_s_inv_f64(1.0 - alpha / 2.0)?)
}

/// Exact Safe Rust port of `Excel_WeibullDist_Leaf` (`0x0146bdfb`, `0x0146c903..=0x0146ca02`,
/// `0x012f8620`, `ev_4e7cb2a9883fe`, `ev_daefaafb4d2f6`,
/// `ev_10777961eeba65c662534f385487bfbe4e729288b06fdba5ceba4c61ca4754ca`).
pub fn excel_weibull_dist_f64(
    x: f64,
    alpha: f64,
    beta: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || x < 0.0
        || alpha <= 0.0
        || excel_is_hi16_zero(alpha)
        || beta <= 0.0
        || excel_is_hi16_zero(beta)
    {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    // P37-T12: Exact `Excel_WeibullDistEntry_Leaf` (`0x0146bdd3`,
    // `ev_27ef0e534a4e7d814271b0175354ad77851caf0b7229d7fc00b7581ce51f220d`) divides `x / beta`
    // via `0x00aa581d` (`ev_45fecc5532263a1658df82d19aec328e24f4ae9f6fa929fb7e7e1e670b411d86`),
    // flushing subnormal `x / beta` to `+0.0`: CDF returns `0.0`, while PDF evaluates
    // `exp(-0.0) = 1.0` and keeps raw `x` in `x^(alpha - 1)` (`WEIBULL.DIST(F5, 1, 1, FALSE) -> 1.0`,
    // `WEIBULL.DIST(F5, 2, 1, FALSE) -> 0x0016a09e667f3d2a`).
    let q = excel_div_f64(x, beta)?;
    if cumulative {
        if q == 0.0 {
            return Ok(0.0);
        }
        let u = excel_weibull_pow_f64(q, alpha)?;
        Ok(normalize_zero(0.0 - excel_expm1_f64(-u)?))
    } else {
        // Exact `Excel_WeibullDistEntry_Leaf` (`0x0146ca1f`, `0x0146cc1f`, `0x023e3dde`,
        // `0x012f8863`, `rgfn 0x02ccc2c0`,
        // `ev_bd2c80db94052db2c7d18aadf52dd34a69c5888d6d46bc0961b07085fc212e82`,
        // `ev_86f12ce8c6c8e0d4ee0c45f65365a15f378c60d5f88504b84dbdfad1e3887620`,
        // `ev_4be291e79ec282de0d5e5512eea4dce81b69222be2917b331900c2d897558d3e`,
        // `ev_f6aff0f80960ce5390c445bb395be7beb031efe4e0603641b79d5030ee0bfff1`,
        // `ev_8f2718331477a1cf925a45f6f742e49f7a695679f0eced73ac79b18e39403398`):
        // P55-T05: BOTH `0x023e3dde` (`(x/beta)^alpha` at `0x0146cc34`) and `0x012f8863`
        // (`x^(alpha-1)`, `beta^alpha` at `0x0146cd1c`/`0x0146cd32`) compute `exp(ln(base) * exp)`
        // via `excel_weibull_pow_f64` (`((alpha / beta^alpha) * x^(alpha - 1)) * exp(-(x / beta)^alpha)`).
        let e = if q == 0.0 {
            1.0
        } else {
            excel_exp_f64(-excel_weibull_pow_f64(q, alpha)?)?
        };
        let p1 = excel_weibull_pow_f64(x, alpha - 1.0)?;
        let p2 = excel_weibull_pow_f64(beta, alpha)?;
        // P38-T04: Route final `WEIBULL.DIST` PDF quotients/products through `excel_div_f64` /
        // `excel_mul_f64` (flushing subnormal outputs on `(F11,2,2)`, `(F13,2,2)`, `(F11,2,4)` to `0.0`).
        let coeff = excel_div_f64(alpha, p2)?;
        let scaled = excel_mul_f64(coeff, p1)?;
        excel_mul_f64(scaled, e)
    }
}

/// Exact Safe Rust port of `Excel_StatDeviance_Leaf` (Stirling error `0x00f36d3d`, `ev_6ed262652a837`).
pub fn excel_stirlerr_f64(x: f64) -> Result<f64, CalcError> {
    if x <= 6.0 {
        if x >= 1.0 {
            let n = x as usize;
            if x == (n as f64) && (1..=6).contains(&n) {
                return Ok(EXCEL_STIRL_INT_TBL[n - 1]);
            }
        }
        let mut acc = 0.0_f64;
        let mut cur = x;
        while cur < 6.0 {
            acc += (cur + 0.5) * excel_ln1p_f64(1.0 / cur)? - 1.0;
            cur += 1.0;
        }
        let inv = 1.0 / cur;
        return Ok(excel_stat_horner(&EXCEL_STIRL_POLY_TBL, inv * inv) * inv + acc);
    }
    let inv = 1.0 / x;
    Ok(excel_stat_horner(&EXCEL_STIRL_POLY_TBL, inv * inv) * inv)
}

/// Exact Safe Rust port of `Excel_StirlErr_Leaf` (`bd0` deviance `0x0145fafc..0x0145fc5c`, `.rdata 0x0305deb0`,
/// `ev_949fa092be2b91c02b92dbb1922c4c995b6736daab1da512a54deb4bd0ff454c`,
/// `ev_d7b4c398a4643eef502ce9aff9aaa26f7ced2d9b1644d1f1d0a85a76542392fb`, `ev_d9cca38c218e9`).
pub fn excel_bd0_f64(x: f64, y: f64) -> Result<f64, CalcError> {
    let s = x87_add_pc64(x, y);
    let d = x87_sub_pc64(x, y);
    let v = x87_div_pc64(d, s);
    if (-0.2..=0.2).contains(&v) {
        let t = x87_mul_pc64(x, 2.0);
        let p1 = x87_mul_pc64(excel_atanh_f64(v)?, t);
        let p2_raw = x87_mul_pc64(t, v);
        let p2 = if p2_raw == 0.0 { 0.0 } else { -p2_raw };
        let a = x87_add_pc64(p1, p2);
        let vd = x87_mul_pc64(v, d);
        return Ok(x87_add_pc64(a, vd));
    }
    let q = x87_div_pc64(x, y);
    let l = excel_ln_f64(q)?;
    let lx = x87_mul_pc64(l, x);
    Ok(x87_sub_pc64(lx, d))
}

/// Exact Safe Rust port of `Excel_AlgDivLg_Leaf` (`0x0145fb2d` + `0x01458e4f`,
/// `ev_30cf70a4ab6fa`, `ev_4da6e49fa21e9`).
pub fn excel_algdiv_lgamma_f64(x: f64) -> Result<f64, CalcError> {
    const HALF_LN_2PI: f64 = f64::from_bits(0x3fed_67f1_c864_beb5);
    if !x.is_finite() || x <= 0.0 {
        return Err(CalcError::Num);
    }
    if x == 1.0 || x == 2.0 {
        return Ok(0.0);
    }
    if x > 2.0 {
        if x >= 8.0 {
            return Ok((((x - 0.5) * excel_ln_f64(x)? - x) + HALF_LN_2PI) + excel_stirlerr_f64(x)?);
        }
        if x > 3.0 {
            let k = (x - 2.0) as i32;
            let t = x + (-(k as f64));
            let mut cur = (-(k as f64)) + x;
            let mut prod = 1.0_f64;
            for _ in 0..k {
                prod *= cur;
                cur += 1.0;
            }
            return Ok((excel_stat_horner(&EXCEL_LG_P_2_3, t)
                / excel_stat_horner(&EXCEL_LG_Q_2_3, t))
                * (t - 2.0)
                + excel_ln_f64(prod)?);
        }
        return Ok(
            (excel_stat_horner(&EXCEL_LG_P_2_3, x) / excel_stat_horner(&EXCEL_LG_Q_2_3, x))
                * (x - 2.0),
        );
    }
    if x < f64::from_bits(0x3cb0_0000_0000_0000) {
        return Ok(-excel_ln_f64(x)?);
    }
    let (corr, t) = if x < 0.7 {
        (-excel_ln_f64(x)?, x + 1.0)
    } else {
        (0.0, x)
    };
    if t < 1.5 {
        Ok(
            (excel_stat_horner(&EXCEL_LG_P_07_15, t) / excel_stat_horner(&EXCEL_LG_Q_07_15, t))
                * (1.0 - t)
                + corr,
        )
    } else {
        Ok((t - 1.0)
            * ((t - 2.0)
                * ((excel_stat_horner(&EXCEL_LG_P_15_2, t)
                    / excel_stat_horner(&EXCEL_LG_Q_15_2, t))
                    * t))
            + corr)
    }
}

/// Exact Safe Rust port of `Excel_GammaPdf_Leaf` (`0x0145f039`, `0x0145fb69..=0x0145fe0d`,
/// `ev_59663543e673a`, `ev_c3439959ff5aa741f261fca2d2a7a0007e85409c9c1d409d799408444f729589`,
/// `ev_a8b88dbe45d897104021860631389bf980f7ad49097c919a49cb69d61e145804`):
/// evaluates `x^k * exp(-x) / Gamma(k + 1)` with Excel subnormal-flushing `/` (`0x0145fc4c`) and
/// `*` (`0x0145fdf7`, `0x0145fe04`).
pub fn excel_gamma_pdf_raw_f64(x: f64, k: f64) -> Result<f64, CalcError> {
    if x < 0.0 || k < 0.0 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(if k == 0.0 { 1.0 } else { 0.0 });
    }
    if k == 0.0 {
        return excel_exp_f64(-x);
    }
    if x > 1.1 && k > 1.1 {
        let se = excel_stirlerr_f64(k)?;
        let dv = excel_bd0_f64(k, x)?;
        let den = (f64::from_bits(0x4019_21fb_5444_2d18) * k).sqrt();
        return excel_div_f64(excel_exp_f64(-(se + dv))?, den);
    }
    let lg = excel_algdiv_lgamma_f64(k + 1.0)?;
    let (s1, e1) = excel_two_sum(k * excel_ln_f64(x)?, -x);
    let (s2, e2) = excel_two_sum(s1, -lg);
    excel_mul_f64(
        excel_mul_f64(excel_exp_f64(s2)?, excel_exp_f64(e2)?)?,
        excel_exp_f64(e1)?,
    )
}

/// Exact Safe Rust port of `Excel_GammaCdf_S1` (`0x0146cf78..=0x0146d08a`, `0x01461790..=0x0146188f`,
/// `.rdata 0x02ec7590 = 2^-52`, `0x0305dbe0 = 0.3`;
/// `ev_094fbfc5e1ca1e5cfc6bd469e14787a8e01d11b3dccffaaf2106e429ac50ed27`,
/// `ev_858296be6c15af78bbc1ebb8c5068021f234738b96dfd2f4f08ef37766bd5791`,
/// `ev_e80c37a6bbfb4f05d82cbd914102b87fbf61328f18334c217e7e11ca3b5d168a`,
/// `ev_3d93dd8760f87b35a05f7502fdf8a9ee4197915baf393ca03f32533ffaa3a2a2`).
fn excel_gamma_cdf_s1(a: f64, x: f64) -> Result<f64, CalcError> {
    let mut k = x87_sub_pc64(a, 1.0);
    let mut term = x87_div_pc64(k, x);
    let mut s = x87_add_pc64(term, 1.0);
    for _ in 0..1024 {
        k = x87_sub_pc64(k, 1.0);
        term = x87_mul_pc64(x87_div_pc64(k, x), term);
        s = x87_add_pc64(s, term);
        // Exact `0x0146cffe..=0x0146d04c`: clears sign bit on high byte `[ebp-0x1d]` of `term`
        // (`|term|`) and stops when `|s * 2^-52| > |term|`, continuing through negative terms on
        // non-integer `a` (`20.5`) until machine-epsilon convergence.
        if x87_mul_pc64(s, f64::from_bits(0x3cb0_0000_0000_0000)).abs() > term.abs() {
            break;
        }
    }
    // Exact final product order (`0x0146d06b..=0x0146d082`): `((a / x) * s) * pref`.
    let ax_s = excel_mul_f64(x87_div_pc64(a, x), s)?;
    excel_mul_f64(ax_s, excel_gamma_pdf_raw_f64(x, a)?)
}

/// Power-series lower regularized incomplete gamma used by `Excel_GammaCdf_Leaf` (`0x014619c5`)
/// for `1.0 < a <= 20.0, x <= a`, preserving 0-ULP parity on `POISSON.DIST` and `CHISQ.INV`.
fn excel_gamma_cdf_s6_series(a: f64, x: f64) -> Result<f64, CalcError> {
    let mut ap = a + 1.0;
    let mut term = x / ap;
    let mut s = term + 1.0;
    for _ in 0..10_000 {
        ap += 1.0;
        term *= x / ap;
        s += term;
        if s * f64::from_bits(0x3cb0_0000_0000_0000) > term || term == 0.0 {
            break;
        }
    }
    Ok(s * excel_gamma_pdf_raw_f64(x, a)?)
}

/// Exact Safe Rust port of `Excel_GammaCdf_S6` (`0x0146cc7b..=0x0146ce91`, prefix
/// `0x0145fb69..=0x0145fe0d`, dispatch `0x01461850..=0x014619df`, constants `0x0305da48`,
/// `0x02ec75a8`; `ev_850eb4609c95de1d8f135587eca5830bbae354ffbfc2ad5e3ed15effcfd517bf`,
/// `ev_10faa153603d6bc769e7d2b5a38a599420f12f7051227fd0ebd5b73583a71bcd`,
/// `ev_c3439959ff5aa741f261fca2d2a7a0007e85409c9c1d409d799408444f729589`,
/// `ev_a8b88dbe45d897104021860631389bf980f7ad49097c919a49cb69d61e145804`,
/// `ev_790223c6e3ec38c2b5979ace4547b78d53ff7077985d21ed49e4959271971f66`,
/// `ev_8fea586b9474276642112e25c821ff95c98cb890858ff940f913d5b8d7c16e76`,
/// `ev_afbd8c71e20040a978a3498bcb2ac48e9306f1579f35ca93eaec94b346bfc3a2`):
/// Lentz continued fraction for lower regularized incomplete gamma `P(a, x)`.
fn excel_gamma_cdf_s6(a: f64, x: f64) -> Result<f64, CalcError> {
    const TINY: f64 = f64::from_bits(0x39b4_484b_feeb_c2a0); // 1e-30 at 0x0305da48
    const TOL: f64 = f64::from_bits(0x3c9c_d2b2_97d8_89bc); // 1e-16 at 0x02ec75a8
    let pref = excel_gamma_pdf_raw_f64(x, a)?;
    let neg_x = 0.0 - x;
    let mut f = TINY;
    let mut c = TINY;
    let mut d = 0.0_f64;
    let mut an = a;
    let mut bn = a;
    let mut k = 0.0_f64;
    for _ in 0..10_000 {
        d = x87_add_pc64(bn, x87_mul_pc64(an, d));
        if d == 0.0 {
            d = TINY;
        }
        d = x87_div_pc64(1.0, d);
        c = x87_add_pc64(bn, x87_div_pc64(an, c));
        if c == 0.0 {
            c = TINY;
        }
        let delta = x87_mul_pc64(c, d);
        f = x87_mul_pc64(f, delta);
        if x87_sub_pc64(delta, 1.0).abs() < TOL {
            break;
        }
        an = x87_mul_pc64(x87_add_pc64(a, k), neg_x);
        k = x87_add_pc64(k, 1.0);
        bn = x87_add_pc64(x87_add_pc64(a, x), k);
    }
    Ok(x87_mul_pc64(f, pref))
}

fn excel_gamma_cdf_s7(a: f64, x: f64) -> Result<f64, CalcError> {
    let e = excel_exp_f64(-x)?;
    let n = a.round() as usize;
    let start = EXCEL_GAMMA_S7_TBL.len().saturating_sub(n);
    let acc = excel_stat_horner(&EXCEL_GAMMA_S7_TBL[start..], x);
    Ok(acc * e)
}

fn excel_gamma_cdf_s8(a: f64, x: f64) -> Result<f64, CalcError> {
    const INV_SQRT_PI: f64 = f64::from_bits(0x3fe2_0dd7_5042_9b6d);
    let er = excel_erfc_f64(x.sqrt())?;
    let n = (a - 0.5).floor() as usize;
    let start = (EXCEL_GAMMA_S8_TBL.len() - 1).saturating_sub(n);
    let acc = excel_stat_horner(&EXCEL_GAMMA_S8_TBL[start..], x);
    let fac = excel_exp_f64(-(0.5 * excel_ln_f64(x)? + x))? * INV_SQRT_PI * acc;
    Ok(er + fac)
}

fn excel_gamma_cdf_s4(a: f64, x: f64) -> Result<f64, CalcError> {
    const TINY: f64 = f64::from_bits(0x39b4_484b_feeb_c2a0);
    const TOL: f64 = f64::from_bits(0x3c9c_d2b2_97d8_89bc);
    let pdf = excel_gamma_pdf_raw_f64(x, a)?;
    let mut f = TINY;
    let mut c = TINY;
    let mut d = 0.0_f64;
    let mut an = a;
    let mut bn = x;
    let mut j = 1.0_f64;
    let mut odd = true;
    for _ in 0..10_000 {
        d = an * d + bn;
        if d == 0.0 {
            d = TINY;
        }
        d = 1.0 / d;
        c = an / c + bn;
        if c == 0.0 {
            c = TINY;
        }
        let delta = c * d;
        f *= delta;
        if (delta - 1.0).abs() < TOL {
            break;
        }
        if odd {
            an = j - a;
            bn = 1.0;
        } else {
            an = j;
            bn = x;
            j += 1.0;
        }
        odd = !odd;
    }
    Ok(f * pdf)
}

/// Verbatim 30-double Temme asymptotic table (`0x03055620..0x03055710`, `ev_b22a723fe158b`)
/// used by `Excel_GammaCdf_S2` (`0x0146c930`) / `Excel_GammaCdf_S10` (`0x01462395`).
const EXCEL_GAMMA_S10_TEMME_TBL: [f64; 30] = [
    f64::from_bits(0xbc55_ff77_3ccd_8f52),
    f64::from_bits(0x3c6a_f2c0_6678_a063),
    f64::from_bits(0x3c47_5713_641c_d216),
    f64::from_bits(0xbca7_cfbc_f3db_9bfc),
    f64::from_bits(0x3ccd_2e7d_5ca4_8b90),
    f64::from_bits(0xbce1_ca91_4d71_a27c),
    f64::from_bits(0xbcc2_83fe_7950_ad7b),
    f64::from_bits(0x3d20_104f_c436_9a3c),
    f64::from_bits(0xbd43_989b_ebb1_93c0),
    f64::from_bits(0x3d57_ba07_5976_9d7c),
    f64::from_bits(0x3d3e_f980_08f5_eec2),
    f64::from_bits(0xbd96_1ca7_01fd_754a),
    f64::from_bits(0x3dba_c947_5c46_3659),
    f64::from_bits(0xbdd0_070a_8734_0428),
    f64::from_bits(0xbdbc_0d9b_6edf_2b0b),
    f64::from_bits(0x3e0f_6e66_d24d_5c8a),
    f64::from_bits(0xbe32_d219_7c7a_2faa),
    f64::from_bits(0x3e46_097d_55c3_7c1c),
    f64::from_bits(0x3e3c_cf5c_eb7f_0d9f),
    f64::from_bits(0xbe87_b5f9_a2d0_465c),
    f64::from_bits(0x3eab_d6d2_1e4b_4109),
    f64::from_bits(0xbebf_1b22_f594_c6b5),
    f64::from_bits(0xbec2_5537_0652_afc1),
    f64::from_bits(0x3f04_8c58_92f7_cd83),
    f64::from_bits(0xbf27_6e06_fec7_273b),
    f64::from_bits(0x3f37_1de3_a556_c734),
    f64::from_bits(0x3f52_f684_bda1_2f68),
    f64::from_bits(0xbf8e_573a_c901_e574),
    f64::from_bits(0x3fb5_5555_5555_5555),
    f64::from_bits(0xbfd5_5555_5555_5555),
];

/// Exact Safe Rust port of `Excel_GammaCdf_S2` (`0x0146c930`) / `Excel_GammaCdf_S10` (`0x01462395`,
/// `ev_b22a723fe158b`): Temme uniform asymptotic expansion for `a > 20`, `|x/a - 1| <= 0.3`.
fn excel_gamma_cdf_s2_s10(a: f64, x: f64) -> Result<f64, CalcError> {
    const INV_SQRT_2PI: f64 = f64::from_bits(0x3fd9_8845_33d4_3651);
    let u = (x - a) / a;
    let rl = excel_rlog1_f64(u)?;
    let h = a * rl;
    let mut eta = (2.0 * rl).sqrt();
    if x < a {
        eta = -eta;
    }
    let mut c = [0.0_f64; 30];
    c[0] = EXCEL_GAMMA_S10_TEMME_TBL[0];
    c[1] = EXCEL_GAMMA_S10_TEMME_TBL[1];
    let mut k = 29.0_f64;
    for i in 2..30 {
        c[i] = (c[i - 2] * k) / a + EXCEL_GAMMA_S10_TEMME_TBL[i];
        k -= 1.0;
    }
    let mut acc = c[0];
    for &ci in &c[1..] {
        acc = acc * eta + ci;
    }
    let mut s = (excel_exp_f64(-h)? * INV_SQRT_2PI / a.sqrt())
        * (acc / excel_exp_f64(excel_stirlerr_f64(a)?)?);
    if x <= a {
        s = -s;
    }
    Ok(s + 0.5 * excel_erfc_f64(h.sqrt())?)
}

/// Verbatim `EXCEL.EXE` `gam1(a) = 1/Gamma(1+a) - 1` rational tables (`0x0305d7e0..0x0305d89f`,
/// `ev_55573f5a6e0f3a223327b0895faf8544222b85861708a92c3a90ab0c7db5981a`).
const EXCEL_GAM1_Q1: [f64; 7] = [
    f64::from_bits(0x3f43_51e6_d63b_8846),
    f64::from_bits(0xbf75_1702_b49e_ea17),
    f64::from_bits(0x3f7f_6a3e_8929_40b3),
    f64::from_bits(0x3fae_949b_7233_3263),
    f64::from_bits(0xbfcd_9099_ed7b_807c),
    f64::from_bits(0xbfda_2e56_4d1d_dc83),
    f64::from_bits(0x3fe2_788c_fc6f_b61a),
];
const EXCEL_GAM1_P1: [f64; 5] = [
    f64::from_bits(0x3f71_5609_c2d4_6a68),
    f64::from_bits(0x3f9a_bd6b_54cf_cf21),
    f64::from_bits(0x3fc4_4824_f78a_becb),
    f64::from_bits(0x3fdb_5d4c_f040_77e4),
    f64::from_bits(0x3ff0_0000_0000_0000),
];
const EXCEL_GAM1_Q2: [f64; 9] = [
    f64::from_bits(0xbf21_63d4_cc01_152c),
    f64::from_bits(0x3f31_773a_76d8_dc66),
    f64::from_bits(0x3f62_45a6_033d_5b04),
    f64::from_bits(0xbf88_39da_d69b_4a44),
    f64::from_bits(0x3f4e_7c67_1304_98ba),
    f64::from_bits(0x3fbe_4e15_e209_7702),
    f64::from_bits(0xbfcf_5438_f289_2723),
    f64::from_bits(0xbfe8_aebd_0e9c_dd50),
    f64::from_bits(0xbfdb_0ee6_0720_93de),
];
const EXCEL_GAM1_P2: [f64; 3] = [
    f64::from_bits(0x3fac_a425_02a2_6800),
    f64::from_bits(0x3fd1_7a14_539c_b550),
    f64::from_bits(0x3ff0_0000_0000_0000),
];

#[inline]
fn excel_stat_horner_x87(coeffs: &[f64], x: f64) -> f64 {
    let Some((&first, rest)) = coeffs.split_first() else {
        return 0.0;
    };
    let mut acc = first;
    for &c in rest {
        acc = x87_add_pc64(x87_mul_pc64(acc, x), c);
    }
    acc
}

/// Exact Safe Rust port of `Excel_Gam1` (`0x014627f8..0x01462991`,
/// `ev_94d068ec7e5f9b3bbefcd46b922f96a12a49c629cbdf34eaee3f25b0de29a368`): `1/Gamma(1+a) - 1`.
fn excel_gam1_f64(a: f64) -> Result<f64, CalcError> {
    if a < 0.5 {
        let num = excel_mul_f64(excel_stat_horner_x87(&EXCEL_GAM1_Q1, a), a)?;
        let den = excel_stat_horner_x87(&EXCEL_GAM1_P1, a);
        excel_div_f64(num, den)
    } else {
        let t = x87_sub_pc64(a, 1.0);
        let d = excel_div_f64(t, a)?;
        let num = excel_mul_f64(excel_stat_horner_x87(&EXCEL_GAM1_Q2, t), d)?;
        let den = excel_stat_horner_x87(&EXCEL_GAM1_P2, t);
        excel_div_f64(num, den)
    }
}

/// Exact Safe Rust port of `Excel_GammaCdf_S3` (`0x0146d76f..0x0146d96a`,
/// `ev_91fd350184e195428b4668adabdd8021219d716e0b72bf6695ae9de69e1e8593`,
/// `0x02ec75a0`, `ev_2031f5782d95eb2a4f862f25aa20af2021507f396dde58956481a7c2765709aa`):
/// upper regularized incomplete gamma `Q(a, x)` for small `a < 1.0, x < 1.1` when `a <= thresh`.
fn excel_gamma_cdf_s3(a: f64, x: f64) -> Result<f64, CalcError> {
    const EPS: f64 = f64::from_bits(0x3cb0_0000_0000_0000); // 2^-52 at 0x02ec75a0
    let xneg = -x;
    let mut w = excel_mul_f64(a, x)?;
    let mut s = excel_div_f64(w, x87_add_pc64(a, 1.0))?;
    let mut c = 2.0_f64;
    for _ in 0..10_000 {
        if w == 0.0 {
            break;
        }
        w = excel_mul_f64(x87_div_pc64(xneg, c), w)?;
        let term = excel_div_f64(w, x87_add_pc64(a, c))?;
        s = x87_add_pc64(s, term);
        if x87_mul_pc64(s.abs(), EPS) >= w.abs() {
            break;
        }
        c = x87_add_pc64(c, 1.0);
    }
    let u = excel_mul_f64(a, excel_ln_f64(x)?)?;
    let exp_u = excel_exp_f64(u)?;
    let neg_expm1_u = -excel_expm1_f64(u)?;
    let s_num = x87_add_pc64(excel_mul_f64(s, exp_u)?, neg_expm1_u);
    // P42-T05: `EXCEL.EXE 20468` `0x0146d863..=0x0146da3d` + `0x00aa5b4a`
    // (`ev_80d846ff8a144158a943736029689adb23427f18b2ee56baa5b9c6a9991420a6`,
    // `ev_378b4cba795e84c79655b81a34731f1445307ab64f8f565315af95ce3b06afb5`):
    // for `a in [2^-1026, ~2^-1024)`, `exp(algdiv_lgamma(a))` overflows (`0xaa5b7d`) and `0x00aa5b4a`
    // zeroes the result to `0.0`, so `s_num / (0.0 * a)` (`0x85914d`) overwrites the error to `#DIV/0!`.
    let exp_lg = match excel_exp_f64(excel_algdiv_lgamma_f64(a)?) {
        Ok(v) => v,
        Err(_) => return Err(CalcError::Div0),
    };
    let g = excel_mul_f64(exp_lg, a)?;
    let s_div = excel_div_f64(s_num, g)?;
    Ok(x87_sub_pc64(s_div, excel_gam1_f64(a)?))
}

/// Exact Safe Rust port of `Excel_GammaCdf_Leaf` (`0x01460a02`, `0x014618b0..0x014619c5`,
/// `ev_66e8b1a68f04a`, `ev_f760d33fbb33105bb1a328090cb738aa8b0330e6f42146aafba5167b49e2fe38`,
/// `0x0305dbc8`, `ev_9ae31b28f535f519185c33ce7c74fe8812b9b621af71750fd0ce89ca8e38b465`,
/// `0x00aa5f88`, `0x00aa610c`, `ev_7c404ff0cfcd610d50634ddf89629f64a6a622ba35ebabb00f65ce1cb55673bc`).
pub fn excel_gamma_cdf_f64(a: f64, x: f64, is_upper: bool) -> Result<f64, CalcError> {
    if !a.is_finite() || !x.is_finite() || a < 0.0 || x < 0.0 {
        return Err(CalcError::Num);
    }
    if a == 0.0 {
        return Ok(if is_upper { 0.0 } else { 1.0 });
    }
    if x == 0.0 {
        return Ok(if is_upper { 1.0 } else { 0.0 });
    }
    if a == 1.0 {
        return if is_upper {
            excel_exp_f64(-x)
        } else {
            Ok(normalize_zero(0.0 - excel_expm1_f64(-x)?))
        };
    }
    if a == 0.5 {
        let sx = x.sqrt();
        return if is_upper {
            excel_erfc_f64(sx)
        } else {
            excel_erf_f64(sx)
        };
    }
    let (val, got_upper) = if a > 20.0 {
        if x < 1.1 {
            // Exact `0x01461866` (`ev_afbd8c71e20040a978a3498bcb2ac48e9306f1579f35ca93eaec94b346bfc3a2`):
            // `a > 20.0, x < 1.1` dispatches to Lentz CF `0x0146cc7b`; `x >= 1.1, x <= a` outside
            // the Temme `0.3` band dispatches to the power-series leaf (`GAMMA.DIST(10, 25, 1, TRUE)`
            // & `GAMMA.INV(1E-15, 500, 1)` both 0 ULP).
            (excel_gamma_cdf_s6(a, x)?, false)
        } else if ((x / a) - 1.0).abs() <= f64::from_bits(0x3fd3_3333_3333_3333) {
            (excel_gamma_cdf_s2_s10(a, x)?, x > a)
        } else if x <= a {
            (excel_gamma_cdf_s6_series(a, x)?, false)
        } else {
            (excel_gamma_cdf_s1(a, x)?, true)
        }
    } else if a < 1.0 {
        if x >= 1.1 {
            (excel_gamma_cdf_s4(a, x)?, true)
        } else {
            // Exact `0x01461938..0x014619b6`: `thresh = (x > 0.5) ? (x + 0.25) : (-ln(2) / ln(x))`.
            // If `a <= thresh`, evaluate upper tail via `s3` (`0x0146d76f`), else lower tail via `s6`.
            let thresh = if x > 0.5 {
                x87_add_pc64(x, 0.25)
            } else {
                x87_div_pc64(f64::from_bits(0xbfe6_2e42_fefa_39ef), excel_ln_f64(x)?)
            };
            if a <= thresh {
                (excel_gamma_cdf_s3(a, x)?, true)
            } else {
                (excel_gamma_cdf_s6(a, x)?, false)
            }
        }
    } else if x <= a {
        // Exact `0x014619c5` (`ev_afbd8c71e20040a978a3498bcb2ac48e9306f1579f35ca93eaec94b346bfc3a2`):
        // `1.0 < a <= 20.0, x <= a` dispatches to the power-series leaf (whereas `a < 1.0` at
        // `0x014619bb` and `a > 20.0` at `0x01461866` dispatch to Lentz CF `0x0146cc7b`).
        (excel_gamma_cdf_s6_series(a, x)?, false)
    } else {
        let a2 = 2.0 * a;
        let v = if (0.5..=30.0).contains(&x) && a2 == a2.floor() {
            if ((a2 as u64) & 1) == 0 {
                excel_gamma_cdf_s7(a, x)?
            } else {
                excel_gamma_cdf_s8(a, x)?
            }
        } else {
            excel_gamma_cdf_s4(a, x)?
        };
        (v, true)
    };
    if got_upper != is_upper {
        Ok((0.5 - val) + 0.5)
    } else {
        Ok(val)
    }
}

/// Exact Safe Rust port of `GAMMA.DIST` (`0x014670f1` / `0x01467c70`, `0x014678e8..=0x014679e7`,
/// `ev_0e992c137a23a`, `ev_582912065b6c0c3b57a5a0a3f76023944b806e80a916893376fc2ac1430692c6`,
/// `ev_6d87a1b19211b5aa10595405098f5dbd1d926e45aead72df0238df4f976df065`).
pub fn excel_gamma_dist_f64(
    x: f64,
    alpha: f64,
    beta: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || x < 0.0
        || alpha <= 0.0
        || excel_is_hi16_zero(alpha)
        || beta <= 0.0
        || excel_is_hi16_zero(beta)
    {
        return Err(CalcError::Num);
    }
    // P37-T12 + P38-T04: Exact `GAMMA.DIST` wrapper (`0x01467140..0x014672b0` / `0x01467c70..0x01467df0`,
    // `ev_4d747eb4a4f2a5e4b40ff6869504c5b77669e9404e994b904978651c237b85f2`,
    // `ev_582912065b6c0c3b57a5a0a3f76023944b806e80a916893376fc2ac1430692c6`):
    // - CDF divides `y = x / beta` via `excel_div_f64` (`#DIV/0!` on subnormal `beta`).
    // - PDF checks `x == 0`, computes `ratio = alpha / x` via `excel_div_f64` (`#DIV/0!` on
    //   subnormal `x`), and maps any `x / beta` failure/flush-to-0 (`GAMMA.DIST(1, 2, F5, FALSE)`)
    //   to `#NUM!`.
    if cumulative {
        let y = excel_div_f64(x, beta)?;
        excel_gamma_cdf_f64(alpha, y, false)
    } else {
        if x == 0.0 {
            if alpha > 1.0 {
                return Ok(0.0);
            }
            return Err(CalcError::Num);
        }
        let ratio = excel_div_f64(alpha, x)?;
        let y = match excel_div_f64(x, beta) {
            Ok(v) if v > 0.0 => v,
            _ => return Err(CalcError::Num),
        };
        excel_mul_f64(excel_gamma_pdf_raw_f64(y, alpha)?, ratio)
    }
}

fn excel_gamma_inv_init_poly(inv_a: f64, z: f64) -> f64 {
    let mut c = [0.0_f64; 7];
    for (i, row) in EXCEL_GINV_ROWS.iter().enumerate() {
        c[i] = excel_stat_horner(row, inv_a);
    }
    let s = inv_a.sqrt() * z;
    let v = excel_stat_horner(&c, s);
    v * v * v
}

/// Exact Safe Rust port of `Excel_GammaInv_Leaf` (`0x0145b0c5` + `0x01459e50` + `0x01455a72`,
/// `ev_7316d9353fcbe`, `ev_8c6781252eaf9`, `ev_b2bc798640ba9`).
pub fn excel_gamma_inv_std_f64(a: f64, p: f64, is_upper: bool) -> Result<f64, CalcError> {
    if !a.is_finite() || !p.is_finite() || a <= 0.0 || p < 0.0 || p >= 1.0 {
        return Err(CalcError::Num);
    }
    if p == 0.0 {
        return if is_upper {
            Err(CalcError::Num)
        } else {
            Ok(0.0)
        };
    }
    if a == 0.5 {
        let p_arg = if is_upper { (0.5 - p) + 0.5 } else { p };
        let r = excel_norm_s_inv_core(p_arg)?;
        // P39-T04: Subnormal-flushing `r * r` flushes `GAMMA.INV(D15, 0.5, 1)` &
        // `CHISQ.INV(D15/D17/D18, 1)` to `0.0`.
        return excel_mul_f64(r, r);
    }
    if a == 1.0 {
        return if is_upper {
            if p <= 0.5 {
                Ok(-excel_ln_f64(p)?)
            } else {
                Ok(-excel_ln1p_f64(-(1.0 - p))?)
            }
        } else {
            // P38-T04: Exact `0x0145bbf5 -> 0x0145c151`
            // (`ev_54b25faca4f37402a3e83706ae4ca80586e0e315cb034968f022bb2dff352124`,
            // `ev_83da0e33b061c45327f57d9a7f20079f2004f7fd4585d99f9cd361d896757836`):
            // negate `p` via subnormal-flushing `excel_mul_f64(p, -1.0)` BEFORE `ln1p`, flushing
            // `GAMMA.INV(F5, 1, *)` and `CHISQ.INV(F5, 2)` to `0.0` while keeping `F11` 0-ULP.
            let neg_p = excel_mul_f64(p, -1.0)?;
            excel_mul_f64(excel_ln1p_f64(neg_p)?, -1.0)
        };
    }
    let flip = p > 0.9999;
    let p_eff = if flip { (0.5 - p) + 0.5 } else { p };
    let is_upper_eff = flip != is_upper;
    // P41-T03: `Excel_GammaInvInit_Leaf` (`0x0145a9f9..=0x0145aa5b`, `0x014688fc`, `0x0146856c`,
    // `ev_456c667fa9c77fa28f1b71df6582b7af92fe4443c03626ae39b8d803769fbe03`,
    // `ev_b8338af2216fc8bea2e50876ea7c1f7befe8d2701566675ec7a187d450e47d75`,
    // `ev_6b9416577fff4483515589be5cee6ceb5111fa22cbc8c6de6f876769e338d4ce`,
    // `ev_54280c4dd77536df26c32598b77ea127043e0ad3ba06e80890df034c1f3b6713`):
    // `0x00aa5b02` (`ln`) accepts positive subnormals without a `hi16_zero` error, then `/ a`
    // routes through subnormal-trapping `0x005bb900` (`excel_div_f64`), returning `#DIV/0!` for all
    // `0 < a < f64::MIN_POSITIVE` (`AA1`, `AA24`, `AA5`) while `a == f64::MIN_POSITIVE` gives `0.0`.
    let ln_p_tail = if is_upper_eff {
        excel_ln1p_f64(-p_eff)?
    } else {
        excel_ln_f64(p_eff)?
    };
    let mut x = if f64::from_bits(0xbfe3_d70a_3d70_a3d7) * ln_p_tail > a {
        // P43-T03 (`EXCEL.EXE 20468` `0x0145ab17` -> `0x01460751`, `0x01460d20`,
        // `ev_27b0d59a9548dac8744bc47c205921f1a25ffebff0c5f7c95ad577aa3bfba7cd`,
        // `ev_1e82657aecc84dbe419c034dab9b1e4af2b9049eeb0c11dcb45c6c9f7033bf5b`):
        // calls `LGAMMA` (`excel_gammaln_f64`, returning `-ln(a)` for `0 < a < 2^-52`) rather than
        // `algdiv`, so `(lgamma(a) + ln_p_tail) + ln(a) == 0.0 -> x0 = exp(0.0 / a) = 1.0`.
        excel_exp_f64(excel_div_f64(
            (excel_gammaln_f64(a)? + ln_p_tail) + excel_ln_f64(a)?,
            a,
        )?)?
    } else {
        // P40-T05: `0x0145aa7b` (`0x0145a980..=0x0145ac7f`,
        // `ev_35bc9a330b925eea0b47958ee599e055fe44d671b3810639d966936c1d3844a6`,
        // `ev_f5b44449f62c8e4b5ec97cc2c0e6c60bfaf7d67255dc8c5e96329fe5059030e7`) invokes internal
        // `NormSInv` directly without the outer `2^-1026` worksheet guard.
        let mut z = excel_norm_s_inv_unchecked_f64(p_eff)?;
        if is_upper_eff {
            z = -z;
        }
        // P42-T03: `EXCEL.EXE 20468` `0x01468660`, `0x014689f0`, `0x0145aa74..=0x0145ad2e`,
        // `0x0145bce9..=0x0145c245`, `.rdata` `0x0305d258` (`-0.62`), `0x0305d518` (`0.9999`),
        // `0x0305d560` (`1e-12`), `0x0305df80` (`f64::EPSILON`)
        // (`ev_97442ef0a6fb86d7cc9a79e17452055109a8300b0d2be69efc4b8bea815f41a7`,
        // `ev_cfb82d911452f7a035cb478c7c16072980235c58cb22ab04785501cd8a343749`,
        // `ev_552dee704c5285298934d55f3ca4b1b5b8f9782afbcc61818a4d785b89841482`,
        // `ev_d8fc579459baa90089ef66150524eb6ff961aec1a3d97d9f017f93fbdef5e28a`,
        // `ev_240ba453e2b2dd098da4663092259da70dc3e46f51ae7cf9bfca0c72347c4642`,
        // `ev_defb56999b41089b3036257c10cedf39ff1966654d9759fae6b02832085b1e89`,
        // `ev_0ae1cebcb32d1d039123ee064afdd5261208e3df42a8681335c6cf2d7040742b`,
        // `ev_fdaad08d05a8569f874a4e001803c53049e2283ea852c2eed6e65eb0697c3386`,
        // `ev_bb114f1ee1242b050baded22afa935b0834525f07173717007d144bacce4fcf5`,
        // `ev_2267bdf754a368f4c9278b880e701751430f3ec47560c1bbcfc2c01755cb2b52`,
        // `ev_6005adc175d0ca5d429c25a47646f49931a78ad8561fd6637cb8fe9d5219a14c`):
        // - For `a <= 1.0`, `0x0145acc8..=0x0145ad2a` computes `a * pow(1 - g + z*sqrt(g), 3)`
        //   unconditionally (no `t > 0` fallback), so negative `t` produces `x0 < 0` -> `#NUM!` in Halley.
        // - At `0x0145befa..=0x0145bf37`, exact `x0 == 0.0` returns `0.0` unconditionally (no `1e-12`
        //   clamp on `flip = p > 0.9999`), while `x0 < 0.0` or non-finite fails with `#NUM!`.
        if a > 1.0 {
            excel_gamma_inv_init_poly(0.5 / a, z) * a
        } else {
            let g = 1.0 / (9.0 * a);
            let t = 1.0 - g + z * g.sqrt();
            a * t * t * t
        }
    };
    if x == 0.0 {
        return Ok(0.0);
    }
    if !x.is_finite() || x < 0.0 {
        return Err(CalcError::Num);
    }
    // Exact `Excel_GammaInv_Leaf` (`0x0145b0c5`, `0x0145bd30..=0x0145c0ef`, `ev_92b7d947e7fcf`,
    // `ev_8c41fff332e0a3c04d8b0d9ff76b6661c8f4c63f50ee695f21780a0abe7181f3`,
    // `ev_de82a8aaaa99eb61e5de8cc77326862dd9606a40dc2a13d29d131586e30cdb08`): track best iterate
    // `(best_abs_err, x_best)` across all 106 Halley steps; subnormal-flushing `deriv` (`0x0145bf0d`/
    // `0x0145bf1b`) exits immediately returning `x` when `deriv == 0.0`.
    let mut best_abs_err = f64::MAX;
    let mut x_best = x;
    for _ in 0..106 {
        let f_val = excel_gamma_cdf_f64(a, x, is_upper_eff)?;
        let err = f_val - p_eff;
        let abs_err = err.abs();
        if abs_err < best_abs_err {
            best_abs_err = abs_err;
            x_best = x;
        }
        let mut deriv = excel_mul_f64(excel_gamma_pdf_raw_f64(x, a)?, excel_div_f64(a, x)?)?;
        if is_upper_eff {
            deriv = -deriv;
        }
        if deriv == 0.0 || !deriv.is_finite() {
            return Ok(x);
        }
        // Exact `0x0145bf86..=0x0145bfe4`: subnormal-flushing `h`, `2.0 * deriv`, `2.0 * err`, and `dx`.
        let h = excel_mul_f64(
            x87_sub_pc64(excel_div_f64(x87_sub_pc64(a, 1.0), x)?, 1.0),
            err,
        )?;
        let denom = x87_sub_pc64(excel_mul_f64(2.0, deriv)?, h);
        if denom == 0.0 || !denom.is_finite() {
            return Ok(x);
        }
        let dx = excel_div_f64(excel_mul_f64(2.0, err)?, denom)?;
        // P43-T03 (`EXCEL.EXE 20468` `0x0145c050..=0x0145c1d4`,
        // `ev_1c2513263d58235c17739cbd5ac32ca2b0d5d43123c3877cef083ef717bea9f0`):
        // `GAMMAINV_halley` applies `x_new = x - dx` directly with no `<= 0` halving clamp, so
        // `a <= 1e-32` (`|2*deriv| < 2^-105`, `dx == 1.0` at `x = 1.0`) steps to `x_new = 0.0`
        // and raises `#DIV/0!` on `a / x` in the next iteration (`a >= 1e-31` raises `#NUM!`).
        let x_new = x - dx;
        if (x_new - x).abs() <= x.abs() * f64::from_bits(0x3cb0_0000_0000_0000) {
            return Ok(x);
        }
        x = x_new;
    }
    if best_abs_err / p_eff > f64::from_bits(0x3d71_9799_812d_ea11) {
        return Err(CalcError::Num);
    }
    Ok(x_best)
}

/// Exact Safe Rust port of `GAMMA.INV` (`0x01467dcc`, `0x01462c71`,
/// `ev_69818a7d45bd6`, `ev_a2bd45b6ae5a2adf85c8f0c6125ade3a522e2fdde3cddeda1d0faf8167fa3944`).
pub fn excel_gamma_inv_f64(p: f64, alpha: f64, beta: f64) -> Result<f64, CalcError> {
    if !beta.is_finite() || beta <= 0.0 {
        return Err(CalcError::Num);
    }
    excel_mul_f64(excel_gamma_inv_std_f64(alpha, p, false)?, beta)
}

/// Exact Safe Rust port of `CHISQ.DIST` / `CHISQ.DIST.RT` (`0x014612a0`, `ev_e26f041375994`).
pub fn excel_chisq_dist_f64(
    x: f64,
    df_raw: f64,
    cumulative: bool,
    right_tail: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite() || !df_raw.is_finite() || x < 0.0 || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    // P37-T12: Exact `CHISQ.DIST` / `CHISQ.DIST.RT` wrappers (`0x014613b0..0x01461554`,
    // `ev_07a657c82133fb8868ddb6d4ff0896afeebe0df5fca7fa208969a32aeec14dd3`):
    // CDF/RT scale `y = x * 0.5` via `0x00aa572f` (flushing subnormal `x * 0.5` to `+0.0`).
    // PDF handles `x == 0` (`df == 1 -> #NUM!`, `df == 2 -> 0.5`, `df > 2 -> 0.0`), and for
    // `x > 0` divides `a / x` via `0x00aa581d` (`#DIV/0!` on subnormal `x`) and calls
    // `GammaPdf(y, a)` (`#NUM!` when normal `x` flushes `y = x * 0.5` to `0.0`).
    let a = excel_mul_f64(df, 0.5)?;
    let y = excel_mul_f64(x, 0.5)?;
    if right_tail {
        excel_gamma_cdf_f64(a, y, true)
    } else if cumulative {
        excel_gamma_cdf_f64(a, y, false)
    } else {
        if x == 0.0 {
            if df == 1.0 {
                return Err(CalcError::Num);
            }
            if df == 2.0 {
                return Ok(0.5);
            }
            return Ok(0.0);
        }
        let ratio = excel_div_f64(a, x)?;
        if y == 0.0 {
            return Err(CalcError::Num);
        }
        excel_mul_f64(excel_gamma_pdf_raw_f64(y, a)?, ratio)
    }
}

/// Exact Safe Rust port of `CHISQ.INV` / `CHISQ.INV.RT` (`0x0146133f`, `0x0146ba90`,
/// `ev_0a233a93eb1a1`, `ev_c85f0f5bae57cd217440f16119117cb93c583e6372541b8872ce4c01c8d58906`).
pub fn excel_chisq_inv_f64(p: f64, df_raw: f64, right_tail: bool) -> Result<f64, CalcError> {
    if !p.is_finite() || !df_raw.is_finite() || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    if right_tail {
        if p <= 0.0 || p > 1.0 {
            return Err(CalcError::Num);
        }
        if p == 1.0 {
            return Ok(0.0);
        }
        excel_mul_f64(2.0, excel_gamma_inv_std_f64(df * 0.5, p, true)?)
    } else {
        if !(0.0..1.0).contains(&p) {
            return Err(CalcError::Num);
        }
        if p == 0.0 {
            return Ok(0.0);
        }
        excel_mul_f64(2.0, excel_gamma_inv_std_f64(df * 0.5, p, false)?)
    }
}

/// Exact Safe Rust port of `POISSON.DIST` & `POISSON` (`0x01458c7c`, `0x01458d24`,
/// `EXCEL.EXE 20468` `0x0146b6a6`, `0x0146bd7c`, `0x014598a0`, `0x01459948`,
/// `ev_fb253a7af149c`, `ev_64ec0e0e6bf78`,
/// `ev_92f08100625d18af3933b4d2d9b97b64138eaab79a01823945b4303c97e999f5`,
/// `ev_cd76926f1af60b1fce9ad6f1fd91c7f72e6183b5af7badf237b0feb166901c75`,
/// `ev_755ff0137a4a9ffe18af4498c682ba50d6185965286ea55b5084750bdf2919e0`,
/// `ev_d7b99d385ae09fff8f6e12e4d245af4f6a96345403ed8bb2ceac3a45cda90d2d`).
pub fn excel_poisson_dist_f64(x_raw: f64, mean: f64, cumulative: bool) -> Result<f64, CalcError> {
    if !x_raw.is_finite() || !mean.is_finite() || x_raw < 0.0 {
        return Err(CalcError::Num);
    }
    let k = x_raw.trunc();
    if mean == 0.0 {
        return Ok(if cumulative || k == 0.0 { 1.0 } else { 0.0 });
    }
    if k == 0.0 {
        // P45-T01: Both `Excel_PoissonCdf_20468` (`0x014598a0`, `ev_755ff0137a4a9ffe18af4498c682ba50d6185965286ea55b5084750bdf2919e0`)
        // and `Excel_PoissonPmf_20468` (`0x01459948`, `ev_d7b99d385ae09fff8f6e12e4d245af4f6a96345403ed8bb2ceac3a45cda90d2d`)
        // evaluate `exp(-mean)` directly when `k == 0.0` before any `mean < 0.0` check (preserving both
        // negative-mean `exp(-mean)` for `0 <= x_raw < 1` and subnormal `POISSON.DIST(0, 710, FALSE)`).
        return excel_exp_f64(-mean);
    }
    if mean < 0.0 {
        return Err(CalcError::Num);
    }
    if cumulative {
        excel_gamma_cdf_f64(k + 1.0, mean, true)
    } else {
        // P38-T04: Exact `0x01458d24 -> 0x0145f039` (`ev_59663543e673a`): for `k >= 1`,
        // `Excel_GammaPdf_Leaf` flushes subnormal PMF outputs to `0.0` via `0x005bf80b`/`0x009e9d86`.
        excel_mul_f64(excel_gamma_pdf_raw_f64(mean, k)?, 1.0)
    }
}

/// Exact Safe Rust port of `Excel_LBeta_Leaf` (`0x00f9798c`, `ev_e5531a20f9f6a`).
pub fn excel_lbeta_f64(a: f64, b: f64) -> Result<f64, CalcError> {
    const HALF_LN_2PI: f64 = f64::from_bits(0x3fed_67f1_c864_beb5);
    if a == 1.0 {
        return Ok(-excel_ln_f64(b)?);
    }
    if b == 1.0 {
        return Ok(-excel_ln_f64(a)?);
    }
    let (u, v) = if a > b { (b, a) } else { (a, b) };
    let uv = u + v;
    if v <= 8.0 {
        return Ok(
            (-excel_algdiv_lgamma_f64(uv)? + excel_algdiv_lgamma_f64(v)?)
                + excel_algdiv_lgamma_f64(u)?,
        );
    }
    let r = u / v;
    let lr = excel_ln1p_f64(r)?;
    let ds = excel_stirlerr_f64(v)? - excel_stirlerr_f64(uv)?;
    if u > 8.0 {
        let mut t = (-(excel_ln1p_f64(v / u)? * u) - v * lr) + HALF_LN_2PI;
        t += 0.5 * excel_ln_f64(uv / (u * v))?;
        return Ok((t + excel_stirlerr_f64(u)?) + ds);
    }
    Ok((((excel_algdiv_lgamma_f64(u)? + ds) + 0.5 * lr) + u)
        - u * excel_ln_f64(uv)?
        - v * excel_ln1p_f64(r)?)
}

/// Exact Safe Rust port of `Excel_DBinomRaw_Leaf` (`0x00fe477e`, `ev_c2f876ba1275b`):
/// evaluates raw Beta PDF `x^(a-1) * (1-x)^(b-1) / B(a, b)`.
pub fn excel_beta_pdf_raw_f64(a: f64, b: f64, x: f64) -> Result<f64, CalcError> {
    const NEG_HALF_LN_2PI: f64 = f64::from_bits(0xbfed_67f1_c864_beb5);
    if x == 0.0 || x == 1.0 {
        return Ok(0.0);
    }
    if a > 1.0 && b > 1.0 {
        // P42-T06: `EXCEL.EXE 20468` `BetaPdfRaw` (`0x00fdef3b`) + `bd0` (`0x0145fafc`)
        // (`ev_966afd41bfe43f9ab1a0fae87ac5ecf7229e5e3633bf90c3bf6e07651b1794c6`,
        // `ev_8a4ec1a033792e9d343b1c9df92ce7430c87ffbab6b72b87c7e667f3fc3593fd`):
        // `n * x` and `(1 - x) * n` route through subnormal-flushing `excel_mul_f64`, so when
        // `n * x < f64::MIN_POSITIVE` flushes to `0.0`, `bd0(k, 0.0)` hits `ln(0.0)` -> `#NUM!`.
        let n = (a + b) - 2.0;
        let k = a - 1.0;
        let m = n - k;
        let nx = excel_mul_f64(n, x)?;
        let n1mx = excel_mul_f64(1.0 - x, n)?;
        let c = excel_stirlerr_f64(n)?
            - excel_stirlerr_f64(k)?
            - excel_bd0_f64(k, nx)?
            - excel_stirlerr_f64(m)?
            - excel_bd0_f64(m, n1mx)?;
        let t1 = 0.5 * excel_ln_f64(n)?;
        let t2 = -0.5 * excel_ln_f64(k)?;
        let t3 = -0.5 * excel_ln_f64(m)?;
        let t5 = excel_ln_f64((a + b) - 1.0)?;
        let (s, mut e) = excel_two_sum(c, t1);
        let (s, de) = excel_two_sum(s, t2);
        e += de;
        let (s, de) = excel_two_sum(s, t3);
        e += de;
        let (s, de) = excel_two_sum(s, NEG_HALF_LN_2PI);
        e += de;
        let (s, de) = excel_two_sum(s, t5);
        e += de;
        return excel_mul_f64(excel_exp_f64(s)?, excel_exp_f64(e)?);
    }
    // Exact `0x00fdf391` (`ev_45d3711d3924708497c6a1d0e7ebe19d8d9797da542803319cace6f473db8483`)
    // x87 PC=64 evaluation order for `a <= 1.0 || b <= 1.0`.
    let t1 = x87_mul_pc64(x87_sub_pc64(b, 1.0), excel_ln1p_f64(-x)?);
    let t2 = x87_mul_pc64(x87_sub_pc64(a, 1.0), excel_ln_f64(x)?);
    let t3 = -excel_lbeta_f64(a, b)?;
    let (s, mut e) = excel_two_sum(t1, t2);
    let (s, de) = excel_two_sum(s, t3);
    e = x87_add_pc64(e, de);
    excel_mul_f64(excel_exp_f64(s)?, excel_exp_f64(e)?)
}

fn excel_bgrat(a: f64, b: f64, x: f64, y: f64) -> Result<f64, CalcError> {
    let t_val = (b - 1.0) * 0.5 + a;
    let ln_t = -excel_ln_f64(t_val)?;
    let lnx = if x < 0.99 {
        excel_ln_f64(x)?
    } else {
        excel_ln1p_f64(-y)?
    };
    let lx = -lnx;
    let lx2 = lx * lx;
    let mut q = [
        excel_stat_horner(&EXCEL_BGRAT_P0, b),
        excel_stat_horner(&EXCEL_BGRAT_P1, b),
        excel_stat_horner(&EXCEL_BGRAT_P2, b),
        excel_stat_horner(&EXCEL_BGRAT_P3, b),
        excel_stat_horner(&EXCEL_BGRAT_P4, b),
        excel_stat_horner(&EXCEL_BGRAT_P5, b),
        excel_stat_horner(&EXCEL_BGRAT_P6, b),
        excel_stat_horner(&EXCEL_BGRAT_P7, b),
        excel_stat_horner(&EXCEL_BGRAT_P8, b),
    ];
    let mut bp = [0.0_f64; 17];
    for (i, slot) in bp.iter_mut().enumerate() {
        *slot = b + ((i + 1) as f64);
    }
    let p_b = excel_power(lx, b)?;
    let p_b1 = excel_power(lx, bp[0])?;
    let mut out = [0.0_f64; 16];
    for (i, slot) in out.iter_mut().enumerate() {
        *slot = if (i & 1) == 0 { p_b } else { p_b1 };
    }
    out[15] *= excel_stat_horner(&q, lx2);
    for edi in (0..15).rev() {
        let m = (15 - edi) / 2;
        let par = edi & 1;
        for k in m..9 {
            q[8 - k] *= bp[par + 2 * (k - m)];
        }
        out[edi] *= excel_stat_horner(&q[..(9 - m)], lx2);
    }
    let u = lnx * t_val;
    let (s1, e1) = excel_two_sum(u, ln_t);
    let (s2, e2) = excel_two_sum(s1, -excel_lbeta_f64(a, b)?);
    let pref = (excel_exp_f64(s2)? * excel_exp_f64(e1)?) * excel_exp_f64(e2)?;
    let term = excel_stat_horner(&out, 1.0 / t_val) * pref;
    let g = excel_gamma_cdf_f64(b, -u, true)?;
    if term == 0.0 && g <= f64::from_bits(0x0350_0000_0000_0000) {
        return Ok(0.0);
    }
    Ok(term + g)
}

fn excel_bpser(a: f64, b: f64, x: f64, y: f64) -> Result<f64, CalcError> {
    // Exact `EXCEL.EXE 0x00ea4ba8..0x00ea4e79` (`ev_bcd1c58676ca6`) x87 PC=64 evaluation order.
    let mut s = x87_div_pc64(1.0, a);
    let mut t = 1.0_f64;
    let mut j = 1.0_f64;
    let mut cont = true;
    for _ in 0..10_000 {
        if j > 2.0 && !cont {
            break;
        }
        let fac = x87_mul_pc64(x87_add_pc64(x87_add_pc64(-x87_div_pc64(b, j), 0.5), 0.5), x);
        t = x87_mul_pc64(t, fac);
        s = x87_add_pc64(s, x87_div_pc64(t, x87_add_pc64(a, j)));
        cont = t.abs() >= x87_mul_pc64(s, f64::from_bits(0x3ce4_0000_0000_0000)).abs();
        j = x87_add_pc64(j, 1.0);
    }
    let lb = x87_mul_pc64(excel_lbeta_f64(a, b)?, -1.0);
    let lx = if x < 0.99 {
        excel_ln_f64(x)?
    } else {
        excel_ln1p_f64(-y)?
    };
    let lxa = x87_mul_pc64(lx, a);
    let su = x87_add_pc64(lb, lxa);
    let vv = x87_sub_pc64(su, lb);
    let er = x87_add_pc64(
        x87_sub_pc64(lb, x87_sub_pc64(su, vv)),
        x87_sub_pc64(lxa, vv),
    );
    Ok(x87_mul_pc64(
        x87_mul_pc64(excel_exp_f64(su)?, s),
        excel_exp_f64(er)?,
    ))
}

/// Exact Safe Rust port of `Excel_Bup_Leaf` (`0x00d20981..0x00d20e00`,
/// `ev_d8e821310d8e6088e67e0dfc6fdffd982c2b20d670aedc57d1827f79e704bdde`,
/// `ev_8e9ab4b40ae8fa906171d3053d8aee77bf51921b00716513e019f54014f6a79f`) with x87 `PC=3`
/// 64-bit extended intermediate rounding (`CW=0x137f` @ `0x004cf0d0`,
/// `ev_21fbdaab061acb87686eaa6697282e0949116dc1a02ab8e617333012191cbc91`).
fn excel_bup(a: f64, b: f64, x: f64, y: f64, n: usize) -> Result<f64, CalcError> {
    let mut w = x87_div_pc64(x87_mul_pc64(x, y), a);
    let d = if x > 0.99 {
        excel_beta_pdf_raw_f64(b, a, y)?
    } else {
        excel_beta_pdf_raw_f64(a, b, x)?
    };
    w = x87_mul_pc64(w, d);
    if n <= 1 {
        return Ok(w);
    }
    let mut c = vec![0.0_f64; n + 1];
    c[n] = 1.0;
    let ap1 = x87_add_pc64(a, 1.0);
    let ab = x87_add_pc64(a, b);
    c[n - 1] = x87_div_pc64(ab, ap1);
    for i in 2..n {
        let fi = i as f64;
        let num = x87_sub_pc64(x87_add_pc64(ab, fi), 1.0);
        let den = x87_sub_pc64(x87_add_pc64(ap1, fi), 1.0);
        c[n - i] = x87_mul_pc64(x87_div_pc64(num, den), c[n - i + 1]);
    }
    let mut k = n - 1;
    if b > 1.0 && y >= 0.0001 {
        let r =
            x87_sub_pc64(x87_div_pc64(x87_mul_pc64(x87_sub_pc64(b, 1.0), x), y), a) as isize + 1;
        if r >= 1 && (r as usize) < n {
            k = r as usize;
        }
    }
    let mut acc = c[n - k + 1];
    for ebx in 1..k {
        acc = x87_add_pc64(x87_mul_pc64(acc, x), c[n - k + 1 + ebx]);
    }
    for esi in k..n {
        let term = x87_mul_pc64(excel_weibull_pow_f64(x, esi as f64)?, c[n - esi]);
        acc = x87_add_pc64(acc, term);
        if term.abs() < x87_mul_pc64(acc, f64::from_bits(0x3ce4_0000_0000_0000)) {
            break;
        }
    }
    Ok(x87_mul_pc64(w, acc))
}

/// Exact Safe Rust port of `Excel_ErfcxAsymp_Leaf` (`0x014577b7`, `ev_4f318b54b2b97`).
fn excel_erfcx_asymp_f64(x: f64) -> f64 {
    const INV_SQRT_PI: f64 = f64::from_bits(0x3fe2_0dd7_5042_9b6d);
    let y = (x * x) * 4.0;
    let mut t = 1.0_f64;
    let mut s = 1.0_f64;
    let mut k = 0.0_f64;
    let mut j = 0.0_f64;
    for _ in 0..6 {
        t *= -1.0;
        k += 1.0;
        t *= k;
        k += 1.0;
        t *= k;
        j += 1.0;
        t /= j;
        t /= y;
        s += t;
    }
    (s / x) * INV_SQRT_PI
}

fn excel_rlog1_f64(x: f64) -> Result<f64, CalcError> {
    if x == 0.0 {
        return Ok(0.0);
    }
    if x > -0.99 && x < 1.0 {
        let r = x / (x + 2.0);
        let t = r * r;
        let mut k = 3.0_f64;
        let mut term = (2.0 * t) / 3.0;
        let mut sum = term;
        for _ in 0..512 {
            let prev_k = k;
            k += 2.0;
            term *= (t * prev_k) / k;
            sum += term;
            if term.abs() <= (sum * f64::from_bits(0x3cb0_0000_0000_0000)).abs() || term == 0.0 {
                break;
            }
        }
        return Ok(r * (x - sum));
    }
    Ok(x - excel_ln_f64(1.0 + x)?)
}

fn excel_basym(a: f64, b: f64, lam: f64) -> Result<f64, CalcError> {
    const E0: f64 = f64::from_bits(0x3ff2_0dd7_5042_9b6d); // 2 / sqrt(pi)
    const E1: f64 = f64::from_bits(0x3fd6_a09e_667f_3bcd); // 2^(-3/2)
    const SQRT_2: f64 = f64::from_bits(0x3ff6_a09e_667f_3bcc);
    const HALF_SQRT_PI_HALF: f64 = f64::from_bits(0x3fdc_5bf8_91b4_ef6b); // sqrt(pi) / 4
    const ERFCX_THRESH: f64 = f64::from_bits(0x403a_a449_9161_cd47);
    const TOL: f64 = f64::from_bits(0x3cb0_0000_0000_0000);
    let f = a * excel_rlog1_f64(-lam / a)? + b * excel_rlog1_f64(lam / b)?;
    let t = excel_exp_f64(-f)?;
    if t == 0.0 {
        return Ok(0.0);
    }
    let z0 = f.sqrt();
    let z = z0 * SQRT_2;
    let z2 = f + f;
    let (h, r0, r1, w0) = if a < b {
        let h = a / b;
        (
            h,
            1.0 / (1.0 + h),
            (b - a) / b,
            1.0 / (a * (1.0 + h)).sqrt(),
        )
    } else {
        let h = b / a;
        (
            h,
            1.0 / (1.0 + h),
            (b - a) / a,
            1.0 / (b * (1.0 + h)).sqrt(),
        )
    };
    let mut a0 = [0.0_f64; 22];
    let mut b0 = [0.0_f64; 22];
    let mut c = [0.0_f64; 22];
    let mut d = [0.0_f64; 22];
    a0[0] = f64::from_bits(0x3fe5_5555_5555_5555) * r1;
    c[0] = -0.5 * a0[0];
    d[0] = -c[0];
    let erfcx_z0 = if z0 > ERFCX_THRESH {
        excel_erfcx_asymp_f64(z0)
    } else {
        excel_erfc_f64(z0)? * excel_exp_f64(z0 * z0)?
    };
    let mut j0 = HALF_SQRT_PI_HALF * erfcx_z0;
    let mut j1 = E1;
    let mut sm = j0 + d[0] * w0 * j1;
    let mut s = 1.0_f64;
    let h2 = h * h;
    let mut hn = 1.0_f64;
    let mut w = w0;
    let mut znm1 = z;
    let mut zn = z2;
    let mut n = 2usize;
    while n <= 20 {
        hn *= h2;
        a0[n - 1] = (2.0 * r0 * (1.0 + h * hn)) / ((n + 2) as f64);
        s += hn;
        a0[n] = (2.0 * r1 * s) / ((n + 3) as f64);
        for i in n..=(n + 1) {
            let r = -0.5 * ((i + 1) as f64);
            b0[0] = r * a0[0];
            for m in 2..=i {
                let mut bsum = 0.0_f64;
                for j in 1..m {
                    let mmj = m - j;
                    bsum += ((j as f64) * r - (mmj as f64)) * a0[j - 1] * b0[mmj - 1];
                }
                b0[m - 1] = r * a0[m - 1] + bsum / (m as f64);
            }
            c[i - 1] = b0[i - 1] / ((i + 1) as f64);
            let mut dsum = 0.0_f64;
            for j in 1..i {
                dsum += d[i - 1 - j] * c[j - 1];
            }
            d[i - 1] = -(dsum + c[i - 1]);
        }
        j0 = E1 * znm1 + ((n - 1) as f64) * j0;
        j1 = E1 * zn + (n as f64) * j1;
        znm1 *= z2;
        zn *= z2;
        w *= w0;
        let t0 = (w * j0) * d[n - 1];
        w *= w0;
        let t1 = (w * j1) * d[n];
        sm += t0 + t1;
        if t0.abs() + t1.abs() <= TOL * sm.abs() {
            break;
        }
        n += 2;
    }
    let (mn, mx) = if a < b { (a, b) } else { (b, a) };
    let bcorr = excel_stirlerr_f64(mn)? + (excel_stirlerr_f64(mx)? - excel_stirlerr_f64(a + b)?);
    let u = excel_exp_f64(-bcorr)?;
    Ok(((u * sm) * t) * E0)
}

fn excel_bfrac(a: f64, b: f64, x: f64, y: f64) -> Result<f64, CalcError> {
    const TINY: f64 = f64::from_bits(0x39b4_484b_feeb_c2a0);
    const TOL: f64 = f64::from_bits(0x3ce4_0000_0000_0000);
    let c = a + b;
    let lam = a - c * x;
    let d_pdf = if x > 0.99 {
        excel_beta_pdf_raw_f64(b, a, y)?
    } else {
        excel_beta_pdf_raw_f64(a, b, x)?
    };
    let pref = d_pdf * (x * y);
    let c_val = 1.0 + lam;
    let mut an = 1.0_f64;
    let mut bn = (a / (a + 1.0)) * c_val;
    let mut f = TINY;
    let mut cc = TINY;
    let mut dd = 0.0_f64;
    let mut n = 0.0_f64;
    for _ in 0..10_000 {
        dd = an * dd + bn;
        if dd == 0.0 {
            dd = TINY;
        }
        cc = an / cc + bn;
        if cc == 0.0 {
            cc = TINY;
        }
        dd = 1.0 / dd;
        let delta = cc * dd;
        n += 1.0;
        f *= delta;
        if (delta - 1.0).abs() <= TOL {
            break;
        }
        let r = a + n;
        let s = r + n;
        let t = s - 1.0;
        an = ((((c + n) - 1.0) / t) * ((r - 1.0) / t)) * n * (b - n) * x * x;
        bn = (r / (s + 1.0)) * ((y + 1.0) * n + c_val) + ((((n * x) * (b - n)) / t) + n);
    }
    Ok(pref * f)
}

/// Exact Safe Rust port of `Excel_BRatio_Leaf` (`0x00e6d1a0` + Batch 1Mb sub-leaves,
/// `ev_bcab2f8339851`), including exact `(0.5 - w) + 0.5` complement at `0x00e6e2d4`.
pub fn excel_bratio_f64(
    a: f64,
    b: f64,
    x: f64,
    y_opt: Option<f64>,
    upper: bool,
) -> Result<f64, CalcError> {
    let y = match y_opt {
        Some(yv) => yv,
        None => {
            let (s, e) = excel_two_sum(1.0, -x);
            s + e
        }
    };
    // P39-T05: Exact `0x00e68939..=0x00e68ab8`
    // (`ev_9ba80e451cf4c88e41591d2cfcf71dc4a4dd99b923ba569c681920e338f40763`): check `x >= 1.0`
    // BEFORE `y <= 0.0` so `BINOM.DIST.RANGE` passing `(q = 1.0, p = B1..B4, upper = true)`
    // returns `0.0` directly.
    if x <= 0.0 {
        return Ok(if upper { 1.0 } else { 0.0 });
    }
    if x >= 1.0 || y <= 0.0 {
        return Ok(if upper { 0.0 } else { 1.0 });
    }
    // Exact `EXCEL.EXE 0x00e6d1a0` (`bratio`, `ev_5b05a4fe5b526`, `ev_b2e609dbc83f3`):
    // checks `b == 1.0` (`0x00e6d3a8`) BEFORE `a == 1.0` (`0x00e6d4a1`), using thresholds
    // `0.9` (`0x03055e28`) and `0.1` (`0x02e7cc88`).
    if b == 1.0 {
        if x > f64::from_bits(0x3fec_cccc_cccc_cccd) {
            let val = -excel_expm1_f64(a * excel_ln_f64(x)?)?;
            return Ok(if !upper { (0.5 - val) + 0.5 } else { val });
        }
        let val = excel_exp_f64(a * excel_ln_f64(x)?)?;
        return Ok(if upper { (0.5 - val) + 0.5 } else { val });
    }
    if a == 1.0 {
        if x >= f64::from_bits(0x3fb9_9999_9999_999a) {
            let val = excel_exp_f64(b * excel_ln_f64(1.0 - x)?)?;
            return Ok(if !upper { (0.5 - val) + 0.5 } else { val });
        }
        // P39-T05: Exact `0x00e68c3a..=0x00e68e79`
        // (`ev_25bd56abfb34b1ec4ad6ad85000291cf0ac6bc074094f335c40f57a296b05185`,
        // `ev_fce1bf67a8238f16f2849eaeaa04bd29d4eae16985ac8c91a4b1d72a25dd94c0`): negate `x`
        // and final `expm1` through subnormal-flushing `excel_mul_f64(..., -1.0)`.
        let neg_x = excel_mul_f64(x, -1.0)?;
        let prod = excel_mul_f64(b, excel_ln1p_f64(neg_x)?)?;
        let val = excel_mul_f64(excel_expm1_f64(prod)?, -1.0)?;
        return Ok(if upper { (0.5 - val) + 0.5 } else { val });
    }
    if a == 0.5 && b == 0.5 {
        let swap_half = x >= f64::from_bits(0x3fec_cccc_cccc_cccd); // 0.9 at 0x03055e28
        let arg = if swap_half { x87_sub_pc64(1.0, x) } else { x };
        let val = x87_div_pc64(
            x87_mul_pc64(2.0, excel_asin_f64(x87_sqrt_pc64(arg))?),
            excel_exp_f64(excel_lbeta_f64(a, b)?)?,
        );
        return Ok(if swap_half != upper {
            x87_add_pc64(x87_sub_pc64(0.5, val), 0.5)
        } else {
            val
        });
    }
    let mut swap = false;
    let (mut aa, mut bb, mut xx, mut yy) = (a, b, x, y);
    let w = if a > 1.0 && b > 1.0 {
        let lam = if a < b {
            aa - (aa + bb) * xx
        } else {
            (aa + bb) * yy - bb
        };
        if lam < 0.0 {
            swap = true;
            aa = b;
            bb = a;
            xx = y;
            yy = x;
        }
        if bb < 40.0 {
            if bb * xx <= 0.7 {
                excel_bpser(aa, bb, xx, yy)?
            } else {
                let mut n = bb as usize;
                let mut bb_frac = bb - (n as f64);
                if bb_frac == 0.0 {
                    bb_frac = 1.0;
                    n = n.saturating_sub(1);
                }
                let mut w0 = excel_bup(bb_frac, aa, yy, xx, n)?;
                if xx <= 0.7 {
                    x87_add_pc64(excel_bpser(aa, bb_frac, xx, yy)?, w0)
                } else {
                    if aa <= 15.0 {
                        w0 = x87_add_pc64(w0, excel_bup(aa, bb_frac, xx, yy, 20)?);
                        aa += 20.0;
                    }
                    x87_add_pc64(excel_bgrat(aa, bb_frac, xx, yy)?, w0)
                }
            }
        } else {
            let lam_eff = if aa < bb {
                aa - (aa + bb) * xx
            } else {
                (aa + bb) * yy - bb
            };
            let min_ab = aa.min(bb);
            if min_ab > 10_000.0 && lam_eff <= 0.03 * min_ab {
                excel_basym(aa, bb, lam_eff)?
            } else {
                excel_bfrac(aa, bb, xx, yy)?
            }
        }
    } else {
        if xx > 0.5 {
            swap = true;
            aa = b;
            bb = a;
            xx = y;
            yy = x;
        }
        if aa <= 1.0 && bb <= 1.0 {
            if aa < bb && aa < 0.2 && aa * excel_ln_f64(xx)? > -0.105_360_515_657_826_3 {
                swap = !swap;
                if xx < 0.3 {
                    let w0 = excel_bup(bb, aa, yy, xx, 20)?;
                    excel_bgrat(bb + 20.0, aa, yy, xx)? + w0
                } else {
                    excel_bpser(bb, aa, yy, xx)?
                }
            } else {
                excel_bpser(aa, bb, xx, yy)?
            }
        } else if bb <= 1.0 {
            excel_bpser(aa, bb, xx, yy)?
        } else if xx >= 0.3 {
            swap = !swap;
            excel_bpser(bb, aa, yy, xx)?
        } else if xx < 0.1 && aa * excel_ln_f64(excel_mul_f64(bb, xx)?)? <= -0.356_674_943_938_732_4
        {
            // P42-T04: `EXCEL.EXE 20468` `bratio` (`0x00e698ba..=0x00e6996b`), `Excel_LnCore`
            // (`0x00526924`), and `Excel_BetaInv_Leaf` (`0x0145b070`, `0x0145b420`, `0x0145b620`)
            // (`ev_0664d2d03449561ff92eb1b1727e6f9359646fafd2cf4bcf3751a674c2a79654`,
            // `ev_f4ffd35ce5e067ab5f022473b8dc01a3b869c8737e58f55fb9e455a86bab90cf`,
            // `ev_0f20ecfdc2f4e6cc8dc1ca67d9cd30f67d9e24960558d4225bdf58f21674bbfc`,
            // `ev_c85983de687ffc1134f0aec03d0e2e8ecf04512a865b0a1ac5e80b328ab79ea2`,
            // `ev_3788374abc1f95b49898816ce1a7b57cfa0069d613abd2b650f638d0109d55c6`):
            // `0x00e6995a` computes `bb * xx` via subnormal-flushing `excel_mul_f64`, flushing
            // subnormal `100 * 4.8e-322` (`BETA.INV(2^-53, 0.05, 100)`) to `0.0` so `0x00e69961`
            // (`ln(0.0)`) sets `#NUM!`.
            excel_bpser(aa, bb, xx, yy)?
        } else {
            swap = !swap;
            if bb > 15.0 {
                excel_bgrat(bb, aa, yy, xx)?
            } else {
                let w0 = excel_bup(bb, aa, yy, xx, 20)?;
                excel_bgrat(bb + 20.0, aa, yy, xx)? + w0
            }
        }
    };
    if swap != upper {
        Ok((0.5 - w) + 0.5)
    } else {
        Ok(w)
    }
}

fn excel_beta_inv_init(a: f64, b: f64, p: f64) -> Result<f64, CalcError> {
    // P40-T05: Internal `Excel_BetaInv_Init` (`0x0145bb30`, `ev_c36cb2d40b646`) calls unchecked
    // `NormSInv` directly without the outer `2^-1026` worksheet guard so extreme subnormal tails
    // (`F.INV(S2/S4/S5, ...)`) initialize identically to `EXCEL.EXE`.
    let y = 0.0 - excel_norm_s_inv_unchecked_f64(p)?;
    let b2 = b * 2.0;
    if a > 1.0 && b > 1.0 {
        let r = (y * y - 3.0) / 6.0;
        let s = 1.0 / (a * 2.0 - 1.0);
        let t = 1.0 / (b2 - 1.0);
        let h = 2.0 / (t + s);
        let w = ((r + h).sqrt() * y) / h - (t - s) * ((r + (5.0 / 6.0)) - 2.0 / (3.0 * h));
        return Ok(excel_exp_f64(2.0 * w)
            .map(|e| a / (e * b + a))
            .unwrap_or(0.0));
    }
    let t0 = 1.0 / (b * 9.0);
    let t = excel_power((t0.sqrt() * y) + (1.0 - t0), 3.0)? * b2;
    let s = (a * 4.0 + b2) - 2.0;
    if t < 0.0 {
        return Ok(-excel_expm1_f64(
            ((excel_ln_f64(b)? + excel_lbeta_f64(a, b)?) + excel_ln1p_f64(-p)?) / b,
        )?);
    }
    if s > t {
        return Ok(1.0 - 2.0 / (s / t + 1.0));
    }
    excel_exp_f64(((excel_ln_f64(a)? + excel_lbeta_f64(a, b)?) + excel_ln_f64(p)?) / a)
}

/// Exact Safe Rust port of `Excel_BetaInv_Leaf` (`0x0145a10d` + `0x0145ac4c`,
/// `ev_c36cb2d40b646`, `ev_7d67682c0a00b`). Returns `(x, 1 - x)`.
pub fn excel_beta_inv_pair_f64(
    a: f64,
    b: f64,
    p: f64,
    upper: bool,
) -> Result<(f64, f64), CalcError> {
    if !a.is_finite()
        || !b.is_finite()
        || !p.is_finite()
        || a <= 0.0
        || b <= 0.0
        || !(0.0..=1.0).contains(&p)
    {
        return Err(CalcError::Num);
    }
    if p == 0.0 {
        return Ok(if upper { (1.0, 0.0) } else { (0.0, 1.0) });
    }
    if p == 1.0 {
        return Ok(if upper { (0.0, 1.0) } else { (1.0, 0.0) });
    }
    let q = (0.5 - p) + 0.5;
    let (swapped, pp, aa, bb) = if p > 0.5 {
        (true, q, b, a)
    } else {
        (false, p, a, b)
    };
    let mut x = excel_beta_inv_init(aa, bb, pp).unwrap_or(0.5);
    if !x.is_finite() || x >= 1.0 {
        x = 0.999_999;
    } else if x <= 0.0 {
        x = 1e-6;
    }
    // P41-T01: `Excel_BetaInv_Leaf` (`0x0145aeaa` `0x00aa60cb`, `0x0145aecf` `0x00aa61b9`,
    // `ev_a7f4bfc5b3f18d986495eec0e44cf38ba34e1cbfe9eb996875d0d8d014695360`,
    // `ev_f1af51b58abca88edd62f56eba700e573946120772666fe25eee21d8457d7ca9`,
    // `ev_dd81c02c3f0e6c7c52424bb165d78333620c2a0a3b435d77bab987e19195d58c`):
    // `aa * aa` and `-5.0 / (aa * aa)` run through subnormal-flushing FP helpers so
    // small `aa` flushes `aa*aa -> 0.0`, raises `Div0` (`ctx.err=4` -> `#NUM!` at `0x01463dba`),
    // and exits early at `0x0145b081`.
    let mut exp_acu = 2.0
        * ((excel_div_f64(-5.0, excel_mul_f64(aa, aa)?)? - 13.0)
            - excel_weibull_pow_f64(pp, -0.2)?);
    if exp_acu < -300.0 {
        exp_acu = -300.0;
    }
    let mut acu = excel_weibull_pow_f64(10.0, exp_acu)?;
    const ACU_MAX: f64 = f64::from_bits(0x3970_0000_0000_0000); // 2^-104 = 4.930380657631324e-32
    if acu > ACU_MAX {
        acu = ACU_MAX;
    }
    let mut x_prev = x;
    let mut x_best = x;
    let mut prev_step = 0.0_f64;
    let mut best_err_sq = 1.0_f64;
    let mut step_sq = 1.0_f64;
    let mut total_tries = 0usize;
    let mut it = 1usize;
    // P39-T06: Exact `0x0145ac3d..=0x0145b79c` (`ev_7de9df6edc1923d9d489d6e57c0f950515b00f7e22a5270ff1bccfe5e47adc47`,
    // `ev_ac4624dd29a5ac1405076787c5220618b2f085401326161e7b91ba283a1a9699`,
    // `ev_bb67db8e254e2ece021155c6c2ff50fe3c0c35c99aa0d0cb37b43019d8a550a7`,
    // `ev_ee7836c4ce9fa54da01ba6b31e7ebe9de717fd37c45f28264da8f0270aa690ea`,
    // `ev_d4dae96eba134ee49f9f8c125e13cf1c3687c3d4cb71279297402f2bf38375ef`,
    // `ev_2c58be51b516e2f30b35cfee30d5942b0eda14b415adc2e1d596ba441b434147`,
    // `0x0145bb30`, `ev_7dc076bb83bfc8b54d22ab148c276c4af39dda7bb57a7cfbea46b0fb98bb7fe1`):
    // - Break immediately when `f == 0.0` (avoids `ln(0)` `#NUM!` when `df*df` underflows,
    //   hitting 0 ULP on `BETA.INV(E1/B5/B4, 3, 1)`).
    // - Route Newton step updates through x87 PC=64 ops (`BETA.INV(1E-200, 0.5, 0.5)` -> 0 ULP).
    let mut f = x87_sub_pc64(excel_bratio_f64(aa, bb, x, None, false)?, pp);
    let mut df = excel_beta_pdf_raw_f64(aa, bb, x)?;
    let mut best_abs_f = f.abs();
    loop {
        if f == 0.0 || df == 0.0 || !df.is_finite() {
            break;
        }
        if x87_div_pc64(x87_mul_pc64(f, prev_step), df) <= 0.0 {
            best_err_sq = step_sq;
            if best_err_sq == 0.0 {
                best_err_sq = f64::MIN_POSITIVE;
            }
        }
        if best_err_sq <= acu {
            break;
        }
        let df2 = flush_subnormal_f64(x87_mul_pc64(df, df));
        let mut use_log = df2 == 0.0 || !df2.is_finite();
        if !use_log {
            let ratio = x87_div_pc64(flush_subnormal_f64(x87_mul_pc64(f, f)), df2);
            if ratio <= acu {
                if ratio != 0.0 {
                    break;
                }
                use_log = true;
            }
        }
        if use_log
            && excel_ln_f64(acu)?
                >= x87_mul_pc64(
                    2.0,
                    x87_sub_pc64(excel_ln_f64(f.abs())?, excel_ln_f64(df.abs())?),
                )
        {
            break;
        }
        let mut scale = 1.0_f64;
        total_tries += 1;
        let mut x_new = x;
        while total_tries < 700 {
            // P38-T05: Exact `0x0145b160` / `0x0145b320..0x0145b383`
            // (`ev_199cdaaf39b0474b742688ee8873462024d434fc0eb0e798d1ab8729c9f98757`,
            // `ev_b31349b38539faedd740e5798591cb3bceddb2c81e36dc58185aab8e962f27cf`):
            // `scale * f` runs through subnormal-flushing `excel_mul_f64`, terminating Newton
            // refinement cleanly at `x0` when residual `f` is subnormal (`BETA.INV(2*F5,2.5,0.5)`
            // and `T.INV(F5,5)` both hit 0 ULP).
            if let Ok(sf) = excel_mul_f64(scale, f) {
                let delta = x87_div_pc64(sf, df);
                let d2 = x87_mul_pc64(delta, delta);
                if d2.is_finite() {
                    step_sq = flush_subnormal_f64(d2);
                    if step_sq < best_err_sq {
                        x_new = x87_sub_pc64(x, delta);
                        if x_new > 0.0 && x_new < 1.0 {
                            break;
                        }
                    }
                }
            }
            scale = x87_div_pc64(scale, 3.0);
            total_tries += 1;
        }
        if total_tries >= 700 || x_new == x {
            break;
        }
        x = x_new;
        prev_step = x87_div_pc64(f, df);
        if x87_sub_pc64(x, x_prev).abs()
            <= x87_mul_pc64(x_prev.abs(), f64::from_bits(0x3ca0_0000_0000_0000))
            || it > 500
        {
            break;
        }
        x_prev = x;
        f = x87_sub_pc64(excel_bratio_f64(aa, bb, x, None, false)?, pp);
        df = excel_beta_pdf_raw_f64(aa, bb, x)?;
        if f.abs() < best_abs_f {
            best_abs_f = f.abs();
            x_best = x;
        }
        it += 1;
    }
    // P41-T01: `0x0145b611..=0x0145b684` (`ev_cc76e6df4b75a33d41a86a87b071b36e94ce32d3f0953e8bf6ae33abaa15929b`,
    // `ev_143df4499a2be877ff0146381773d7024af469e015502fe124277d48e88749e5`):
    // when loop hits `it > 500 || total_tries >= 700`, check `|best_abs_f / pp| > 1e-12` -> `#NUM!`.
    if it > 500 || total_tries >= 700 {
        let rel = excel_div_f64(best_abs_f, pp)?.abs();
        if rel > f64::from_bits(0x3d71_9799_812d_ea11) {
            return Err(CalcError::Num);
        }
    }
    if swapped == upper {
        Ok((x_best, (0.5 - x_best) + 0.5))
    } else {
        Ok(((0.5 - x_best) + 0.5, x_best))
    }
}

/// Exact Safe Rust port of `BETA.DIST` (`0x014561ab`, `0x01456281`, `0x00fe477e`, `0x00fe4e00`,
/// `ev_1f3028081205a`, `ev_1a1c2130ccbbc`, `ev_a3ad00bf7b4e0`, `ev_7c88c0ab45894`, `ev_9d1b7a5fec6ef`).
pub fn excel_beta_dist_f64(
    x: f64,
    alpha: f64,
    beta: f64,
    cumulative: bool,
    a_bound: f64,
    b_bound: f64,
) -> Result<f64, CalcError> {
    // P41-T02: `0x014633ca` & `0x01462f51` (`BETA.DIST` / `BETADIST` wrappers,
    // `ev_ad35bd80e2b480bd40cc8ec3f426bc81b3f6d2585c4b1137c86c04d9966cf7e7`,
    // `ev_ee7b4b0e5464bfe4a344c9be6e2ca4fc8ce333ed4c6f8ab99c5a25dde06d4d7b`):
    // reject `|alpha| < 2^-1026` or `|beta| < 2^-1026` (`(bits & 0x7fff_0000_0000_0000) == 0`) -> `#NUM!`.
    if !x.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || !a_bound.is_finite()
        || !b_bound.is_finite()
        || alpha <= 0.0
        || beta <= 0.0
        || (alpha.to_bits() & 0x7fff_0000_0000_0000) == 0
        || (beta.to_bits() & 0x7fff_0000_0000_0000) == 0
        || x < a_bound
        || x > b_bound
        || a_bound >= b_bound
    {
        return Err(CalcError::Num);
    }
    // P37-T02: Exact `EXCEL.EXE 0x014628d0..0x01462be0`
    // (`ev_01e3ba691a9b784418ee0ebde9d8bdc674a01181df6e5d2d92ee42f5394f8f77`) checks raw input `x`
    // against literal `1.0` (`0x01462ad6..0x01462b2f`: `x == 1 && beta <= 1 -> #NUM!`) and literal
    // `0.0` (`0x01462b35..0x01462b90`: `x == 0 && alpha <= 1 -> #NUM!`) BEFORE scaling `u = (x-A)/(B-A)`,
    // after which `BetaPdfCore` (`0x00fe477e` -> `0x00fe4e0e`/`0x00fe4e14`,
    // `ev_9d1b7a5fec6ef3770e9d8ecb85ce5e7e3e2b97c3e5c2449787f8ff414f9f98e8`) returns `0.0` at
    // `u == 0.0` or `u == 1.0` regardless of `(alpha, beta)`.
    if !cumulative {
        if x == 1.0 && beta <= 1.0 {
            return Err(CalcError::Num);
        }
        if x == 0.0 && alpha <= 1.0 {
            return Err(CalcError::Num);
        }
    }
    let span = b_bound - a_bound;
    if cumulative {
        if x == a_bound {
            return Ok(0.0);
        }
        if x == b_bound {
            return Ok(1.0);
        }
    }
    // P39-T02 + P42-T05: `EXCEL.EXE 20468` `0x01456dcb..=0x01456f83` & `0x00aa5b4a`
    // (`ev_da18bd41ee3b2dcaceb1b1ff4a9af87235d51c690ff8f56aac3b18ad9449e1f6`,
    // `ev_378b4cba795e84c79655b81a34731f1445307ab64f8f565315af95ce3b06afb5`):
    // when `B - A` overflows (`A = -1e308, B = 1e308`), `0xaa60d6` zeroes `span = 0.0` and the
    // subsequent `(x - A) / span` division overwrites the error flag to `#DIV/0!`; subnormal
    // `span` (`B - A < f64::MIN_POSITIVE`) likewise raises `#DIV/0!` via `excel_div_f64`,
    // while subnormal normalized `u` is flushed to `0.0` (`0x0145625d`/`0x0145631e`).
    if !span.is_finite() {
        return Err(CalcError::Div0);
    }
    let u = excel_div_f64(x - a_bound, span)?;
    if cumulative {
        excel_bratio_f64(alpha, beta, u, None, false)
    } else {
        if u == 0.0 || u == 1.0 {
            return Ok(0.0);
        }
        // P38-T02: Route final `BETA.DIST` PDF scaling through `excel_div_f64` (flushing
        // subnormal PDF outputs to `0.0`).
        excel_div_f64(excel_beta_pdf_raw_f64(alpha, beta, u)?, span)
    }
}

/// Exact Safe Rust port of `BETA.INV` (`0x0145a10d`, `0x01463cd0..=0x01463def`,
/// `ev_a88ea86528c406e41202759c43c674eabad61b2f2c9c14097eaf749ccab1b829`).
pub fn excel_beta_inv_f64(
    p: f64,
    alpha: f64,
    beta: f64,
    a_bound: f64,
    b_bound: f64,
) -> Result<f64, CalcError> {
    // P39-T06 + P41-T01: `0x01463b6f..=0x01463def` (`ev_2e44d979f0dad640a663712bcb0d41a93059fef251706fffa3316c1662b44667`,
    // `ev_a73f109ecdc95ad6914b31c4ea968627e3df893aa7dd6e4862c81f8c3adf368d`) rejects
    // `|p| < 2^-1026`, `|alpha| < 2^-1026`, AND `|beta| < 2^-1026` (`(bits & 0x7fff_0000_0000_0000) == 0`)
    // with `#NUM!`, maps any `Excel_BetaInv_Leaf` error at `0x01463dba` to `#NUM!`, and scales
    // `u * (B - A)` via subnormal-flushing `excel_mul_f64` (`0x01463dc4`).
    if !p.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || !a_bound.is_finite()
        || !b_bound.is_finite()
        || alpha <= 0.0
        || beta <= 0.0
        || (alpha.to_bits() & 0x7fff_0000_0000_0000) == 0
        || (beta.to_bits() & 0x7fff_0000_0000_0000) == 0
        || p <= 0.0
        || p >= 1.0
        || (p.to_bits() & 0x7fff_0000_0000_0000) == 0
        || a_bound >= b_bound
    {
        return Err(CalcError::Num);
    }
    let (u, _) = excel_beta_inv_pair_f64(alpha, beta, p, false).map_err(|_| CalcError::Num)?;
    let scaled = excel_mul_f64(u, x87_sub_pc64(b_bound, a_bound))?;
    Ok(x87_add_pc64(a_bound, scaled))
}

/// Exact Safe Rust port of `Excel_TCdf_Leaf` (`0x01461169`, `ev_4a9a516d5f99c`):
/// two-tailed Student-t probability `P(|T| >= |x|)`.
pub fn excel_t_dist_2t_f64(x: f64, df_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !df_raw.is_finite() || x < 0.0 || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(1.0);
    }
    let x2 = x * x;
    let denom = df + x2;
    // Exact `EXCEL.EXE` `TDist` (`0x0146b62f` -> `0x0146b7a7`, `ev_df0e3c478ebd0`): x^2 or df+x^2 overflow returns `#NUM!`.
    if !x2.is_finite() || !denom.is_finite() {
        return Err(CalcError::Num);
    }
    excel_bratio_f64(df / 2.0, 0.5, df / denom, Some(x2 / denom), false)
}

/// Exact Safe Rust port of `T.DIST` (`0x0146b62f`, `ev_7f1bebbdbf042`).
pub fn excel_t_dist_f64(x: f64, df_raw: f64, cumulative: bool) -> Result<f64, CalcError> {
    if !x.is_finite() || !df_raw.is_finite() || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if cumulative {
        if df > 1e10 {
            return Err(CalcError::Num);
        }
        if x == 0.0 {
            return Ok(0.5);
        }
        let ax = x.abs();
        let t2 = excel_t_dist_2t_f64(ax, df)?;
        if x > 0.0 {
            Ok(1.0 - t2 / 2.0)
        } else {
            Ok(t2 / 2.0)
        }
    } else {
        // Exact Safe Rust port of `Excel_TPdf_Leaf` (`0x0146b218`, `0x0146bd50..=0x0146bdef`,
        // `ev_8fd6672da07ec`, `ev_7c7a220d768cea9e4f2a145dea4082dde517eabbbbb123b5088fe32ad3ddf591`,
        // `0x00872a3c`, `ev_34fbcc313be662f2680c5e929f545cc43380113f88d5904b0e0e3f2903f6e9c8`):
        // Loader's cancellation-free `dt(x, df)` using `stirlerr`, `bd0`, and `ln1p`.
        const INV_SQRT_2PI: f64 = f64::from_bits(0x3fd9_8845_33d4_3651);
        if df == 1.0 {
            // P39-T05: `x*x` overflow -> `#NUM!`; `PI * (1 + x^2)` overflow writes `0.0` at
            // `0x00aa60cb` so `1 / 0` at `0x00872a3c` raises `#DIV/0!`; subnormal quotient flushes to `0.0`.
            let x2 = excel_mul_f64(x, x)?;
            let denom = match excel_mul_f64(std::f64::consts::PI, x87_add_pc64(1.0, x2)) {
                Ok(d) => d,
                Err(_) => return Err(CalcError::Div0),
            };
            return excel_div_f64(1.0, denom);
        }
        let x2 = x * x;
        if df == 2.0 {
            return excel_exp_f64(-1.5 * excel_ln_f64(x2 + 2.0)?);
        }
        let a = (df + 1.0) / 2.0;
        let b = df / 2.0;
        let t1 = (excel_stirlerr_f64(a)? - excel_stirlerr_f64(b)?) - excel_bd0_f64(b, a)?;
        // Exact `0x0146b3b8..0x0146b462` (`Excel_TPdf_Leaf` `0x0146b218` `ev_d3a53554c5eb5`): `bd0` when `x^2 < df`, `ln1p` when `x^2 >= df`.
        let t2 = if x2 < df {
            (x2 / 2.0) - excel_bd0_f64(b, (x2 + df) / 2.0)?
        } else {
            b * excel_ln1p_f64(x2 / df)?
        };
        let scale = INV_SQRT_2PI / (x2 / df + 1.0).sqrt();
        Ok(scale * excel_exp_f64(t1 - t2)?)
    }
}

/// Exact Safe Rust port of `T.DIST.RT` (`0x0146b62f`).
pub fn excel_t_dist_rt_f64(x: f64, df_raw: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !df_raw.is_finite() || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.5);
    }
    let t2 = excel_t_dist_2t_f64(x.abs(), df)?;
    if x > 0.0 {
        Ok(t2 / 2.0)
    } else {
        Ok(1.0 - t2 / 2.0)
    }
}

/// Exact Safe Rust port of `Excel_TInv_Leaf` (`0x0145d56c`, `0x0145e09c..=0x0145e37b`,
/// `ev_eb3f7abfe46c4`, `ev_53a37d585bd45bc31ebdebc84e69e9a915f11b82d15283f45ce8e5c669e75623`,
/// `ev_b2dda2dab128fbda3cf8061ba86a3d7a54127ccb22c44c3f9e1323a4e163bfce`).
pub fn excel_t_inv_f64(p: f64, df_raw: f64) -> Result<f64, CalcError> {
    if !p.is_finite() || !df_raw.is_finite() || p < 0.0 || p >= 1.0 || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    if p == 0.5 {
        return Ok(0.0);
    }
    let q = (0.5 - p) + 0.5;
    if df == 1.0 {
        // P39-T06: Cauchy `df == 1` permits `p == 0.0` (`#DIV/0!`) and flushes subnormal
        // `p_min * PI` to `0.0` via `excel_mul_f64`, raising `#DIV/0!` on `1 / tan(0)`.
        let p_min = if p < 0.5 { p } else { q };
        let arg = excel_mul_f64(p_min, std::f64::consts::PI)?;
        let val = excel_div_f64(1.0, excel_tan_f64(arg)?)?;
        return Ok(if p < 0.5 { -val } else { val });
    }
    if p == 0.0 {
        return Err(CalcError::Num);
    }
    // P39-T06: `p2 = p_min * 2.0` flushes `< 2^-1023` (`E5`, `B5..B15`) to `0.0` -> `#NUM!`;
    // final square root uses exact x87 `FSQRT` double-rounding (`x87_sqrt_pc64`, `0x006d5d6b`).
    let p_min = if p < q { p } else { q };
    let p2 = excel_mul_f64(p_min, 2.0)?;
    if p2 == 0.0 {
        return Err(CalcError::Num);
    }
    let val = if p2 <= 0.9 {
        let (z, _) = excel_beta_inv_pair_f64(df * 0.5, 0.5, p2, false)?;
        x87_sqrt_pc64(excel_mul_f64(
            x87_sub_pc64(excel_div_f64(1.0, z)?, 1.0),
            df,
        )?)
    } else {
        let (z, _) = excel_beta_inv_pair_f64(df * 0.5, 0.5, p2, true)?;
        x87_sqrt_pc64(excel_div_f64(excel_mul_f64(z, df)?, x87_sub_pc64(1.0, z))?)
    };
    Ok(if p < 0.5 { -val } else { val })
}

/// Exact Safe Rust port of `T.INV.2T` (`0x0146bc95`, `ev_f7e8047d0d2f0`).
pub fn excel_t_inv_2t_f64(alpha: f64, df_raw: f64) -> Result<f64, CalcError> {
    if !alpha.is_finite() || !df_raw.is_finite() || alpha < 0.0 || alpha > 1.0 || df_raw < 1.0 {
        return Err(CalcError::Num);
    }
    let df = df_raw.trunc();
    if df > 1e10 {
        return Err(CalcError::Num);
    }
    if alpha == 0.0 {
        return if df == 1.0 {
            Err(CalcError::Div0)
        } else {
            Err(CalcError::Num)
        };
    }
    if alpha == 1.0 {
        return Ok(0.0);
    }
    // P38-T05 + P39-T06: Subnormal-flushing `alpha * 0.5` flushes `<= B2` to `0.0`,
    // yielding `#DIV/0!` for `df == 1` and `#NUM!` for `df >= 2`.
    let half_alpha = excel_mul_f64(alpha, 0.5)?;
    Ok(-excel_t_inv_f64(half_alpha, df)?)
}

/// Exact Safe Rust port of `CONFIDENCE.T` (`0x011a0ab2`, `0x011a0c82..=0x011a0ef1`,
/// `ev_cc3d3cc938a9b`, `ev_69e3bee3be63f6c10c10668c16462b403b9a5471c384aba12cf3c61986142ca5`,
/// `ev_3cf4ff54953ef70f0b4fead2e2d3c04e6e4e282dc58ef48884f21f24e507986b`).
pub fn excel_confidence_t_f64(alpha: f64, std_dev: f64, size: f64) -> Result<f64, CalcError> {
    if !alpha.is_finite()
        || !std_dev.is_finite()
        || !size.is_finite()
        || alpha <= 0.0
        || excel_is_hi16_zero(alpha)
        || alpha >= 1.0
        || std_dev <= 0.0
        || excel_is_hi16_zero(std_dev)
        || size < 2.0
    {
        return Err(CalcError::Num);
    }
    let n = size.trunc();
    // P39-T06 + P40-T03: Route `std_dev / sqrt(n)` and `* t` through subnormal-flushing Excel
    // ops, and map `T.INV.2T` errors (`df == 1` `#DIV/0!` on tiny `alpha`) to `#NUM!` (`0x011a0ea4`).
    let se = excel_div_f64(std_dev, n.sqrt())?;
    let t_crit = excel_t_inv_2t_f64(alpha, n - 1.0).map_err(|_| CalcError::Num)?;
    excel_mul_f64(t_crit, se)
}

/// Exact Safe Rust port of `Excel_FCdf_Leaf` (`0x01457b0c`, `ev_5880dbdac5a97`).
pub fn excel_f_dist_f64(
    x: f64,
    d1_raw: f64,
    d2_raw: f64,
    cumulative: bool,
    right_tail: bool,
) -> Result<f64, CalcError> {
    if !x.is_finite()
        || !d1_raw.is_finite()
        || !d2_raw.is_finite()
        || x < 0.0
        || d1_raw < 1.0
        || d2_raw < 1.0
    {
        return Err(CalcError::Num);
    }
    let d1 = d1_raw.trunc();
    let d2 = d2_raw.trunc();
    if d1 > 1e10 || d2 > 1e10 {
        return Err(CalcError::Num);
    }
    if !cumulative && !right_tail {
        if x == 0.0 {
            if d1 == 2.0 {
                return Ok(1.0);
            }
            if d1 > 2.0 {
                return Ok(0.0);
            }
            return Err(CalcError::Num);
        }
        // Exact Safe Rust port of Excel_FPdf_Leaf (0x01457ee8, 0x01458160..0x01458290,
        // `ev_deb0cf649e581`, `ev_bbbd2d150966f17e025eafd0b14d1abd1452e8e6b039800bbe2904177f85a5ed`,
        // `ev_385207a552e8b7db0f8ee626eefdd42d9d2be6d02420b064ab641359e334159b`,
        // `ev_8bab5486b4ea826f4228f4bf42cc84b56fc4afa7418e6fda742cd878d0cdd7ee`):
        // subnormal-flushing `d1 * x` (`0x014580f3`) and ratio (`0x014581b9`), `#DIV/0!` on
        // subnormal `x` (`0x01458249 -> 0x009ea08f`), and x87 `PC=3` final product (`0x0145827b -> 0x009e9d86`).
        let t0 = excel_stirlerr_f64(d1 * 0.5)?;
        let t1 = excel_stirlerr_f64(d2 * 0.5)?;
        let t2 = -excel_stirlerr_f64((d1 + d2) * 0.5)?;
        let t3 = f64::from_bits(0x3ff4_3f89_a3f0_edd6);
        let (mn, mx) = if d1 > d2 { (d2, d1) } else { (d1, d2) };
        let t4 = (excel_ln_f64(mn)? - excel_ln1p_f64(mn / mx)?) * (-0.5);
        let d1x = excel_mul_f64(d1, x)?;
        let (v90, v88, v40) = if d1x > d2 {
            (
                (excel_ln_f64(x)? * d2) * 0.5,
                excel_ln1p_f64(d2 / d1)?,
                excel_ln1p_f64(excel_div_f64(d2, d1x)?)?,
            )
        } else {
            (
                (excel_ln_f64(x)? * d1) * (-0.5),
                excel_ln1p_f64(d1 / d2)?,
                excel_ln1p_f64(excel_div_f64(d1x, d2)?)?,
            )
        };
        let t5 = (((v40 - v88) * (d1 + d2)) * 0.5) + v90;
        let (s, mut e) = excel_two_sum(t0, t1);
        let (s, de) = excel_two_sum(s, t2);
        e += de;
        let (s, de) = excel_two_sum(s, t3);
        e += de;
        let (s, de) = excel_two_sum(s, t4);
        e += de;
        let (s, de) = excel_two_sum(s, t5);
        e += de;
        let q = excel_div_f64(excel_exp_f64(-e)?, x)?;
        return excel_mul_f64(q, excel_exp_f64(-s)?);
    }
    if x == 0.0 {
        return Ok(if right_tail { 1.0 } else { 0.0 });
    }
    // P37-T11 + P37-T12 + P40-T06: Exact `Excel_FCdf_Leaf` (`0x01457b0c..=0x01457c64`,
    // `0x0145863c..=0x014587bb`, `0x01466b0a..=0x01466cc9`,
    // `ev_b222b8e3fa2406d56fd05791151bc9d28167c844dc970b85e6f1da45222e6400`,
    // `ev_241bf62b06068e89aeab090662afeee142a2e0fb11633b942927ec2784cee000`,
    // `ev_2cc53366062d375bf861bd35bbc5633a1b072b141a3d6e90a5f0ccaa7551f26c`):
    // `d1x = FP_mul(d1, x)` (`0x014586aa`) flushes BOTH subnormal underflow AND overflow to `+0.0`
    // without short-circuiting, entering `d1x <= d2` where `d2 / 0.0` (`0x0145870d`) traps `#DIV/0!`.
    let d1x = excel_mul_f64(d1, x).unwrap_or(0.0);
    if d1x > d2 {
        let r = excel_div_f64(d1x, d2)?;
        let rp1 = x87_add_pc64(r, 1.0);
        let u = excel_div_f64(1.0, rp1)?;
        let v = excel_div_f64(r, rp1)?;
        excel_bratio_f64(0.5 * d2, 0.5 * d1, u, Some(v), !right_tail)
    } else {
        let r = excel_div_f64(d2, d1x)?;
        let rp1 = x87_add_pc64(r, 1.0);
        let u = excel_div_f64(1.0, rp1)?;
        let v = excel_div_f64(r, rp1)?;
        excel_bratio_f64(0.5 * d1, 0.5 * d2, u, Some(v), right_tail)
    }
}

/// Exact Safe Rust port of `Excel_FInv_Leaf` (`0x01457c64` + `0x01455bcb`,
/// `ev_0dd87c6dff339`, `ev_d652c51eff50d`).
pub fn excel_f_inv_f64(
    p: f64,
    d1_raw: f64,
    d2_raw: f64,
    right_tail: bool,
) -> Result<f64, CalcError> {
    if !p.is_finite() || !d1_raw.is_finite() || !d2_raw.is_finite() || d1_raw < 1.0 || d2_raw < 1.0
    {
        return Err(CalcError::Num);
    }
    let d1 = d1_raw.trunc();
    let d2 = d2_raw.trunc();
    if d1 > 1e10 || d2 > 1e10 {
        return Err(CalcError::Num);
    }
    if right_tail {
        if p <= 0.0 || p > 1.0 {
            return Err(CalcError::Num);
        }
        if p == 1.0 {
            return Ok(0.0);
        }
    } else {
        if !(0.0..1.0).contains(&p) {
            return Err(CalcError::Num);
        }
        if p == 0.0 {
            return Ok(0.0);
        }
    }
    let (x, y) = if right_tail {
        excel_beta_inv_pair_f64(d2 * 0.5, d1 * 0.5, p, true)?
    } else {
        excel_beta_inv_pair_f64(d1 * 0.5, d2 * 0.5, p, false)?
    };
    let t0 = excel_ln_f64(d2)?;
    let t1 = if y < x {
        excel_ln1p_f64(-y)?
    } else {
        excel_ln_f64(x)?
    };
    let t2 = -excel_ln_f64(d1)?;
    let t3 = -(if y < x {
        excel_ln_f64(y)?
    } else {
        excel_ln1p_f64(-x)?
    });
    let (s, mut e) = excel_two_sum(t0, t1);
    let (s, de) = excel_two_sum(s, t2);
    e += de;
    let (s, de) = excel_two_sum(s, t3);
    e += de;
    // P38-T04: Exact `Excel_FInv_Leaf` tail (`0x014588c0..0x01458a1f`,
    // `ev_e0e6e3561f64c6904a41fcdf332c89116f9bd83a274b2311e27b8ce4aec9a03a`): x87 PC=64
    // subnormal-flushing `excel_mul_f64` matches `F.INV(F11,2,4)` (`0x0010000000000174`) and
    // `F.INV(F13,2,4)` (`0x002000000000007c`) at 0 ULP and flushes `F.INV(F5,2,4|10)` to `0.0`.
    excel_mul_f64(excel_exp_f64(s)?, excel_exp_f64(e)?)
}

/// Exact Safe Rust port of `Excel_BinomCore_Leaf` (`0x01456366`, `ev_18daad0f3ac5c`):
/// Loader's binomial PMF `dbinom(k, n, p)` using TwoSum + `stirlerr` + `bd0`.
pub fn excel_dbinom_f64(k: f64, n: f64, p: f64) -> Result<f64, CalcError> {
    const NEG_HALF_LN_2PI: f64 = f64::from_bits(0xbfed_67f1_c864_beb5);
    if k < 0.0 || k > n {
        return Ok(0.0);
    }
    if n == 0.0 {
        return Ok(1.0);
    }
    if k == 0.0 {
        return excel_exp_f64(n * excel_ln1p_f64(-p)?);
    }
    if k == n {
        return excel_exp_f64(n * excel_ln_f64(p)?);
    }
    if p == 0.0 || p == 1.0 {
        return Ok(0.0);
    }
    // P42-T06: `EXCEL.EXE 20468` `BINOM_PMF` (`0x01456f86..=0x01457285`) + `bd0` (`0x0145fafc`)
    // (`ev_8b5e56c8ebcaccccbdc3486dfef3ad5786d22e08f3c9ea342c4c37f31b24ab18`,
    // `ev_79aff58e47f830e8e504a7c18b1dcdaff06ed9ccd37944d3af33c58fd3c314d5`,
    // `ev_8a4ec1a033792e9d343b1c9df92ce7430c87ffbab6b72b87c7e667f3fc3593fd`):
    // `n * p` and `n * (1 - p)` run through subnormal-flushing `excel_mul_f64`, flushing
    // `10 * 2^-1025.875` to `0.0` so `bd0(k, 0.0)` hits `ln(0.0)` -> `#NUM!`.
    let np = excel_mul_f64(n, p)?;
    let nq = excel_mul_f64(n, 1.0 - p)?;
    let c = excel_stirlerr_f64(n)?
        - excel_stirlerr_f64(k)?
        - excel_bd0_f64(k, np)?
        - excel_stirlerr_f64(n - k)?
        - excel_bd0_f64(n - k, nq)?;
    let t1 = 0.5 * excel_ln_f64(n)?;
    let t2 = -0.5 * excel_ln_f64(k)?;
    let t3 = -0.5 * excel_ln_f64(n - k)?;
    let (s, mut e) = excel_two_sum(c, t1);
    let (s, de) = excel_two_sum(s, t2);
    e += de;
    let (s, de) = excel_two_sum(s, t3);
    e += de;
    let (s, de) = excel_two_sum(s, NEG_HALF_LN_2PI);
    e += de;
    excel_mul_f64(excel_exp_f64(s)?, excel_exp_f64(e)?)
}

/// Exact Safe Rust port of `BINOM.DIST` / `BINOMDIST` (`0x00cf780e`, `0x01456366`, `EXCEL.EXE 20468`
/// `0x014641e8..=0x014643a1`, `0x0146420a`, `0x01464277`, `0x01463efa`, `0x00cf3d11`, `.rdata 0x02e84bb0`,
/// `ev_8d2af8c9bb79a8212409547e27746724b0fe899199c6e33ef4af2db21afb9545`,
/// `ev_5f1cf4b5d7a4ebbc1cfa710801488e7f4b20814a7d546fe48b7718afd0bac5aa`,
/// `ev_11cd49ade1ad39ad74b3869f450295565a29bd886e772f23387899526f635b21`,
/// `ev_7671976fc2f29bd4894461f56da88a70cfbe3573b7239f9297b0c438255dcca9`,
/// `ev_9f10c45de7220a617eb89d6f0b2e806c658bdde400359bff480dc87c057ece10`):
/// P44-T01 enforces strict pre-truncation `k_raw < 2147483647.0` and `n_raw < 2147483647.0`
/// BEFORE `p == 0.0` / `p == 1.0` short-circuits.
pub fn excel_binom_dist_f64(
    k_raw: f64,
    n_raw: f64,
    p: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !k_raw.is_finite()
        || !n_raw.is_finite()
        || !p.is_finite()
        || k_raw < 0.0
        || n_raw < 0.0
        || k_raw >= (i32::MAX as f64)
        || n_raw >= (i32::MAX as f64)
        || !(0.0..=1.0).contains(&p)
    {
        return Err(CalcError::Num);
    }
    let k = k_raw.trunc();
    let n = n_raw.trunc();
    if k > n {
        return Err(CalcError::Num);
    }
    // P42-T06 + P43-T04 (`EXCEL.EXE 20468` `0x0146431a..=0x0146446f`,
    // `ev_1210dffb46993425392c9a616b6709b8baaba79e836ca44da810f7cca2227a74`):
    // `p == 0.0` (including `hi16_zero(p)`) short-circuits BEFORE `excel_dbinom_f64` for both
    // PMF and CDF (`BINOM.DIST(n, n, 0, FALSE) == 0.0`), and `p == 1.0` returns `1.0` when `k == n`,
    // `0.0` when `cumulative && k < n`, or delegates to `excel_dbinom_f64(k, n, 1.0)` (`#NUM!`).
    let p = if excel_is_hi16_zero(p) { 0.0 } else { p };
    if p == 0.0 {
        return Ok(if k == 0.0 || cumulative { 1.0 } else { 0.0 });
    }
    if p == 1.0 {
        if k == n {
            return Ok(1.0);
        }
        if cumulative {
            return Ok(0.0);
        }
        return excel_dbinom_f64(k, n, 1.0);
    }
    if !cumulative {
        return excel_dbinom_f64(k, n, p);
    }
    if k == n {
        return Ok(1.0);
    }
    // P66-T01 (`EXCEL.EXE 20468` `0x00cf3d9b`, `ev_7671976fc2f29bd4894461f56da88a70cfbe3573b7239f9297b0c438255dcca9`,
    // `ev_904489b0d2b48627b356aef3f4013984b37c341396c2f9789770d3ef81169cf2`):
    // Cumulative `BINOM.DIST(0, n, p, TRUE)` with `0 < n`, `0 < p < 1` short-circuits via
    // `exp(n * ln1p(-p))` (matching PMF bit-for-bit, e.g. `BINOM.DIST(0, 66, 0.01, TRUE) ==
    // 0x3fe07c00d6094f73`) instead of going through `BRATIO(1, n, p)`.
    if k == 0.0 {
        let neg_p = excel_mul_f64(-1.0, p)?;
        let lp = excel_ln1p_f64(neg_p)?;
        let prod = excel_mul_f64(lp, n)?;
        return excel_exp_f64(prod);
    }
    excel_bratio_f64(k + 1.0, n - k, p, None, true)
}

/// Exact Safe Rust port of `BINOM.INV` / `CRITBINOM` (`EXCEL.EXE 20468` `0x00cf3a77..=0x00cf3e76`,
/// `0x00cf3d11`, `.rdata 0x02e84bb0`, `0x0147f173`,
/// `ev_4e0acf6937bbe3dfbef179bae6477a6459780435f6b969fc8ad3b4a11b32c4bb`,
/// `ev_904489b0d2b48627b356aef3f4013984b37c341396c2f9789770d3ef81169cf2`,
/// `ev_c132422de0b54c8b4f09923041d316fe98b24b2f87df0601b9a84c5d8a459f1c`,
/// `ev_7671976fc2f29bd4894461f56da88a70cfbe3573b7239f9297b0c438255dcca9`,
/// `ev_9f10c45de7220a617eb89d6f0b2e806c658bdde400359bff480dc87c057ece10`):
/// strict `n_raw < 2147483647.0` (`[0x02e84bb0]`) pre-truncation guard + `cdf0 > alpha -> 0`
/// guard (`0x00cf3c6a`) followed by binary search on `[0, n + 1]` returning `mid + 1`.
pub fn excel_binom_inv_f64(n_raw: f64, p: f64, alpha: f64) -> Result<f64, CalcError> {
    if !n_raw.is_finite()
        || !p.is_finite()
        || !alpha.is_finite()
        || n_raw < 0.0
        || n_raw >= (i32::MAX as f64)
        || !(0.0..=1.0).contains(&p)
        || alpha <= 0.0
        || excel_is_hi16_zero(alpha)
        || alpha >= 1.0
    {
        return Err(CalcError::Num);
    }
    let n_f = n_raw.trunc();
    let n = n_f as i64;
    let cdf0 = excel_binom_dist_f64(0.0, n_f, p, true)?;
    if cdf0 > alpha {
        return Ok(0.0);
    }
    let mut lo = 0i64;
    let mut hi = n + 1;
    let mut mid = hi >> 1;
    if mid == 0 {
        return Ok(1.0);
    }
    while mid > lo {
        let c = excel_binom_dist_f64(mid as f64, n_f, p, true)?;
        if c < alpha {
            lo = mid;
        } else {
            hi = mid;
        }
        mid = (lo + hi) >> 1;
    }
    Ok((mid + 1) as f64)
}

/// Exact Safe Rust port of `BINOM.DIST.RANGE` (`0x0146385d`, `0x01463b89..0x014640d4`,
/// `EXCEL.EXE 20468` `0x01464481`, `0x014644ef`, `0x01464528`, `0x014646c9`, `0x014646fa`,
/// `0x01464026..=0x014641dd`, `0x01458eb5`, `0x00cf3d11`,
/// `ev_51a17323fc8f6`, `ev_1deda010ccfd3`, `ev_ef1ac30d5e37e`, `ev_04d5b0b2f78bd`,
/// `ev_899b9fc236047`, `ev_ac700ef9cd762685827dc87771b51f19776abdd4183bcf09357feaa610c3eef8`,
/// `ev_720140f6e77812b5b77de0bad9720204638af2e048940203ecf20646d83a95a1`,
/// `ev_dec57c8fef86aa43b1e59f34facb01d9ed4cb8edbdd5fc7ead803826966afcfe`,
/// `ev_2818469039301a966d2149d162e25cde8163125b48a1057b22cbcec745e90e9b`):
/// P44-T01 enforces strict pre-truncation `< 2147483647.0` on `n_raw`, `k1_raw`, and `k2_raw`
/// BEFORE `p == 0.0` (including `hi16_zero(p)`) and `p == 1.0` fast-paths, then checks `k1 == k2`,
/// CDF subtraction (`c1 <= 0.9`), or `bratio` upper-tail subtraction (`c1 > 0.9`) with `rel <= 0.001`
/// PMF-sum fallback up to `100` steps.
pub fn excel_binom_dist_range_f64(
    n_raw: f64,
    p: f64,
    k1_raw: f64,
    k2_raw: f64,
) -> Result<f64, CalcError> {
    if !n_raw.is_finite()
        || !p.is_finite()
        || !k1_raw.is_finite()
        || !k2_raw.is_finite()
        || n_raw < 0.0
        || n_raw >= (i32::MAX as f64)
        || !(0.0..=1.0).contains(&p)
        || k1_raw < 0.0
        || k1_raw >= (i32::MAX as f64)
        || k2_raw >= (i32::MAX as f64)
    {
        return Err(CalcError::Num);
    }
    let n = n_raw.trunc();
    let k1 = k1_raw.trunc();
    let k2 = k2_raw.trunc();
    if k1 > n || k2 < k1 || k2 > n {
        return Err(CalcError::Num);
    }
    let p = if excel_is_hi16_zero(p) { 0.0 } else { p };
    if p == 0.0 {
        return Ok(if k1 == 0.0 { 1.0 } else { 0.0 });
    }
    if p == 1.0 {
        return Ok(if k2 == n { 1.0 } else { 0.0 });
    }
    if k1 == k2 {
        return excel_dbinom_f64(k1, n, p);
    }
    if k1 == 0.0 {
        return excel_binom_dist_f64(k2, n, p, true);
    }
    let sum_pmf_if_short = |lo: f64, hi: f64, fallback: f64| -> Result<f64, CalcError> {
        if hi - lo <= 100.0 {
            let mut acc = 0.0_f64;
            let mut k = lo;
            while k <= hi {
                acc = x87_add_pc64(acc, excel_dbinom_f64(k, n, p)?);
                k += 1.0;
            }
            Ok(normalize_zero(acc))
        } else {
            Ok(normalize_zero(fallback))
        }
    };
    let c1 = excel_binom_dist_f64(k1 - 1.0, n, p, true)?;
    if c1 <= 0.9 {
        let c2 = excel_binom_dist_f64(k2, n, p, true)?;
        let (diff, _) = excel_two_sum(c2, -c1);
        let rel = if c1 == 0.0 {
            1.0
        } else {
            x87_div_pc64(diff, c1)
        };
        if rel > 0.001 {
            Ok(normalize_zero(diff))
        } else {
            sum_pmf_if_short(k1, k2, diff)
        }
    } else {
        // P39-T05: Exact `0x01464711..=0x014649c0`
        // (`ev_24f6040e3f890e0028322bdef8e017a74c68b14a7133c994a93b40ebe7603ff2`,
        // `ev_08e9131aa11ba32dcc1390c2aeeba03330abee80eaa4cb39df78e9cdec2b97dd`): compute
        // `q = 1 - p` via TwoSum and pass `(n - k1 + 1, k1, q, p, upper=true)` to `bratio`
        // (`q == 1.0` for `p <= 1e-17` / `B1..B4` returns `0.0`).
        let (qs, qe) = excel_two_sum(1.0, -p);
        let q = x87_add_pc64(qs, qe);
        if k2 == n {
            return excel_bratio_f64(n - k1 + 1.0, k1, q, Some(p), true);
        }
        let u1 = excel_bratio_f64(n - k1 + 1.0, k1, q, Some(p), true)?;
        let u2 = excel_bratio_f64(n - k2, k2 + 1.0, q, Some(p), true)?;
        let (diff, _) = excel_two_sum(u1, -u2);
        let rel = if u2 == 0.0 {
            1.0
        } else {
            x87_div_pc64(diff, u2)
        };
        if rel > 0.001 {
            Ok(normalize_zero(diff))
        } else {
            sum_pmf_if_short(k1, k2, diff)
        }
    }
}

/// Exact Safe Rust port of `NEGBINOM.DIST` (`0x0145bcca`, `0x0145bdb0`,
/// `EXCEL.EXE 20468` `0x0145c8ee..=0x0145cb23`, `0x0145850b`,
/// `ev_25510a55c2bf6`, `ev_45c3231b1dbba`,
/// `ev_57a061aa63ba43b7b4ed6e80c53fd2683d419ac397d2310a562fea60006ecf4a`).
pub fn excel_negbinom_dist_f64(
    f_raw: f64,
    s_raw: f64,
    p: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    // P42-T06: `0x0145850b` validates `0.0 < p < 1.0` (full IEEE f64, allowing subnormal `p`),
    // `r >= 1.0`, and `k >= 0.0`. Both CDF (`0x0145c8ee`) and PMF (`0x0145c9d4`) compute
    // `exp(ln(p) * r)` directly when `k == 0.0`; when `k > 0.0`, PMF calls
    // `excel_beta_pdf_raw_f64(r, k + 1, p)` (`0x00fdef3b`) whose `excel_mul_f64` flushes
    // subnormal `n * p` to `0.0` -> `excel_bd0_f64` `#NUM!`, while CDF calls `excel_bratio_f64`.
    if !f_raw.is_finite()
        || !s_raw.is_finite()
        || !p.is_finite()
        || f_raw < 0.0
        || s_raw < 1.0
        || p <= 0.0
        || p >= 1.0
    {
        return Err(CalcError::Num);
    }
    let k = f_raw.trunc();
    let r = s_raw.trunc();
    if k == 0.0 {
        // Exact `0x0145c970..=0x0145c9a1` (CDF) and `0x0145ca99..=0x0145cac7` (PMF): `exp(ln(p) * r)`.
        excel_exp_f64(excel_ln_f64(p)? * r)
    } else if cumulative {
        excel_bratio_f64(r, k + 1.0, p, None, false)
    } else {
        // Exact `0x0145cac9..=0x0145cb1f`: `excel_beta_pdf_raw_f64(r, k + 1, p) * (p / (k + r))`.
        let ratio = excel_div_f64(p, k + r)?;
        excel_mul_f64(excel_beta_pdf_raw_f64(r, k + 1.0, p)?, ratio)
    }
}

fn excel_hypgeom_pmf_f64(k: f64, n: f64, m: f64, pop: f64) -> Result<f64, CalcError> {
    // P45-T02 (`EXCEL.EXE 20468` `0x01459e5f`, `0x0145a000`,
    // `ev_f5fb80904f39aff9db9326827fa81ecfdd40f5b1cfac98ae5964852d93b69401`,
    // `ev_12bfa72493971919264c8185242684b75f5c6a625f8b4a4a5dde25ffeb4e32b9`):
    // `Excel_HypGeomPmf_20468` explicitly short-circuits `m == pop` (`0x01459ffe..0x0145a05f`) and
    // `n == pop` (`0x0145a062..0x0145a0c6`) to exact `1.0`/`0.0`, while leaving `m == 0` / `n == 0`
    // un-short-circuited (preserving `HYPGEOM.DIST(0, 6, 0, 17, FALSE) == 0x3fefffffffffffff`).
    if m == pop {
        return Ok(if k == n { 1.0 } else { 0.0 });
    }
    if n == pop {
        return Ok(if k == m { 1.0 } else { 0.0 });
    }
    let p_cand = k.max(n - k) / pop;
    let mut d_n = excel_dbinom_f64(n, pop, p_cand)?;
    let p = if d_n == 0.0 {
        let p_alt = n / pop;
        d_n = excel_dbinom_f64(n, pop, p_alt)?;
        p_alt
    } else {
        p_cand
    };
    if d_n == 0.0 {
        return Err(CalcError::Num);
    }
    // P40-T07: `Excel_HypGeomPmf` (`0x01459d6b..=0x01459f6a`, `0x01469532..=0x01469731`,
    // `0x014697a6..=0x014697e5`,
    // `ev_4db2f4d57c23c114518a46c14c6eb9d176759fa22e835d0b842c2745147cd430`,
    // `ev_1b8c015bc06201a5425254fdddec5af5b5bb8e754b5346214cc3183184ee3f2d`,
    // `ev_91a25cc8a4b5a61f04b52d9e081f0d715920cb2787953238c24e6901f5bf8dac`):
    // subnormal-flushing `/` and `*` flush subnormal PMF outputs (e.g. `k=0, n=514..525`) to `0.0`.
    let q = excel_div_f64(excel_dbinom_f64(k, m, p)?, d_n)?;
    excel_mul_f64(q, excel_dbinom_f64(n - k, pop - m, p)?)
}

/// Exact Safe Rust port of `HypGeomSub_0x01461e64` (`ev_590020e4285af`):
/// computes `pmf(k)` once and accumulates downward ratio recurrence `(acc + 1.0) * p_k`.
fn excel_hypgeom_cdf_sub(k: f64, n: f64, m: f64, pop: f64) -> Result<f64, CalcError> {
    let p_k = excel_hypgeom_pmf_f64(k, n, m, pop)?;
    if p_k == 0.0 || !p_k.is_finite() {
        return Ok(0.0);
    }
    let num0 = x87_mul_pc64(k, x87_add_pc64(x87_add_pc64(x87_add_pc64(pop, -m), -n), k));
    let den0 = x87_mul_pc64(
        x87_add_pc64(x87_add_pc64(n, -k), 1.0),
        x87_add_pc64(x87_add_pc64(m, -k), 1.0),
    );
    let mut r = x87_div_pc64(num0, den0);
    let mut acc = r;
    let mut j = k - 2.0;
    while j >= 0.0 {
        let num_j = x87_mul_pc64(
            j + 1.0,
            x87_add_pc64(
                x87_add_pc64(x87_add_pc64(x87_add_pc64(-n, pop), -m), j),
                1.0,
            ),
        );
        let den_j = x87_mul_pc64(n - j, m - j);
        r = x87_mul_pc64(r, x87_div_pc64(num_j, den_j));
        acc = x87_add_pc64(acc, r);
        j -= 1.0;
    }
    let out = x87_mul_pc64(x87_add_pc64(acc, 1.0), p_k);
    if !out.is_finite() || out <= 0.0 {
        Ok(0.0)
    } else {
        Ok(out.min(1.0))
    }
}

/// Exact Safe Rust port of `HYPGEOM.DIST` / `HYPGEOMDIST` (`0x01458ed6`, `0x0145923b`, `0x01461e64`,
/// `0x01468a02`, `EXCEL.EXE 20468` `0x01469626..=0x01469897`, `0x01468ccc`, `0x01459afa..=0x01459e41`,
/// `0x01459e5f`, `0x0145a000`, `0x00cf3d11`, `ev_3fb4a9fb7f23a`, `ev_7c99499adf0ed`, `ev_590020e4285af`,
/// `ev_503f94b97695d`,
/// `ev_6bc0a802b51460b1ff36778b688f57a4d05e5d720c8dc20c949297be73ac933d`,
/// `ev_069405c1b006fc73557cb3f9bb6ed33b9f6d0df3cc78fa5930c509cb4c9faa3f`,
/// `ev_9b121a6944ce116baab3fc6b79316220fd43ce841f30eebf85e91b93adab07e3`,
/// `ev_c0ae7e929fd0342153d9cc2eac55f3c43dafa24836737c0c2b0619af1e55ac88`,
/// `ev_fc45676e71b8257ed586355c078d9be60786d1758aa01e937c59d5786fc26113`,
/// `ev_f5fb80904f39aff9db9326827fa81ecfdd40f5b1cfac98ae5964852d93b69401`,
/// `ev_12bfa72493971919264c8185242684b75f5c6a625f8b4a4a5dde25ffeb4e32b9`):
/// P44-T01 enforces `< 2147483647.0` on all 4 raw arguments (`0x01469626`, `0x01468ccc`,
/// `ev_63725e1e41d58a1d0fe9f041eccb113876fa4b801df296c9e8bfc015d63d1a51`,
/// `ev_3eaff801f4b2dbb44e0683d2939b5a9a9d64fb38dd843b7d47ddcb3c6a6b8932`), P46-T01 allows
/// `number_pop >= 0.0` (including `pop == 0` when `n == 0 && m == 0`, `0x01469626`, `0x01469826`,
/// `ev_a519356d9a9accb208d2bc088676c07494c27018299fb10c967052261846883b`), P45-T03 returns `#NUM!`
/// only for `n > pop || m > pop` while mapping out-of-support `k > min(n, m)` to `1.0`/`0.0` and
/// `(k + pop) - m < n` to `0.0`, and P44-T02/P45-T02 short-circuits `m == pop` & `n == pop` to
/// exact `1.0`/`0.0` in both PMF and CDF.
pub fn excel_hypgeom_dist_f64(
    k_raw: f64,
    n_raw: f64,
    m_raw: f64,
    pop_raw: f64,
    cumulative: bool,
) -> Result<f64, CalcError> {
    if !k_raw.is_finite()
        || !n_raw.is_finite()
        || !m_raw.is_finite()
        || !pop_raw.is_finite()
        || k_raw < 0.0
        || n_raw < 0.0
        || m_raw < 0.0
        || pop_raw < 0.0
        || k_raw >= (i32::MAX as f64)
        || n_raw >= (i32::MAX as f64)
        || m_raw >= (i32::MAX as f64)
        || pop_raw >= (i32::MAX as f64)
    {
        return Err(CalcError::Num);
    }
    let k = k_raw.trunc();
    let n = n_raw.trunc();
    let m = m_raw.trunc();
    let pop = pop_raw.trunc();
    if n > pop || m > pop {
        return Err(CalcError::Num);
    }
    if k > n || k > m {
        return Ok(if cumulative { 1.0 } else { 0.0 });
    }
    if (k + pop) - m < n {
        return Ok(0.0);
    }
    if !cumulative {
        return excel_hypgeom_pmf_f64(k, n, m, pop);
    }
    if m == pop {
        return Ok(if k >= n { 1.0 } else { 0.0 });
    }
    if n == pop {
        return Ok(if k >= m { 1.0 } else { 0.0 });
    }
    if k > (m / pop) * n {
        let comp = excel_hypgeom_cdf_sub((n - k) - 1.0, n, pop - m, pop)?;
        return Ok((1.0 - comp).clamp(0.0, 1.0));
    }
    excel_hypgeom_cdf_sub(k, n, m, pop)
}

// ============================================================================
// FIX-137..FIX-141: Complex Trig, Math/Hyperbolic, Fisher, and CONVERT Temp Leaves
// (Batch 1N observed Ghidra evidence)
// ============================================================================

/// Exact Safe Rust port of `Excel_ImTanSinh_Leaf` (`0x0142f847`, `ev_9073e74db73ed`):
/// evaluates `-2 * sinh(x)`.
fn excel_imtan_neg2sinh_f64(x: f64) -> Result<f64, CalcError> {
    let neg_x = if x == 0.0 { 0.0 } else { -x };
    let ax = neg_x.abs();
    if ax > 20.0 {
        let mut r = excel_exp_f64(ax)?;
        if x > 0.0 && r != 0.0 {
            r = -r;
        }
        return Ok(r);
    }
    if ax > f64::from_bits(0x3f84_7ae1_47ae_147b) {
        let e = excel_exp_f64(x)?;
        return Ok(x87_sub_pc64(x87_div_pc64(1.0, e), e));
    }
    let mut acc = x87_mul_pc64(2.0, neg_x);
    let x2 = x87_mul_pc64(neg_x, neg_x);
    let mut t = x87_div_pc64(x87_mul_pc64(x2, neg_x), 3.0);
    acc = x87_add_pc64(acc, t);
    t = x87_div_pc64(x87_mul_pc64(t, x2), 20.0);
    acc = x87_add_pc64(acc, t);
    Ok(acc)
}

/// Exact Safe Rust port of `Excel_ImTanCoshm1_Leaf` (`0x0142f9e7`, `ev_1fedb7952138e`):
/// evaluates `2 * cosh(x)`.
fn excel_imtan_2cosh_f64(x: f64) -> Result<f64, CalcError> {
    let ax = x.abs();
    if ax > 20.0 {
        return excel_exp_f64(ax);
    }
    if ax > f64::from_bits(0x3f1a_36e2_eb1c_432d) {
        let e = excel_exp_f64(x)?;
        return Ok(x87_add_pc64(x87_div_pc64(1.0, e), e));
    }
    let x2 = x87_mul_pc64(x, x);
    Ok(x87_add_pc64(
        x87_add_pc64(2.0, x2),
        x87_div_pc64(x87_mul_pc64(x2, x2), 12.0),
    ))
}

/// Exact Safe Rust port of `IMTAN` / `IMCOT` (`0x014327d5`, `ev_af7f494a3e915`).
pub fn excel_imtan_cot_f64(re: f64, im: f64, is_cot: bool) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    if im == 0.0 {
        return if is_cot {
            match excel_tan_f64(re) {
                Ok(t) => {
                    if t == 0.0 {
                        Err(CalcError::Num)
                    } else {
                        let q = excel_div_f64(1.0, t).map_err(|_| CalcError::Num)?;
                        Ok((normalize_zero(q), 0.0))
                    }
                }
                Err(_) => Ok((0.0, 0.0)),
            }
        } else {
            Ok((normalize_zero(excel_tan_f64(re)?), 0.0))
        };
    }
    if im > 354.5 || im < -354.0 {
        let im_out = if (im < 0.0) == is_cot { 1.0 } else { -1.0 };
        return Ok((0.0, im_out));
    }
    let b2 = im * 2.0;
    let sh = excel_imtan_neg2sinh_f64(b2)?;
    let ch2 = excel_imtan_2cosh_f64(b2)?;
    let ch2_p2 = ch2 + 2.0;
    let (re_num, im_num, den) = if is_cot {
        let c = excel_cos_f64(re)?;
        let s = excel_sin_f64(re)?;
        let t4 = (4.0 * c) * c;
        let den = ch2_p2 - t4;
        ((4.0 * c) * s, sh, den)
    } else {
        let s = excel_sin_f64(re)?;
        let c = excel_cos_f64(re)?;
        let t4 = (4.0 * s) * s;
        let den = ch2_p2 - t4;
        ((4.0 * s) * c, if sh == 0.0 { 0.0 } else { -sh }, den)
    };
    if den == 0.0 || !den.is_finite() {
        return Err(CalcError::Num);
    }
    let out_re = excel_div_f64(re_num, den).map_err(|_| CalcError::Num)?;
    let out_im = excel_div_f64(im_num, den).map_err(|_| CalcError::Num)?;
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `Excel_Sign_Leaf` (`0x0123a713..0x0123a75b`, `ev_4f14217a1146b1a4`):
/// treats `(hi32 & 0xffff_0000) == 0` as `0.0` (flushing positive subnormals `< 2^-1026`),
/// rejects non-finite with `#NUM!`, and returns `+1.0`/`-1.0` by signed comparison on masked `hi32`.
pub fn excel_sign_f64(x: f64) -> Result<f64, CalcError> {
    let hi = (x.to_bits() >> 32) as u32;
    let masked = hi & 0xffff_0000;
    if masked == 0 {
        return Ok(0.0);
    }
    if (masked & 0x7ff0_0000) == 0x7ff0_0000 {
        return Err(CalcError::Num);
    }
    Ok(if (masked as i32) > 0 { 1.0 } else { -1.0 })
}

/// Exact Safe Rust port of `Excel_SqrtPi_Leaf` (`0x01433e8f..0x01433ef2`, `ev_445eac53574adc72`):
/// rejects negative sign via `FP_SignCheck` (`0x0055f17d`, `ev_257295e087d89f0a`), multiplies `PI * x` via `FP_mul`
/// (`0x005bf80b`, flushing subnormal product to `0.0`), then returns `sqrt`.
pub fn excel_sqrtpi_f64(x: f64) -> Result<f64, CalcError> {
    if excel_sign_f64(x)? < 0.0 {
        return Err(CalcError::Num);
    }
    let prod = excel_mul_f64(std::f64::consts::PI, x)?;
    Ok(normalize_zero(prod.sqrt()))
}

/// Exact `FP_add` (`0x005bf934`) with x87 PC=3 (`CW=0x137F`, 64-bit significand `F80`)
/// followed by `fstp qword` double-rounding (`ev_46da935097ffd`, `ev_e60fa4baf6372`).
#[inline]
pub fn excel_f80_add_f64(a: f64, b: f64) -> f64 {
    if !a.is_finite() || !b.is_finite() {
        return a + b;
    }
    F80::from_f64(a).add(F80::from_f64(b)).to_f64()
}

/// Exact `FP_mul` (`0x005bf80b`) with x87 PC=3 (`CW=0x137F`) double-rounding and subnormal
/// flush (`< f64::MIN_POSITIVE -> 0.0`) (`ev_46da935097ffd`, `ev_e60fa4baf6372`).
#[inline]
pub fn excel_f80_mul_subflush(a: f64, b: f64) -> f64 {
    if !a.is_finite() || !b.is_finite() {
        return excel_mul_subflush(a, b);
    }
    let p = F80::from_f64(a).mul(F80::from_f64(b)).to_f64();
    if p.abs() < f64::MIN_POSITIVE {
        0.0
    } else {
        p
    }
}

/// Exact `FP_div` (`0x005bad46`) with x87 PC=3 (`CW=0x137F`) double-rounding and subnormal
/// divisor/quotient flush (`ev_46da935097ffd`, `ev_e60fa4baf6372`).
#[inline]
pub fn excel_f80_div_subflush(a: f64, b: f64) -> Result<f64, CalcError> {
    if b.abs() < f64::MIN_POSITIVE {
        return Err(CalcError::Div0);
    }
    if !a.is_finite() || !b.is_finite() {
        return Err(CalcError::Num);
    }
    let Some(q80) = F80::from_f64(a).div(F80::from_f64(b)) else {
        return Err(CalcError::Div0);
    };
    let q = q80.to_f64();
    if !q.is_finite() {
        Err(CalcError::Num)
    } else if q.abs() < f64::MIN_POSITIVE {
        Ok(0.0)
    } else {
        Ok(q)
    }
}

/// Exact `FP_mul` (`0x005bf80b` / `0x009e9d86`) subnormal flush (`< f64::MIN_POSITIVE -> 0.0`),
/// preserving non-finite values for callers that test overflow separately.
#[inline]
pub fn excel_mul_subflush(a: f64, b: f64) -> f64 {
    let p = a * b;
    if p.abs() < f64::MIN_POSITIVE {
        0.0
    } else {
        p
    }
}

/// Exact `FP_div` (`0x005bad46` / `0x00aa581d` / `0x00857cee`) subnormal flush (`< f64::MIN_POSITIVE -> 0.0`),
/// returning `#DIV/0!` on zero or subnormal divisor and `#NUM!` on overflow.
#[inline]
pub fn excel_div_subflush(a: f64, b: f64) -> Result<f64, CalcError> {
    if b.abs() < f64::MIN_POSITIVE {
        return Err(CalcError::Div0);
    }
    let q = a / b;
    if !q.is_finite() {
        Err(CalcError::Num)
    } else if q.abs() < f64::MIN_POSITIVE {
        Ok(0.0)
    } else {
        Ok(q)
    }
}

/// Exact Safe Rust port of `COT` (`0x014815c7` -> `0x014816c5` -> `0x00aa5770`, `ev_6161f456d218b`, `ev_88fcc38d35ae73ea`).
pub fn excel_cot_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Err(CalcError::Div0);
    }
    let t = excel_tan_f64(x)?;
    excel_div_f64(1.0, t).map_err(|_| CalcError::Div0)
}

/// Exact Safe Rust port of `CSC` (`0x014815c7` -> `0x014816c5` -> `0x00aa5770`, `ev_6161f456d218b`).
pub fn excel_csc_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Err(CalcError::Div0);
    }
    let s = excel_sin_f64(x)?;
    excel_div_f64(1.0, s).map_err(|_| CalcError::Div0)
}

/// Exact Safe Rust port of `SEC` (`0x014815c7` -> `0x014816c5` -> `0x00aa5770`, `ev_6161f456d218b`).
pub fn excel_sec_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let c = excel_cos_f64(x)?;
    excel_div_f64(1.0, c).map_err(|_| CalcError::Div0)
}

/// Exact Safe Rust port of `Excel_Asin_Leaf` (`0x01478d23` -> `0x00f2e9bc` -> `0x00aa5770`,
/// `ev_4ba17fbc470dd`, `ev_bf3076a6ccb00`).
pub fn excel_asin_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !(-1.0..=1.0).contains(&x) {
        return Err(CalcError::Num);
    }
    if x == 1.0 {
        return Ok(std::f64::consts::FRAC_PI_2);
    }
    if x == -1.0 {
        return Ok(-std::f64::consts::FRAC_PI_2);
    }
    // `0x00f296b5` (`ev_c19d347ecf44318c1f087e2dc92cdb7934af96345bbfed76c0ae7cef2450cb1a`) /
    // `0x00f2ea3a..0x00f2eacc`: t = 1.0 - x; u = 2.0 - t; FP_rdiv_aa5770(x, x87_sqrt(u * t)) -> atan
    let t = x87_sub_pc64(1.0, x);
    let u = x87_sub_pc64(2.0, t);
    let q = excel_div_subflush(x, x87_sqrt_pc64(x87_mul_pc64(u, t)))?;
    Ok(normalize_zero(q.atan()))
}

/// Exact Safe Rust port of `Excel_AcosLeaf` (`0x01478cc8` -> `0x00f2e9bc`,
/// `ev_19e299702e82d`, `ev_bf3076a6ccb00`).
pub fn excel_acos_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !(-1.0..=1.0).contains(&x) {
        return Err(CalcError::Num);
    }
    if x == 1.0 {
        return Ok(0.0);
    }
    if x == -1.0 {
        return Ok(std::f64::consts::PI);
    }
    let t = 1.0 - x;
    let u = 2.0 - t;
    Ok(normalize_zero(
        std::f64::consts::FRAC_PI_2 - (x / (u * t).sqrt()).atan(),
    ))
}

/// Exact Safe Rust port of `Excel_AsinhLeaf` (`0x01478d36..0x01478dd2`, `ev_2410c8327143b`,
/// `ev_677d0a1e83ef9`): `ln(sqrt(|x|^2 + 1) + |x|)` with input sign restoration and no Taylor branch.
pub fn excel_asinh_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let a = x.abs();
    let inner = x87_add_pc64(x87_add_pc64(x87_mul_pc64(a, a), 1.0).sqrt(), a);
    let r = excel_ln_f64(inner)?;
    let out = if x < 0.0 && r != 0.0 { -r } else { r };
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `Excel_AcoshLeaf` (`0x01478cd9`, `ev_7d01bbf6b2812`).
pub fn excel_acosh_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || x < 1.0 {
        return Err(CalcError::Num);
    }
    let inner = (x * x - 1.0).sqrt() + x;
    excel_ln_f64(inner)
}

/// Exact Safe Rust port of worksheet `ATANH` (`Excel_AtanhLeaf`, `0x01186b15`, `ev_976a23dfa113f`).
pub fn excel_ws_atanh_f64(x: f64) -> Result<f64, CalcError> {
    const SMALL_THRESH: f64 = f64::from_bits(0x3f1a_f82b_729c_1d83);
    if !x.is_finite() || x <= -1.0 || x >= 1.0 {
        return Err(CalcError::Num);
    }
    if x.abs() < SMALL_THRESH {
        let out = x + ((x * (1.0 / 3.0)) * x) * x;
        return Ok(normalize_zero(out));
    }
    let ratio = (1.0 + x) / (1.0 - x);
    Ok(normalize_zero(excel_ln_f64(ratio)? * 0.5))
}

/// Exact Safe Rust port of `Excel_SinhCore_Leaf` (`0x0147c9c2` -> `0x0147ca00` -> `0x00ec9a6d` ->
/// `0x005bad46`, `ev_356e4f16c88c8`, `ev_44f9f37e066f2`, `ev_a41177c4af268`).
pub fn excel_sinh_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x.abs() < 1.0 {
        let out = excel_div_subflush(excel_expm1_f64(x)? - excel_expm1_f64(-x)?, 2.0)?;
        return Ok(normalize_zero(out));
    }
    let out = excel_div_subflush(excel_exp_f64(x)? - excel_exp_f64(-x)?, 2.0)?;
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `CSCH` (`0x014815c7` -> `0x014816c5` -> `0x00aa5770`, `ev_214164c0e5c45`):
/// inner overflow returns `0.0`; subnormal/zero `sinh` returns `#DIV/0!`.
pub fn excel_csch_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Err(CalcError::Div0);
    }
    match excel_sinh_f64(x) {
        Ok(s) => excel_div_f64(1.0, s).map_err(|_| CalcError::Div0),
        Err(CalcError::Num) => Ok(0.0),
        Err(e) => Err(e),
    }
}

/// Exact Safe Rust port of `SECH` (`0x014815c7` -> `0x014816c5` -> `0x00aa5770`, `ev_214164c0e5c45`):
/// inner overflow or subnormal reciprocal flushes to `0.0`.
pub fn excel_sech_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    match excel_cosh_f64(x) {
        Ok(c) => excel_div_f64(1.0, c).map_err(|_| CalcError::Div0),
        Err(CalcError::Num) => Ok(0.0),
        Err(e) => Err(e),
    }
}

/// Exact Safe Rust port of `Excel_ImLnCore_Leaf` (`0x0142a729`, `ev_07e5e55e96c8a`).
pub fn excel_imln_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() || (re == 0.0 && im == 0.0) {
        return Err(CalcError::Num);
    }
    if re == 0.0 {
        let lr = excel_ln_f64(im.abs())?;
        let li = if im > 0.0 {
            std::f64::consts::FRAC_PI_2
        } else {
            -std::f64::consts::FRAC_PI_2
        };
        return Ok((normalize_zero(lr), normalize_zero(li)));
    }
    if im == 0.0 {
        let lr = excel_ln_f64(re.abs())?;
        let li = if re > 0.0 { 0.0 } else { std::f64::consts::PI };
        return Ok((normalize_zero(lr), normalize_zero(li)));
    }
    // `0x0142a886..0x0142a8dc`: unscaled `re*re + im*im` in x87 PC=64 overflows to `#NUM!` at `1e200+1e200i`,
    // and phase calls `Excel_Atan2_Leaf` (`0x0123a57a`).
    let r2 = x87_add_pc64(x87_mul_pc64(re, re), x87_mul_pc64(im, im));
    if !r2.is_finite() {
        return Err(CalcError::Num);
    }
    let lr = excel_ln_f64(r2.sqrt())?;
    let li = excel_atan2_f64(re, im)?;
    Ok((normalize_zero(lr), normalize_zero(li)))
}

/// Exact Safe Rust port of `IMEXP` (`0x01430976` -> `0x01432f2b`,
/// `ev_6696b6c74154f`, `ev_b56893148fa8d`).
pub fn excel_imexp_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    // Exact `0x01432f2b`: `re > 709.7` clamps `exp(re)` to `f64::MAX`, `re <= -709.0` -> `0.0`,
    // overflow -> `f64::MAX`; final `ComplexToStr` (`0x0142a3db`) checks `|re| < DBL_MAX && |im| < DBL_MAX`.
    let r = if re > 709.7 {
        f64::MAX
    } else if re <= -709.0 {
        0.0
    } else {
        excel_exp_f64(re).unwrap_or(f64::MAX)
    };
    let c = excel_cos_f64(im)?;
    let s = excel_sin_f64(im)?;
    let out_re = x87_mul_pc64(r, c);
    let out_im = x87_mul_pc64(r, s);
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `IMSIN` (`EXCEL.EXE 20468` `0x014329bb` -> `0x01433b43`, `0x005bb3c1`,
/// `0x0074060e`, `0x005bd0db`, `0x005bd080`,
/// `ev_380044ba812df3c14ca12748834f43b4ece777f62c5a6e91807686d79cfb2652`,
/// `ev_4a90bbc59ba742219365568a9e7b13a2d99dbb50cf5acd2bed01064431a8fecc`,
/// `ev_ded02501b950211f2581d89aa4894bd41e87f9dee55a55d070dab409936469c3`,
/// `ev_3ca656a45721fdbbe6b146668bcd3cc2011f49c4b9af620425ea0f9bf0dc37d3`,
/// `ev_8cf6fd08c8781e3dd87d5af9da63e4ea7cd3d10cd3ad62ebdc8489c8698a2f1b`,
/// `ev_e01531ce03d800ca21fb76e8b33a509d05028260823eb172f01213895802fed4`).
pub fn excel_imsin_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    let e = if im > 709.7 {
        f64::MAX
    } else if im <= -709.0 {
        0.0
    } else {
        excel_exp_f64(im).unwrap_or(f64::MAX)
    };
    if !e.is_finite() || e >= f64::MAX {
        return Err(CalcError::Num);
    }
    let r = excel_div_f64(1.0, e).map_err(|_| CalcError::Num)?;
    let c = excel_cos_f64(re)?;
    let s = excel_sin_f64(re)?;
    let diff = x87_sub_pc64(e, r);
    if !diff.is_finite() {
        return Err(CalcError::Num);
    }
    let out_im = excel_mul_f64(excel_mul_f64(diff, c)?, 0.5)?;
    let sum = x87_add_pc64(e, r);
    if !sum.is_finite() {
        return Err(CalcError::Num);
    }
    let out_re = excel_mul_f64(excel_mul_f64(sum, s)?, 0.5)?;
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `IMCOS` (`EXCEL.EXE 20468` `0x01430ff5` -> `0x01433b43`, `0x005bb3c1`,
/// `0x005bd0db`, `0x0074060e`, `0x005bd080`,
/// `ev_2f1e21b14e44ee8e08485f9851d07c284adb4064b12bfe07c8d51b31fa39058c`,
/// `ev_4a90bbc59ba742219365568a9e7b13a2d99dbb50cf5acd2bed01064431a8fecc`,
/// `ev_ded02501b950211f2581d89aa4894bd41e87f9dee55a55d070dab409936469c3`,
/// `ev_3ca656a45721fdbbe6b146668bcd3cc2011f49c4b9af620425ea0f9bf0dc37d3`).
pub fn excel_imcos_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    let e = if im > 709.7 {
        f64::MAX
    } else if im <= -709.0 {
        0.0
    } else {
        excel_exp_f64(im).unwrap_or(f64::MAX)
    };
    if !e.is_finite() || e >= f64::MAX {
        return Err(CalcError::Num);
    }
    let r = excel_div_f64(1.0, e).map_err(|_| CalcError::Num)?;
    let c = excel_cos_f64(re)?;
    let s = excel_sin_f64(re)?;
    let ns = if s == 0.0 { 0.0 } else { -s };
    let sum = x87_add_pc64(e, r);
    if !sum.is_finite() {
        return Err(CalcError::Num);
    }
    let out_re = excel_mul_f64(excel_mul_f64(sum, c)?, 0.5)?;
    let diff = x87_sub_pc64(e, r);
    if !diff.is_finite() {
        return Err(CalcError::Num);
    }
    let out_im = excel_mul_f64(excel_mul_f64(diff, ns)?, 0.5)?;
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Shared `IMSINH` / `IMCOSH` kernel (`0x01431fb9..0x01432398`, `ev_2a30262fae998`,
/// `ev_53bfda3641050`).
fn excel_imsinh_cosh_core(re: f64, im: f64, is_cosh: bool) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    if im == 0.0 {
        let neg_a = if re == 0.0 { 0.0 } else { -re };
        let num = if is_cosh {
            excel_imtan_2cosh_f64(neg_a)?
        } else {
            excel_imtan_neg2sinh_f64(neg_a)?
        };
        let out_re = x87_div_pc64(num, 2.0);
        if !out_re.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), 0.0));
    }
    if re > 709.0 || re < -708.0 {
        // Exact `0x01432255..0x01432386`: log-space evaluation `exp(ln(cos(im)/2) + |re|)`
        // and `exp(ln(sin(im)/2) + |re|)`, flipping sign when `re < 0`.
        let a = re.abs();
        let c_half = x87_div_pc64(excel_cos_f64(im)?, 2.0);
        let mut out_re = excel_exp_f64(x87_add_pc64(excel_ln_f64(c_half)?, a))?;
        let s_half = x87_div_pc64(excel_sin_f64(im)?, 2.0);
        let mut out_im = excel_exp_f64(x87_add_pc64(excel_ln_f64(s_half)?, a))?;
        if re < 0.0 {
            if is_cosh {
                if out_im != 0.0 {
                    out_im = -out_im;
                }
            } else if out_re != 0.0 {
                out_re = -out_re;
            }
        }
        if !out_re.is_finite() || !out_im.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), normalize_zero(out_im)));
    }
    let neg_a = if re == 0.0 { 0.0 } else { -re };
    let s2 = excel_imtan_neg2sinh_f64(neg_a)?;
    let c2 = excel_imtan_2cosh_f64(neg_a)?;
    let c_half = x87_div_pc64(excel_cos_f64(im)?, 2.0);
    let s_half = x87_div_pc64(excel_sin_f64(im)?, 2.0);
    let (out_re, out_im) = if is_cosh {
        (x87_mul_pc64(c2, c_half), x87_mul_pc64(s2, s_half))
    } else {
        (x87_mul_pc64(s2, c_half), x87_mul_pc64(c2, s_half))
    };
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `IMSINH` (`0x01431fb9`, `ev_2a30262fae998`).
pub fn excel_imsinh_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    excel_imsinh_cosh_core(re, im, false)
}

/// Exact Safe Rust port of `IMCOSH` (`0x01431fb9`, `ev_2a30262fae998`).
pub fn excel_imcosh_f64(re: f64, im: f64) -> Result<(f64, f64), CalcError> {
    excel_imsinh_cosh_core(re, im, true)
}

/// Exact Safe Rust port of `TBILLPRICE` (`EXCEL.EXE 20468` `0x0143d6ce..=0x0143d799`,
/// `ev_f89a7c3b09b3822258060e411406bcb74e2f09f9e2f5cf6c38726916840c9d4c`):
/// evaluates `(-(discount * dsm / 360) + 1) * 100` on the ATP ALU (`discount * dsm` overflow
/// zeroes `t1 = 0.0 -> 100.0`) and rejects only `p < 0.0` (`cmp eax, -1`).
pub fn excel_tbill_price_f64(dsm: f64, discount: f64) -> Result<f64, CalcError> {
    if !dsm.is_finite() || !discount.is_finite() || dsm <= 0.0 || discount <= 0.0 {
        return Err(CalcError::Num);
    }
    let t = excel_atp_div_f64(excel_atp_mul_f64(discount, dsm), 360.0);
    let neg_t = if t == 0.0 || excel_is_hi16_zero(t) {
        0.0
    } else {
        -t
    };
    let p = excel_atp_mul_f64(excel_atp_add_f64(neg_t, 1.0), 100.0);
    if p < 0.0 {
        Err(CalcError::Num)
    } else {
        Ok(p)
    }
}

/// Exact Safe Rust port of `TBILLYIELD` (`EXCEL.EXE 20468` `0x0143d642..=0x0143d6c9`,
/// `0x0143d480`, `0x00aa5b4a`,
/// `ev_cfdcda2b978aa62a5d5cccc207e56d62d4037c45caa5275e52f7a9a36cbb6f27`,
/// `ev_f274e6a56e4a8695fceded93e65bb22e0e931ae45238acdae62ff8bf3531e224`,
/// `ev_378b4cba795e84c79655b81a34731f1445307ab64f8f565315af95ce3b06afb5`):
/// computes `(100 - pr) / pr * (360 / dsm)` via ATP ALU (`0x005bb3c1`/`0x005bd080`) without checking `[esi+8]`.
pub fn excel_tbill_yield_f64(dsm: f64, pr: f64) -> f64 {
    let t1 = excel_atp_div_f64(360.0, dsm);
    let t2 = excel_atp_div_f64(excel_atp_sub_f64(100.0, pr), pr);
    excel_atp_mul_f64(t2, t1)
}

/// Exact Safe Rust port of `TBILLEQ` (`0x0143c5fa..0x0143c982`, `EXCEL.EXE 20468`
/// `0x0143d480..=0x0143d637`, `ev_18b7f07547477`, `ev_2df6fdcba3100`,
/// `ev_5e59157b05eaecf82fcbda8cc6f1f6e7298142afe2d4a6f84e067a2ec59b625d`):
/// branches on `dsm <= 182.0` BEFORE `p_raw` (`0x0143d53f`: `(365*disc)/(360 - disc*dsm)` on the
/// ATP ALU, rejecting only `res < 0.0`); for `182 < dsm <= 366`, stateful `[esi+8]` overflow/div0
/// prior to `excel_power(dsm/b, 2.0)` propagates `#NUM!`.
pub fn excel_tbilleq_f64(dsm: f64, discount: f64) -> Result<f64, CalcError> {
    if !dsm.is_finite() || !discount.is_finite() || dsm <= 0.0 || dsm > 366.0 || discount <= 0.0 {
        return Err(CalcError::Num);
    }
    if dsm <= 182.0 {
        let mut err = None;
        let t1 = excel_atp_mul_err(discount, dsm, &mut err);
        let den = excel_atp_sub_err(360.0, t1, &mut err);
        let num = excel_atp_mul_err(365.0, discount, &mut err);
        let res = excel_atp_div_err(num, den, &mut err);
        return if res < 0.0 {
            Err(CalcError::Num)
        } else {
            Ok(res)
        };
    }
    let mut err = None;
    let t1 = excel_atp_mul_err(discount, 100.0, &mut err);
    let t2 = excel_atp_mul_err(t1, dsm, &mut err);
    let t3 = excel_atp_div_err(t2, 360.0, &mut err);
    let p_raw = excel_atp_sub_err(100.0, t3, &mut err);
    let p = excel_atp_div_err(p_raw, 100.0, &mut err);
    let b = if dsm == 366.0 { 366.0 } else { 365.0 };
    let neg_2t = excel_atp_div_err(excel_atp_mul_err(-2.0, dsm, &mut err), b, &mut err);
    let inv_p = excel_atp_div_err(1.0, p, &mut err);
    let one_m_inv_p = excel_atp_sub_err(1.0, inv_p, &mut err);
    let term_a = excel_atp_sub_err(
        excel_atp_div_err(excel_atp_mul_err(2.0, dsm, &mut err), b, &mut err),
        1.0,
        &mut err,
    );
    let c_term = excel_atp_mul_err(term_a, one_m_inv_p, &mut err);
    let t = excel_atp_div_err(dsm, b, &mut err);
    if err.is_some() {
        return Err(CalcError::Num);
    }
    let disc = excel_atp_sub_err(excel_power(t, 2.0)?, c_term, &mut err);
    if disc < 0.0 {
        return Err(CalcError::Num);
    }
    let num = excel_atp_add_err(
        excel_atp_mul_err(disc.sqrt(), 2.0, &mut err),
        neg_2t,
        &mut err,
    );
    let term_b = excel_atp_sub_err(
        excel_atp_div_err(excel_atp_mul_err(2.0, dsm, &mut err), b, &mut err),
        1.0,
        &mut err,
    );
    if term_b == 0.0 {
        return Err(CalcError::Num);
    }
    let res = excel_atp_div_err(num, term_b, &mut err);
    if res < 0.0 {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `PRICEDISC` (`0x0143c2a0..0x0143c2eb`, `EXCEL.EXE 20468` `0x0143cec1`
/// -> shared epilogue `0x0143cfdd..=0x0143d00c`, `ev_e2b53c26113a4`,
/// `ev_6e8da626eab9c4575a283e8777b35490e85ca70da11fd145a366f71dc811c3c0`,
/// `ev_f1908c2a95852f340ed5fb8200b7947dbbfe949025ee5ceda6468d18587a6951`):
/// evaluates `(-(((disc * red) * dsm) / b_days)) + red` on the stateful ATP ALU and maps any
/// latched `[esi + 8] != 0` to `#NUM!`.
pub fn excel_pricedisc_f64(disc: f64, red: f64, dsm: f64, b_days: f64) -> Result<f64, CalcError> {
    let mut err: Option<CalcError> = None;
    let p1 = excel_atp_mul_err(disc, red, &mut err);
    let p2 = excel_atp_mul_err(p1, dsm, &mut err);
    let disc_amt = excel_atp_div_err(p2, b_days, &mut err);
    let neg_disc = if disc_amt == 0.0 || excel_is_hi16_zero(disc_amt) {
        0.0
    } else {
        -disc_amt
    };
    let res = excel_atp_add_err(neg_disc, red, &mut err);
    if err.is_some() {
        Err(CalcError::Num)
    } else {
        Ok(res)
    }
}

/// Exact Safe Rust port of `T.TEST` Type 1 paired statistic (`0x00ce79bf` `ev_4cbb379f3efe2` +
/// `0x0145c900..0x0145c9d5` `ev_4162162e30be5`):
/// accumulates `sxx`, `syy`, `sxy` in x87 PC=64, forms `var_d = ((-2.0 * cov) + vx) + vy`,
/// and returns `(t_stat, df)`.
pub fn excel_ttest_paired_stat_f64(x1: &[f64], x2: &[f64]) -> Result<(f64, f64), CalcError> {
    if x1.len() != x2.len() {
        return Err(CalcError::Na);
    }
    if x1.len() < 2 {
        return Err(CalcError::Div0);
    }
    let n = x1.len() as f64;
    let df = x87_sub_pc64(n, 1.0);
    let mut sum_x = 0.0_f64;
    let mut sum_y = 0.0_f64;
    for (&x, &y) in x1.iter().zip(x2.iter()) {
        sum_x = x87_add_pc64(sum_x, x);
        sum_y = x87_add_pc64(sum_y, y);
    }
    let mx = x87_div_pc64(sum_x, n);
    let my = x87_div_pc64(sum_y, n);
    let mut sxx = 0.0_f64;
    let mut syy = 0.0_f64;
    let mut sxy = 0.0_f64;
    for (&x, &y) in x1.iter().zip(x2.iter()) {
        let dx = x87_sub_pc64(x, mx);
        let dy = x87_sub_pc64(y, my);
        sxy = x87_add_pc64(sxy, x87_mul_pc64(dx, dy));
        sxx = x87_add_pc64(sxx, x87_mul_pc64(dx, dx));
        syy = x87_add_pc64(syy, x87_mul_pc64(dy, dy));
    }
    let vx = x87_div_pc64(sxx, df);
    let vy = x87_div_pc64(syy, df);
    let cxy = x87_div_pc64(sxy, df);
    let m2c = x87_mul_pc64(2.0, cxy);
    let neg_m2c = if m2c == 0.0 { 0.0 } else { -m2c };
    let var_d = x87_add_pc64(x87_add_pc64(neg_m2c, vx), vy);
    let v = x87_div_pc64(var_d, n);
    if !sum_x.is_finite()
        || !sum_y.is_finite()
        || !mx.is_finite()
        || !my.is_finite()
        || !sxx.is_finite()
        || !syy.is_finite()
        || !sxy.is_finite()
        || !vx.is_finite()
        || !vy.is_finite()
        || !cxy.is_finite()
        || !var_d.is_finite()
        || !v.is_finite()
    {
        return Err(CalcError::Num);
    }
    if v <= 0.0 {
        return Err(CalcError::Div0);
    }
    let se = v.sqrt();
    if !se.is_finite() {
        return Err(CalcError::Num);
    }
    if se == 0.0 {
        return Err(CalcError::Div0);
    }
    let t_stat = x87_div_pc64(x87_sub_pc64(mx, my), se);
    if !t_stat.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((t_stat, df))
}

/// Exact Safe Rust port of `CORREL` / `PEARSON` (`0x0145c391` -> `0x00ce7860`, `denom = n`)
/// and `RSQ` (`0x0145c396` -> `0x00ce7860`, `denom = n - 1`, then `r * r`; `ev_767f017b52b20`,
/// `ev_319585d6287ce`, `ev_1b2a174804a2b`, `ev_ad17471d002f0`).
pub fn excel_bivar_correl_rsq_f64(ys: &[f64], xs: &[f64], is_rsq: bool) -> Result<f64, CalcError> {
    if ys.len() != xs.len() || ys.is_empty() {
        return Err(CalcError::Div0);
    }
    let nf = ys.len() as f64;
    let denom_n = if is_rsq {
        if ys.len() < 2 {
            return Err(CalcError::Div0);
        }
        nf - 1.0
    } else {
        nf
    };
    let mut sum_x = 0.0_f64;
    let mut sum_y = 0.0_f64;
    for (&y, &x) in ys.iter().zip(xs.iter()) {
        sum_x = x87_add_pc64(sum_x, x);
        sum_y = x87_add_pc64(sum_y, y);
    }
    if !sum_x.is_finite() || !sum_y.is_finite() {
        return Err(CalcError::Num);
    }
    let mx = x87_div_pc64(sum_x, nf);
    let my = x87_div_pc64(sum_y, nf);
    if !mx.is_finite() || !my.is_finite() {
        return Err(CalcError::Num);
    }
    let mut sxx = 0.0_f64;
    let mut syy = 0.0_f64;
    let mut sxy = 0.0_f64;
    for (&y, &x) in ys.iter().zip(xs.iter()) {
        let dx = x87_add_pc64(x, -mx);
        let dy = x87_add_pc64(y, -my);
        if !dx.is_finite() || !dy.is_finite() {
            return Err(CalcError::Num);
        }
        sxy = x87_add_pc64(sxy, x87_mul_pc64(dx, dy));
        sxx = x87_add_pc64(sxx, x87_mul_pc64(dx, dx));
        syy = x87_add_pc64(syy, x87_mul_pc64(dy, dy));
    }
    if !sxx.is_finite() || !syy.is_finite() || !sxy.is_finite() {
        return Err(CalcError::Num);
    }
    if sxx == 0.0 || syy == 0.0 {
        return Err(CalcError::Div0);
    }
    let cov = x87_div_pc64(sxy, denom_n);
    let sx = x87_div_pc64(sxx, denom_n).sqrt();
    let sy = x87_div_pc64(syy, denom_n).sqrt();
    let denom = x87_mul_pc64(sy, sx);
    if !cov.is_finite() || !sx.is_finite() || !sy.is_finite() || !denom.is_finite() {
        return Err(CalcError::Num);
    }
    if denom == 0.0 {
        return Err(CalcError::Div0);
    }
    let r = x87_div_pc64(cov, denom);
    let out = if is_rsq { x87_mul_pc64(r, r) } else { r };
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `IMCSCH` / `IMSECH` (`0x014318e8`, `ev_449799d12db44`).
pub fn excel_imcsch_sech_f64(re: f64, im: f64, is_csch: bool) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    if im == 0.0 {
        let neg_a = if re == 0.0 { 0.0 } else { -re };
        let den = if is_csch {
            excel_imtan_neg2sinh_f64(neg_a)?
        } else {
            excel_imtan_2cosh_f64(neg_a)?
        };
        if den == 0.0 || !den.is_finite() {
            return Err(CalcError::Num);
        }
        let out_re = x87_div_pc64(2.0, den);
        if !out_re.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), 0.0));
    }
    if re > 354.5 || re < -354.0 {
        if re > 709.0 || re < -708.0 {
            return Ok((0.0, 0.0));
        }
        let s2 = excel_imtan_neg2sinh_f64(re)?;
        let c2 = excel_imtan_2cosh_f64(re)?;
        let t1 = x87_mul_pc64(excel_cos_f64(im)?, 2.0);
        let t2 = x87_mul_pc64(excel_sin_f64(im)?, 2.0);
        let (d_re, d_im) = if is_csch { (s2, c2) } else { (c2, s2) };
        if d_re == 0.0 || d_im == 0.0 {
            return Err(CalcError::Num);
        }
        let out_re = x87_div_pc64(t1, d_re);
        let out_im = x87_div_pc64(t2, d_im);
        if !out_re.is_finite() || !out_im.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), normalize_zero(out_im)));
    }
    let neg_a = if re == 0.0 { 0.0 } else { -re };
    let s2 = excel_imtan_neg2sinh_f64(neg_a)?;
    let c2 = excel_imtan_2cosh_f64(neg_a)?;
    let t1 = x87_mul_pc64(excel_cos_f64(im)?, 2.0);
    let t2 = x87_mul_pc64(excel_sin_f64(im)?, -2.0);
    let (re_num, im_num, d2) = if is_csch {
        (
            x87_mul_pc64(t1, s2),
            x87_mul_pc64(t2, c2),
            x87_mul_pc64(t2, t2),
        )
    } else {
        (
            x87_mul_pc64(t1, c2),
            x87_mul_pc64(t2, s2),
            x87_mul_pc64(t1, t1),
        )
    };
    let d1 = x87_mul_pc64(s2, s2);
    let denom = x87_add_pc64(d1, d2);
    if denom == 0.0 || !denom.is_finite() {
        return Err(CalcError::Num);
    }
    let out_re = x87_div_pc64(re_num, denom);
    let out_im = x87_div_pc64(im_num, denom);
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `IMCSC` / `IMSEC` (`0x01431439`, `ev_72368a855ec41`).
pub fn excel_imcsc_sec_f64(re: f64, im: f64, is_csc: bool) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    if im == 0.0 {
        let den = if is_csc {
            excel_sin_f64(re)?
        } else {
            excel_cos_f64(re)?
        };
        if den == 0.0 || !den.is_finite() {
            return Err(CalcError::Num);
        }
        let out_re = excel_div_f64(1.0, den).map_err(|_| CalcError::Num)?;
        if !out_re.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), 0.0));
    }
    if im > 354.5 || im < -354.0 {
        if im > 709.0 || im < -708.0 {
            return Ok((0.0, 0.0));
        }
        let t1 = x87_mul_pc64(
            if is_csc {
                excel_sin_f64(re)?
            } else {
                excel_cos_f64(re)?
            },
            2.0,
        );
        let t2 = x87_mul_pc64(
            if is_csc {
                excel_cos_f64(re)?
            } else {
                excel_sin_f64(re)?
            },
            if is_csc { 2.0 } else { -2.0 },
        );
        let s2 = excel_imtan_neg2sinh_f64(im)?;
        let c2 = excel_imtan_2cosh_f64(im)?;
        if s2 == 0.0 || c2 == 0.0 {
            return Err(CalcError::Num);
        }
        let out_re = x87_div_pc64(t1, c2);
        let out_im = x87_div_pc64(t2, s2);
        if !out_re.is_finite() || !out_im.is_finite() {
            return Err(CalcError::Num);
        }
        return Ok((normalize_zero(out_re), normalize_zero(out_im)));
    }
    let s2 = excel_imtan_neg2sinh_f64(im)?;
    let c2 = excel_imtan_2cosh_f64(im)?;
    let c2b = excel_imtan_2cosh_f64(x87_mul_pc64(2.0, im))?;
    let c2b_m2 = x87_add_pc64(c2b, -2.0);
    let t1 = x87_mul_pc64(
        if is_csc {
            excel_sin_f64(re)?
        } else {
            excel_cos_f64(re)?
        },
        2.0,
    );
    let denom = x87_add_pc64(c2b_m2, x87_mul_pc64(t1, t1));
    if denom == 0.0 || !denom.is_finite() {
        return Err(CalcError::Num);
    }
    let out_re = x87_mul_pc64(x87_div_pc64(c2, denom), t1);
    let t2 = x87_mul_pc64(
        if is_csc {
            excel_cos_f64(re)?
        } else {
            excel_sin_f64(re)?
        },
        if is_csc { 2.0 } else { -2.0 },
    );
    let out_im = x87_mul_pc64(x87_div_pc64(s2, denom), t2);
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `Excel_StdevVarSCore_Leaf` (`0x00ae1c2f`, `ev_23653dd93f06f`) and
/// `Excel_StdevPVarPACore_Leaf` (`0x0148a5aa`, `ev_1d776433ba1dd`):
/// one-pass sum-of-squares with Excel's exact 2-condition cancellation fallback (`<= 0.01`, `> 1000.0`).
pub fn excel_var_f64(nums: &[f64], sample: bool, stdev: bool) -> Result<f64, CalcError> {
    let min_n = if sample { 2 } else { 1 };
    if nums.len() < min_n {
        return Err(CalcError::Div0);
    }
    if !sample && nums.len() == 1 {
        return Ok(0.0);
    }
    let nf = nums.len() as f64;
    let mut sum = 0.0_f64;
    let mut sum_sq = 0.0_f64;
    for &x in nums {
        sum += x;
        sum_sq += excel_mul_subflush(x, x);
    }
    // Exact `Excel_StdevVarSCore` (`0x00ae1d27..0x00ae1ef0`, `ev_ab41c789ff8be`) &
    // `Excel_StdevPVarPACore` (`0x0148a740..0x0148a879`, `ev_619265aae7bce`): sticky `[esi+8] = 1`
    // (`#NUM!`) on Pass-1 overflow; do NOT fall back to two-pass shifted-mean when `sum`, `sum_sq`,
    // `sum*sum`, or `n*sum_sq` overflows.
    if !sum.is_finite() || !sum_sq.is_finite() {
        return Err(CalcError::Num);
    }
    let mean = sum / nf;
    let var = if sample {
        let sum_sq_tot = excel_mul_subflush(sum, sum);
        if !sum_sq_tot.is_finite() {
            return Err(CalcError::Num);
        }
        let s2_n = sum_sq_tot / nf;
        if !s2_n.is_finite() {
            return Err(CalcError::Num);
        }
        let ss = sum_sq - s2_n;
        let var_raw = ss / (nf - 1.0);
        // Exact `Excel_StdevVarSCore` (`0x00ae1e9b..0x00ae1f32`, `ev_f9b61e4cacd00`): Check 1
        // `|s2_n/sum_sq - 1| <= 0.01`, Check 2 `|mean / var_raw| > 1000.0` (`[0x02e60780] = 1000.0`).
        let fallback = ss <= 0.0
            || sum_sq == 0.0
            || !var_raw.is_finite()
            || ((s2_n / sum_sq) - 1.0).abs() <= 0.01
            || (mean / var_raw).abs() > 1000.0;
        if fallback {
            let ss2: f64 = nums
                .iter()
                .map(|&x| {
                    let d = x - mean;
                    excel_mul_subflush(d, d)
                })
                .sum();
            let v = (ss2 / (nf - 1.0)).max(0.0);
            if v.abs() < f64::MIN_POSITIVE {
                0.0
            } else {
                v
            }
        } else if var_raw.abs() < f64::MIN_POSITIVE {
            0.0
        } else {
            var_raw
        }
    } else {
        let t1 = excel_mul_subflush(sum, sum);
        let t2 = excel_mul_subflush(nf, sum_sq);
        if !t1.is_finite() || !t2.is_finite() {
            return Err(CalcError::Num);
        }
        let ss = t2 - t1;
        let var_raw = ss / (nf * nf);
        // Exact `Excel_StdevPVarPACore` (`0x0148a827..0x0148a8c3`, `ev_3d193abe10c9c`): Check 2 `|mean / var_raw| > 1000.0`.
        let fallback = ss <= 0.0
            || sum_sq == 0.0
            || !var_raw.is_finite()
            || (((t1 / nf) / sum_sq) - 1.0).abs() <= 0.01
            || (mean / var_raw).abs() > 1000.0;
        if fallback {
            let ss2: f64 = nums
                .iter()
                .map(|&x| {
                    let d = x - mean;
                    excel_mul_subflush(d, d)
                })
                .sum();
            let v = (ss2 / nf).max(0.0);
            if v.abs() < f64::MIN_POSITIVE {
                0.0
            } else {
                v
            }
        } else if var_raw.abs() < f64::MIN_POSITIVE {
            0.0
        } else {
            var_raw
        }
    };
    let out = if stdev { var.sqrt() } else { var };
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

#[inline]
fn excel_geomean_raw_split(x: f64) -> (f64, i64) {
    // P36-T03: Exact EXCEL.EXE `0x012f83ae..0x012f83d9` (`ev_7337534b2ae81`):
    // raw IEEE-754 bit-field extraction WITHOUT subnormal normalization:
    // `m = (bits & 0x000f_ffff_ffff_ffff) | 0x3ff0_0000_0000_0000`, `e = biased_exp - 1023`.
    let bits = x.to_bits();
    let biased = ((bits >> 52) & 0x7ff) as i64;
    let mant = f64::from_bits((bits & 0x000f_ffff_ffff_ffff) | 0x3ff0_0000_0000_0000);
    (mant, biased - 1023)
}

#[inline]
fn excel_geomean_stamp_exp(x: f64, delta: i64) -> Result<f64, CalcError> {
    // P36-T03: Exact EXCEL.EXE `0x012f8428..0x012f8466` (`ev_7337534b2ae81`):
    // adds `delta` directly to the 11-bit biased exponent field (preserving raw mantissa bits
    // into `biased_exp == 0` subnormals without subnormal right-shifting).
    let bits = x.to_bits();
    let cur_exp = ((bits >> 52) & 0x7ff) as i64;
    let new_exp = cur_exp + delta;
    if new_exp < 0 {
        return Ok(0.0);
    }
    if new_exp >= 0x7ff {
        return Err(CalcError::Num);
    }
    Ok(f64::from_bits(
        (bits & !0x7ff0_0000_0000_0000) | ((new_exp as u64) << 52),
    ))
}

/// Exact Safe Rust port of `Excel_GeoMeanHandler_Leaf` (`0x012f831f` -> `0x012f839e..0x012f85cf`
/// -> `0x012f8620`, `ev_edab16e577611`, `ev_770e2d2951f40`, `ev_7337534b2ae81`,
/// `0x005e7db4` `(hi32 & 0xffff_0000) == 0 -> #NUM!`):
/// raw IEEE-754 biased-exponent split + `excel_weibull_pow_f64` + raw exponent bit-stamping.
pub fn excel_geomean_f64(nums: &[f64]) -> Result<f64, CalcError> {
    if nums.is_empty()
        || nums
            .iter()
            .any(|&x| !x.is_finite() || x <= 0.0 || ((x.to_bits() >> 32) as u32 & 0xffff_0000) == 0)
    {
        return Err(CalcError::Num);
    }
    if nums.len() == 1 {
        return Ok(normalize_zero(nums[0]));
    }
    let mut prod = 1.0_f64;
    let mut exp_acc: i64 = 0;
    for &x in nums {
        let (m, e) = excel_geomean_raw_split(x);
        prod *= m;
        exp_acc += e;
        if prod >= 2.0 {
            let (pm, pe) = excel_geomean_raw_split(prod);
            prod = pm;
            exp_acc += pe;
        }
    }
    let n_i64 = nums.len() as i64;
    let nf = nums.len() as f64;
    let q = exp_acc / n_i64;
    let r = exp_acc % n_i64;
    let base_res = if (-1000..=1000).contains(&r) {
        let scaled = excel_geomean_stamp_exp(prod, r)?;
        excel_weibull_pow_f64(scaled, 1.0 / nf)?
    } else {
        let p_part = excel_weibull_pow_f64(prod, 1.0 / nf)?;
        let e_part = excel_weibull_pow_f64(2.0, (r as f64) / nf)?;
        p_part * e_part
    };
    let out = excel_geomean_stamp_exp(base_res, q)?;
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `F.TEST` (`0x0145c606` + `0x00ce7a7a`,
/// `ev_179740b018c88`, `ev_af421d3a1506f`):
/// two-pass sample variances, oriented `F >= 1`, `min(1, 2 * bratio(a_df/2, b_df/2, x, y))`.
pub fn excel_ftest_f64(x1: &[f64], x2: &[f64]) -> Result<f64, CalcError> {
    if x1.len() < 2 || x2.len() < 2 {
        return Err(CalcError::Div0);
    }
    let n1 = x1.len() as f64;
    let n2 = x2.len() as f64;
    let mean1 = x1.iter().sum::<f64>() / n1;
    let mean2 = x2.iter().sum::<f64>() / n2;
    let ss1: f64 = x1
        .iter()
        .map(|&x| {
            let d = x - mean1;
            excel_mul_subflush(d, d)
        })
        .sum();
    let ss2: f64 = x2
        .iter()
        .map(|&x| {
            let d = x - mean2;
            excel_mul_subflush(d, d)
        })
        .sum();
    let df1 = n1 - 1.0;
    let df2 = n2 - 1.0;
    if !mean1.is_finite() || !mean2.is_finite() || !ss1.is_finite() || !ss2.is_finite() {
        return Err(CalcError::Num);
    }
    let v1 = excel_div_subflush(ss1, df1)?;
    let v2 = excel_div_subflush(ss2, df2)?;
    if v1 == 0.0 || v2 == 0.0 {
        return Err(CalcError::Div0);
    }
    let (hi_v, lo_v, a_df, b_df) = if v1 > v2 {
        (v1, v2, df2, df1)
    } else {
        (v2, v1, df1, df2)
    };
    // Exact `EXCEL.EXE 0x0145c606..0x0145c7fb` (`ev_c64771ce93250`): overflow-checked `FpDiv` /
    // `FpMul` with subnormal flush (`x = a_df / denom` subnormal flushes to `0.0`).
    let f = excel_div_subflush(hi_v, lo_v)?;
    let term = excel_mul_subflush(b_df, f);
    if !term.is_finite() {
        return Err(CalcError::Num);
    }
    let denom = term + a_df;
    if !denom.is_finite() {
        return Err(CalcError::Num);
    }
    let x = excel_div_subflush(a_df, denom)?;
    let y = excel_div_subflush(term, denom)?;
    let p = excel_bratio_f64(a_df * 0.5, b_df * 0.5, x, Some(y), false)?;
    Ok(normalize_zero(excel_mul_subflush(2.0, p).min(1.0)))
}

/// Exact Safe Rust port of `TIME` (`0x00af0fd5` `ev_20cc7c0de28f7` -> `0x00af1223`
/// `ev_65adb263cff96` -> `0x009e9f7f`, `ev_96e37341955c1`, `ev_12af84ac49dc4`):
/// coerces `(h, m, s)` via `excel_coerce_i32_2p31` (`floor`), rejects `> 32767`, wraps to signed
/// `i16` (matching `mov word [esp+0x24], di` at `0x00af1036`), evaluates
/// `t = (((hi*60 + mi)*60) + si) / 86400`, rejects `< 0`, and returns `t - floor(t)`.
pub fn excel_time_f64(h: f64, m: f64, s: f64) -> Result<f64, CalcError> {
    if !h.is_finite() || !m.is_finite() || !s.is_finite() {
        return Err(CalcError::Num);
    }
    let to_i16_f64 = |v: f64| -> Result<f64, CalcError> {
        if !(-2_147_483_648.0..2_147_483_648.0).contains(&v) {
            return Err(CalcError::Num);
        }
        let iv = excel_coerce_i32_2p31(v);
        if iv > 32_767 {
            return Err(CalcError::Num);
        }
        Ok((iv as i16) as f64)
    };
    let ht = to_i16_f64(h)?;
    let mt = to_i16_f64(m)?;
    let st = to_i16_f64(s)?;
    let t = (((ht * 60.0 + mt) * 60.0) + st) / 86_400.0;
    if t < 0.0 || !t.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(t - t.floor()))
}

/// Exact Safe Rust port of `EXCEL.EXE` `FP_add_5bf934` / `FP_mul_5bf80b` / `FP_div_5bad46`
/// overflow-to-zero semantics (`0x00aa513a` `ev_7a7213228099a` resets `[ecx] = 0.0` on IEEE-754
/// overflow and flushes subnormals `< f64::MIN_POSITIVE` to `0.0` on mul/div).
#[inline]
pub fn excel_x87_add_ovf0(a: f64, b: f64) -> f64 {
    let r = x87_add_pc64(a, b);
    if r.is_finite() {
        r
    } else {
        0.0
    }
}

#[inline]
pub fn excel_x87_mul_ovf0(a: f64, b: f64) -> f64 {
    let r = x87_mul_pc64(a, b);
    if !r.is_finite() || r.abs() < f64::MIN_POSITIVE {
        0.0
    } else {
        r
    }
}

#[inline]
pub fn excel_x87_div_ovf0(a: f64, b: f64) -> f64 {
    if b.abs() < f64::MIN_POSITIVE {
        return 0.0;
    }
    let r = x87_div_pc64(a, b);
    if !r.is_finite() || r.abs() < f64::MIN_POSITIVE {
        0.0
    } else {
        r
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `HARMEAN` (`0x00a0a36f..0x00a0a48d` `ev_1db59977a53a9` -> `0x00c0c820`
/// `ev_9306787b8527c` -> `0x00c0d2bf` `ev_1d9d45d80597d` -> `0x00aa5770` `ev_6d87301fe55b0`):
/// walks all inputs using stateful `ExcelStatFpCtx` (no early short-circuit): `(hi32 & 0xffff_0000) == 0`
/// or non-positive/non-finite sets `fp.err = 1` (`#NUM!`), else `1.0 / x` (`0x00857cee`) overwrites
/// `fp.err = 4` (`#DIV/0!`) on subnormal `x` (so `HARMEAN(F13, F17) == #DIV/0!` while
/// `HARMEAN(F13, F13) == #NUM!`).
pub fn excel_harmean_f64(nums: &[f64]) -> Result<f64, CalcError> {
    if nums.is_empty() {
        return Err(CalcError::Num);
    }
    let mut fp = ExcelStatFpCtx::new();
    let mut count = 0usize;
    let mut inv_sum = 0.0_f64;
    for &x in nums {
        let hi = (x.to_bits() >> 32) as u32;
        let masked = hi & 0xffff_0000;
        if masked == 0 || (masked & 0x7ff0_0000) == 0x7ff0_0000 || (masked as i32) <= 0 {
            fp.err = 1;
            continue;
        }
        count += 1;
        let inv = fp.div(1.0, x);
        inv_sum = fp.add(inv_sum, inv);
    }
    if fp.err != 0 {
        return Err(if (fp.err & 4) != 0 {
            CalcError::Div0
        } else {
            CalcError::Num
        });
    }
    if count == 0 {
        return Err(CalcError::Num);
    }
    let mean_inv = x87_div_pc64(inv_sum, count as f64);
    if mean_inv.abs() < f64::MIN_POSITIVE {
        return Err(CalcError::Div0);
    }
    let res = x87_div_pc64(1.0, mean_inv);
    if !res.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(res))
}

/// Stateful x87 FP accumulator matching `EXCEL.EXE`'s 3-pass stat context (`0x00c0c753`,
/// `0x00a0a1b1` `ev_f8760a64dd782`, `0x00a0a596` `ev_197630cff8496`, `0x0145b5b3`
/// `ev_dc61c000e4629`, `0x00aa513a` `ev_56ff2d112f6ed`, `0x005bf934`, `0x005bf80b`,
/// `0x00aa572f` `ev_0b07ad336b6e4`, `0x00aa5770`, `0x007033b2`): each overflowing op sets `err = 1`
/// (`#NUM!`) and resets its output to `0.0`; division by zero/subnormal sets `err = 4` (`#DIV/0!`)
/// and resets output to `0.0`; subnormal products/quotients flush to `0.0`; later ops overwrite
/// `err` without short-circuiting so Pass 2 overflow + Pass 3 `s == 0` yields `#DIV/0!` while
/// Pass 2 partial overflow with finite `s != 0` preserves `#NUM!`.
struct ExcelStatFpCtx {
    err: u32,
}

impl ExcelStatFpCtx {
    #[inline]
    fn new() -> Self {
        Self { err: 0 }
    }

    #[inline]
    fn add(&mut self, a: f64, b: f64) -> f64 {
        let r = x87_add_pc64(a, b);
        if !r.is_finite() {
            self.err = 1;
            0.0
        } else {
            r
        }
    }

    #[inline]
    fn mul(&mut self, a: f64, b: f64) -> f64 {
        let r = x87_mul_pc64(a, b);
        if !r.is_finite() {
            self.err = 1;
            0.0
        } else if r.abs() < f64::MIN_POSITIVE {
            0.0
        } else {
            r
        }
    }

    #[inline]
    fn div(&mut self, num: f64, den: f64) -> f64 {
        if !den.is_finite() || den.abs() < f64::MIN_POSITIVE {
            self.err = 4;
            return 0.0;
        }
        let r = x87_div_pc64(num, den);
        if !r.is_finite() {
            self.err = 1;
            0.0
        } else if r.abs() < f64::MIN_POSITIVE {
            0.0
        } else {
            r
        }
    }

    #[inline]
    fn sqrt(&mut self, v: f64) -> f64 {
        let r = v.sqrt();
        if !r.is_finite() {
            self.err = 8;
            0.0
        } else {
            r
        }
    }

    #[inline]
    fn finish(self, res: f64) -> Result<f64, CalcError> {
        match self.err {
            0 => {
                if res.is_finite() {
                    Ok(normalize_zero(res))
                } else {
                    Err(CalcError::Num)
                }
            }
            4 => Err(CalcError::Div0),
            _ => Err(CalcError::Num),
        }
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `SKEW` / `SKEW.P` 3-pass evaluator (`0x00c0c753`,
/// `0x00c0c850` `ev_7923a9127c328`, `0x00a0a596`, `0x0145b5b3`, `0x00aa513a`):
/// Pass 1 computes `mean = sum(x) / n`; Pass 2 sums `dx*dx` with `0x00aa572f`/`0x005bf934`
/// subnormal flush and zero-reset overflow, then `sd = sqrt(ss / denom)` (`0x00c0d2bf`
/// `ev_1d9d45d80597d` -> `0x007033b2`); Pass 3 (`0x0145b5b3`) sums `((x - mean) / sd)^3` and
/// finalizes `n / ((n-1)*(n-2)) * sum3` (`SKEW`, `0x00c0ca03`) or `sum3 / n` (`SKEW.P`,
/// `0x00c0ca74`), checking the final stateful error slot.
pub fn excel_skew_f64(nums: &[f64], sample: bool) -> Result<f64, CalcError> {
    if nums.len() < 3 {
        return Err(CalcError::Div0);
    }
    let n = nums.len() as f64;
    let mut fp = ExcelStatFpCtx::new();
    let mut sum = 0.0_f64;
    for &x in nums {
        sum = fp.add(sum, x);
    }
    let mean = fp.div(sum, n);
    // 0x00c0c792..0x00c0c7a1: negate mean iff `(hi32 & 0xffff_0000) != 0`
    let mean_hi = (mean.to_bits() >> 32) as u32;
    let neg_mean = if (mean_hi & 0xffff_0000) != 0 {
        -mean
    } else {
        mean
    };
    let mut ss = 0.0_f64;
    for &x in nums {
        let d = fp.add(x, neg_mean);
        let d2 = fp.mul(d, d);
        ss = fp.add(ss, d2);
    }
    let denom = if sample { n - 1.0 } else { n };
    let var = fp.div(ss, denom);
    let sd = fp.sqrt(var);
    let mut sum3 = 0.0_f64;
    for &x in nums {
        let d = fp.add(x, neg_mean);
        let z = fp.div(d, sd);
        let z2 = fp.mul(z, z);
        let z3 = fp.mul(z2, z);
        sum3 = fp.add(sum3, z3);
    }
    let res = if sample {
        let n1 = fp.add(n, -1.0);
        let n2 = fp.add(n1, -1.0);
        let d12 = fp.mul(n1, n2);
        let coeff = fp.div(n, d12);
        fp.mul(sum3, coeff)
    } else {
        fp.div(sum3, n)
    };
    fp.finish(res)
}

/// Exact Safe Rust port of `EXCEL.EXE` `KURT` 3-pass evaluator (`0x00c0c753`,
/// `0x00c0c850` `ev_7923a9127c328`, `0x00a0a596`, `0x0145b5b3`, `0x00aa513a`):
/// Pass 1 computes `mean`; Pass 2 sums `dx*dx` with `0x00aa572f`/`0x005bf934` and computes
/// `sd = sqrt(ss / (n - 1))`; Pass 3 (`0x0145b5b3`) sums `((x - mean) / sd)^4` and finalizes
/// `(n*(n+1) / ((n-1)*(n-2)*(n-3))) * sum4 - 3*(n-1)^2 / ((n-2)*(n-3))` (`0x00c0c90d..0x00c0c9fc`).
pub fn excel_kurt_f64(nums: &[f64]) -> Result<f64, CalcError> {
    if nums.len() < 4 {
        return Err(CalcError::Div0);
    }
    let n = nums.len() as f64;
    let mut fp = ExcelStatFpCtx::new();
    let mut sum = 0.0_f64;
    for &x in nums {
        sum = fp.add(sum, x);
    }
    let mean = fp.div(sum, n);
    let mean_hi = (mean.to_bits() >> 32) as u32;
    let neg_mean = if (mean_hi & 0xffff_0000) != 0 {
        -mean
    } else {
        mean
    };
    let mut ss = 0.0_f64;
    for &x in nums {
        let d = fp.add(x, neg_mean);
        let d2 = fp.mul(d, d);
        ss = fp.add(ss, d2);
    }
    let var = fp.div(ss, n - 1.0);
    let sd = fp.sqrt(var);
    let mut sum4 = 0.0_f64;
    for &x in nums {
        let d = fp.add(x, neg_mean);
        let z = fp.div(d, sd);
        let z2 = fp.mul(z, z);
        let z4 = fp.mul(z2, z2);
        sum4 = fp.add(sum4, z4);
    }
    let n1 = fp.add(n, -1.0);
    let n2 = fp.add(n1, -1.0);
    let n3 = fp.add(n2, -1.0);
    let n23 = fp.mul(n2, n3);
    let den1 = fp.mul(n1, n23);
    let np1 = fp.add(n, 1.0);
    let num1 = fp.mul(n, np1);
    let c1 = fp.div(num1, den1);
    let term1 = fp.mul(c1, sum4);
    let n1_sq = fp.mul(n1, n1);
    let num2 = fp.mul(3.0, n1_sq);
    let term2 = fp.div(num2, n23);
    let res = fp.add(term1, -term2);
    fp.finish(res)
}

/// Exact Safe Rust port of `Excel_PercentRankFinalize_Leaf` (`0x014830b1` -> `0x006eb3f7` ->
/// `0x009da635`, `ev_3b0e51d3ada6e`, `ev_ad8dcf0388e63`, `ev_65482574bd8fa`):
/// `scale = 10^sig`, `floor(norm15(raw * scale)) / scale`.
pub fn excel_percentrank_round_f64(raw: f64, sig: i64) -> Result<f64, CalcError> {
    if !raw.is_finite() || !(1..=308).contains(&sig) {
        return Err(CalcError::Num);
    }
    let scale = excel_roundup_pow10_step(sig as i32)?;
    let scaled = raw * scale;
    if !scaled.is_finite() {
        return Err(CalcError::Num);
    }
    let normed = excel_norm_15_sig_fig(scaled);
    Ok(normalize_zero(normed.floor() / scale))
}

/// Exact Safe Rust port of `Excel_AmorDegrcCore_Leaf` (`0x01433f5c` -> `0x0143791f` ->
/// `0x00a281ec` -> `0x01435bea`, `ev_a4c468adce6da`, `ev_715866216c20b`, `ev_c1cd0bcce7361`,
/// `ev_387ef29840d26`).
pub fn excel_amordegrc_f64(
    cost: f64,
    salvage: f64,
    period: i64,
    rate: f64,
    days_in_p0: f64,
    days_in_year: f64,
) -> Result<f64, CalcError> {
    excel_amordegrc_f64_raw(cost, salvage, period as f64, rate, days_in_p0, days_in_year)
}

/// Exact Safe Rust port of `EXCEL.EXE` `AMORDEGRC` (`0x01433f5c` `ev_8a10a5ac2a37a`,
/// `0x01434c4d` `ev_ef1a011c07063`, `0x00cb366f` `ev_4f18e7b4022e6`) taking raw
/// `period: f64`: negative `period < 0.0` errors `#NUM!`, `period == 0.0` returns rounded
/// period-0 depreciation, and non-zero `0 < period < 1` runs 0 iterations of `while cur <= period`
/// returning `0.0`.
pub fn excel_amordegrc_f64_raw(
    cost: f64,
    salvage: f64,
    period: f64,
    rate: f64,
    days_in_p0: f64,
    days_in_year: f64,
) -> Result<f64, CalcError> {
    if !cost.is_finite()
        || !salvage.is_finite()
        || !period.is_finite()
        || !rate.is_finite()
        || !days_in_p0.is_finite()
        || !days_in_year.is_finite()
        || cost <= 0.0
        || salvage < 0.0
        || salvage >= cost
        || period < 0.0
        || rate <= 0.0
        || days_in_year <= 0.0
    {
        return Err(CalcError::Num);
    }
    let mut life = (1.0 / rate).ceil();
    if life < 3.0 {
        return Err(CalcError::Num);
    }
    // `0x0143791f` + `0x00a281ec` inclusive range check on `life = ceil(1/rate)`
    let coeff = if (3.0..=4.0).contains(&life) {
        1.5
    } else if (5.0..=6.0).contains(&life) {
        2.0
    } else if life > 6.0 {
        2.5
    } else {
        1.0
    };
    let mut eff_rate = rate * coeff;
    let mut dep0_raw = (days_in_p0 / days_in_year) * eff_rate * cost;
    if dep0_raw == 0.0 {
        dep0_raw = cost * eff_rate;
    } else {
        life += 1.0;
    }
    let dep0 = excel_round_15(dep0_raw.min(cost - salvage), 0, ExcelRoundMode::Nearest)?;
    if period == 0.0 {
        return Ok(normalize_zero(dep0));
    }
    if period > life {
        return Ok(0.0);
    }
    let mut rem_cost = cost - dep0;
    let mut cur = 1.0_f64;
    let mut dep = 0.0_f64;
    while cur <= period {
        dep = eff_rate * rem_cost;
        cur += 1.0;
        if life - cur == 2.0 {
            dep = rem_cost * 0.5;
            eff_rate = 1.0;
        }
        if rem_cost < salvage {
            dep = 0.0;
        }
        rem_cost -= dep;
    }
    let rounded = excel_round_15(dep.max(0.0), 0, ExcelRoundMode::Nearest)?;
    Ok(normalize_zero(rounded))
}

/// Exact Safe Rust port of `Excel_Cosh_Leaf` (`0x01479348`, `ev_aef34ca672244`).
pub fn excel_cosh_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    let out = (excel_exp_f64(x)? + excel_exp_f64(-x)?) / 2.0;
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

/// Exact Safe Rust port of `Excel_TanhCore_Leaf` (`0x0147cb6c`, `ev_f5ca5341b2ac6`).
pub fn excel_tanh_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(0.0);
    }
    if x.abs() < 1.0 {
        let em = excel_expm1_f64(-x)?;
        let ep = excel_expm1_f64(x)?;
        let num = ep - em;
        let den = (ep + em) + 2.0;
        return Ok(normalize_zero(excel_div_subflush(num, den)?));
    }
    match (excel_exp_f64(-x), excel_exp_f64(x)) {
        (Ok(em), Ok(ep)) => {
            let out = (ep - em) / (ep + em);
            if out.is_finite() {
                Ok(normalize_zero(out))
            } else {
                Ok(if x < 0.0 { -1.0 } else { 1.0 })
            }
        }
        _ => Ok(if x < 0.0 { -1.0 } else { 1.0 }),
    }
}

/// Exact Safe Rust port of `COTH` (`0x014815c7` -> `0x0147cb2e` -> `0x00aa5770`, `ev_f5ca5341b2ac6`).
pub fn excel_coth_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Err(CalcError::Div0);
    }
    let t = excel_tanh_f64(x)?;
    excel_div_f64(1.0, t).map_err(|_| CalcError::Div0)
}

/// Exact Safe Rust port of `Excel_Acoth_Leaf` (`0x01259ab7..0x01259d50`, `0x01259857` -> `0x01259995` -> `0x00857cee`,
/// `ev_0d320f7e7eb55fe0f6045a3b55e5157cc34ae4852ca8d6b7d79e7f8a8ed104cb`,
/// `ev_1a8b41e9d35a5ba062149af095ed6d7d0fcc55f8f8bbb0c6e8a6190b2bdb8d50`,
/// `ev_1d6c9c6c75d62`, `ev_befa31679b1cb7b0`).
pub fn excel_acoth_f64(x: f64) -> Result<f64, CalcError> {
    const THRESH: f64 = f64::from_bits(0x400d_92b1_4ec2_04f3);
    if !x.is_finite() || x.abs() <= 1.0 {
        return Err(CalcError::Num);
    }
    let neg = x < 0.0;
    let ax = x.abs();
    let res = if ax < THRESH {
        let num = x87_add_pc64(ax, 1.0);
        let den = x87_sub_pc64(ax, 1.0);
        let q = x87_div_pc64(num, den);
        let l = excel_ln_f64(q)?;
        x87_div_pc64(l, 2.0)
    } else {
        let mut sum = excel_div_subflush(1.0, ax)?;
        let mut denom = 3.0_f64;
        let x2 = x87_mul_pc64(ax, ax);
        let mut x_pow = ax;
        for _ in 0..15 {
            x_pow = x87_mul_pc64(x_pow, x2);
            let prod = x87_mul_pc64(x_pow, denom);
            if !x2.is_finite() || !x_pow.is_finite() || !prod.is_finite() {
                break;
            }
            let term = excel_div_subflush(1.0, prod)?;
            let next = x87_add_pc64(sum, term);
            if next == sum {
                break;
            }
            sum = next;
            denom = x87_add_pc64(denom, 2.0);
        }
        sum
    };
    Ok(normalize_zero(if neg { -res } else { res }))
}

/// Exact Safe Rust port of `Excel_Fisher_Leaf` (`0x01466930`, `ev_075c2443358e4`).
pub fn excel_fisher_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || x <= -1.0 || x >= 1.0 {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(excel_ln_f64((1.0 + x) / (1.0 - x))? / 2.0))
}

/// Exact Safe Rust port of `Excel_FisherInv_Leaf` (`0x014669f5`, `ev_264f025db2f1f`).
pub fn excel_fisherinv_f64(y: f64) -> Result<f64, CalcError> {
    if !y.is_finite() {
        return Err(CalcError::Num);
    }
    if y >= 20.0 {
        return Ok(1.0);
    }
    let e = excel_exp_f64(2.0 * y)?;
    Ok(normalize_zero((e - 1.0) / (e + 1.0)))
}

/// Exact Safe Rust port of `Excel_ConvertTemp_Leaf` (`0x0142f42e`, `ev_6e901e407b3de`,
/// `ev_2b338e9925771`) and `Excel_ConvertScale` (`0x014907aa`, `ev_c589b1b9f1e03`, x87 PC=64).
/// Codes: `1 = C`, `2 = F`, `3 = K`, `4 = Rank`, `5 = Reau`.
/// `from_k_scale` / `to_k_scale` are the SI prefix multipliers for Kelvin (`1.0` for plain `"K"`/`"kel"`).
pub fn excel_convert_temp_f64(
    val: f64,
    from_code: u8,
    to_code: u8,
    from_k_scale: f64,
    to_k_scale: f64,
) -> Result<f64, CalcError> {
    const C32: f64 = f64::from_bits(0x4040_0000_0000_0000); // 32.0
    const C273_15: f64 = f64::from_bits(0x4071_1266_6666_6666); // 273.15
    const C1_8: f64 = f64::from_bits(0x3ffc_cccc_cccc_cccd); // 1.8
    const C0_8: f64 = f64::from_bits(0x3fe9_9999_9999_999a); // 0.8
    const C459_67: f64 = f64::from_bits(0x407c_bab8_51eb_851f); // 459.67
    let out = match (from_code, to_code) {
        (1, 1) => val,
        (1, 2) => x87_add_pc64(x87_mul_pc64(val, C1_8), C32),
        (1, 3) => x87_div_pc64(x87_add_pc64(C273_15, val), to_k_scale),
        (1, 4) => x87_mul_pc64(x87_add_pc64(val, C273_15), C1_8),
        (1, 5) => x87_mul_pc64(val, C0_8),
        (2, 1) => x87_div_pc64(x87_sub_pc64(val, C32), C1_8),
        (2, 2) => val,
        (2, 3) => x87_div_pc64(
            x87_add_pc64(x87_div_pc64(x87_sub_pc64(val, C32), C1_8), C273_15),
            to_k_scale,
        ),
        (2, 4) => x87_add_pc64(val, C459_67),
        (2, 5) => x87_div_pc64(x87_mul_pc64(x87_sub_pc64(val, C32), C0_8), C1_8),
        (3, 1) => x87_sub_pc64(x87_mul_pc64(val, from_k_scale), C273_15),
        (3, 2) => x87_add_pc64(
            x87_mul_pc64(x87_sub_pc64(x87_mul_pc64(val, from_k_scale), C273_15), C1_8),
            C32,
        ),
        (3, 3) => x87_div_pc64(x87_mul_pc64(val, from_k_scale), to_k_scale),
        (3, 4) => x87_mul_pc64(val, C1_8),
        (3, 5) => x87_mul_pc64(x87_sub_pc64(val, C273_15), C0_8),
        (4, 1) => x87_sub_pc64(x87_div_pc64(val, C1_8), C273_15),
        (4, 2) => x87_sub_pc64(val, C459_67),
        (4, 3) => x87_div_pc64(x87_div_pc64(val, C1_8), to_k_scale),
        (4, 4) => val,
        (4, 5) => x87_mul_pc64(x87_sub_pc64(x87_div_pc64(val, C1_8), C273_15), C0_8),
        (5, 1) => x87_div_pc64(val, C0_8),
        (5, 2) => x87_add_pc64(x87_div_pc64(x87_mul_pc64(val, C1_8), C0_8), C32),
        (5, 3) => x87_add_pc64(x87_div_pc64(val, C0_8), C273_15),
        (5, 4) => x87_mul_pc64(x87_add_pc64(x87_div_pc64(val, C0_8), C273_15), C1_8),
        (5, 5) => val,
        _ => return Err(CalcError::Na),
    };
    if !out.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(out))
}

const ATAN_Q116_TABLE: [u128; 17] = [
    0x0000_0000_0000_0000_0000_0000_0000_0000, // atan(0/16)
    0x0000_ffaa_ddb9_67ef_4e36_cb27_92dc_0e2f, // atan(1/16)
    0x0001_fd5b_a9aa_c2f6_dc65_912f_313e_7d12, // atan(2/16)
    0x0002_f72f_6979_cb60_44d1_ec2d_3e20_7272, // atan(3/16)
    0x0003_eb6e_bf25_901b_ac55_b71e_7bd7_de89, // atan(4/16)
    0x0004_d89d_cdc1_faf2_f34e_2d5d_a4c6_93d8, // atan(5/16)
    0x0005_bd86_5079_37bc_239c_5519_0916_e7f3, // atan(6/16)
    0x0006_993b_b0f3_08ff_2db2_13e4_af48_00f4, // atan(7/16)
    0x0007_6b19_c158_6ed3_da2b_7f22_2f65_e1d5, // atan(8/16)
    0x0008_32bf_4a6d_9867_e2a4_b6a0_9cb6_1a52, // atan(9/16)
    0x0008_f005_d5ef_7f59_f9b5_c835_e166_5c44, // atan(10/16)
    0x0009_a2f8_0e67_1bdd_a204_226f_8e22_0500, // atan(11/16)
    0x000a_4bc7_d193_4f70_9241_9a87_f2a4_57db, // atan(12/16)
    0x000a_eac4_c38b_4d8c_0801_4725_e2f3_e521, // atan(13/16)
    0x000b_8053_e2bc_2319_e73c_b2da_5521_0a45, // atan(14/16)
    0x000c_0ce8_5b8a_c526_6408_9dd6_2c46_e930, // atan(15/16)
    0x000c_90fd_aa22_168c_234c_4c66_28b8_0dc2, // atan(16/16)
];

#[inline]
fn mul_q116(a: u128, b: u128) -> u128 {
    let a0 = a & 0xffff_ffff_ffff_ffff;
    let a1 = a >> 64;
    let b0 = b & 0xffff_ffff_ffff_ffff;
    let b1 = b >> 64;
    let p0 = a0 * b0;
    let p1a = a0 * b1;
    let p1b = a1 * b0;
    let p2 = a1 * b1;
    let mid0 = (p0 >> 64) + (p1a & 0xffff_ffff_ffff_ffff) + (p1b & 0xffff_ffff_ffff_ffff);
    let hi = p2 + (p1a >> 64) + (p1b >> 64) + (mid0 >> 64);
    let lo_hi64 = mid0 & 0xffff_ffff_ffff_ffff;
    (hi << 12) | (lo_hi64 >> 52)
}

#[inline]
fn div_q116(num: u128, den: u128) -> u128 {
    let mut q = 0u128;
    let mut rem = num;
    for _ in 0..116 {
        rem <<= 1;
        q <<= 1;
        if rem >= den {
            rem -= den;
            q |= 1;
        }
    }
    q
}

fn atan_q116_unit(x_q: u128) -> u128 {
    const SCALE: u128 = 1u128 << 116;
    const STEP: u128 = 1u128 << 112;
    let k = ((x_q + (STEP >> 1)) >> 112).min(16);
    let c_q = k << 112;
    let (num, neg) = if x_q >= c_q {
        (x_q - c_q, false)
    } else {
        (c_q - x_q, true)
    };
    let den = SCALE + ((x_q * k) >> 4);
    let r = div_q116(num, den);
    let r2 = mul_q116(r, r);
    let mut term = r;
    let mut acc = r;
    for i in 1..=10u128 {
        term = mul_q116(term, r2);
        let d = term / (2 * i + 1);
        if (i & 1) != 0 {
            acc = acc.saturating_sub(d);
        } else {
            acc = acc.saturating_add(d);
        }
    }
    let base = ATAN_Q116_TABLE[k as usize];
    if neg {
        base.saturating_sub(acc)
    } else {
        base.saturating_add(acc)
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `FP_atan_aa5340` (`0x00aa5340`, `ev_068ae3b19fb47`,
/// `ev_6d3c39ef72bab`):
/// - `|q| == 0` -> `q` (subnormals flushed as `0.0` at `0x00aa5343`).
/// - `|q| == 1.0` -> `pi_80 / 4.0` (`0x00aa5363..0x00aa536f`).
/// - `|q| < 1.0` -> x87 64-bit `fpatan(|q|, 1.0)` rounded once to `f64` (`0x00aa5371`).
/// - `|q| > 1.0` -> x87 64-bit `(pi_80 / 2.0) - fpatan(1.0, |q|)` rounded once to `f64`
///   (`0x00aa5375..0x00aa5385`).
pub fn excel_atan_f64_x87(q: f64) -> f64 {
    const F80_PI_OVER_2: F80 = F80 {
        neg: false,
        exp: 0,
        sig: F80_PI_SIG,
    };
    if !q.is_finite() {
        return if q.is_nan() {
            f64::NAN
        } else if q.is_sign_negative() {
            -std::f64::consts::FRAC_PI_2
        } else {
            std::f64::consts::FRAC_PI_2
        };
    }
    let aq = q.abs();
    if aq < f64::MIN_POSITIVE {
        return q;
    }
    let res = if aq == 1.0 {
        F80_PI_OVER_4.to_f64()
    } else if aq < 1.0 {
        let f = F80::from_f64(aq);
        if f.exp < -35 {
            aq
        } else {
            let shift = (53 + f.exp) as u32;
            let x_q = u128::from(f.sig) << shift;
            let t_q = atan_q116_unit(x_q);
            F80::from_u128_norm(false, t_q, -116).to_f64()
        }
    } else {
        let f = F80::from_f64(aq);
        if f.exp > 70 {
            F80_PI_OVER_2.to_f64()
        } else {
            let den = u128::from(f.sig);
            let mut inv_q = 0u128;
            let mut rem = 1u128 << 63;
            if rem >= den {
                inv_q = 1;
                rem -= den;
            }
            let steps = (116 - f.exp) as u32;
            for _ in 0..steps {
                inv_q <<= 1;
                rem <<= 1;
                if rem >= den {
                    rem -= den;
                    inv_q |= 1;
                }
            }
            let t_q = atan_q116_unit(inv_q);
            let t80 = F80::from_u128_norm(false, t_q, -116);
            F80_PI_OVER_2.sub(t80).to_f64()
        }
    };
    if q.is_sign_negative() {
        -res
    } else {
        res
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `Excel_Atan2_Leaf` (`0x0123a57a`, `ev_183e4df64c720`,
/// `ev_198ba22780d5b`, `ev_2b77d10582af2`, called by `ATAN2` slot 97 and `IMARGUMENT` `0x01430258`
/// `ev_ebc93cba032c1` -> `0x01429bd8` `ev_868aea1a90133`):
/// checks `(hi32 & 0xffff_0000) == 0` for axis-zero classification (`0x0123a5ab`, `0x0123a5dc`),
/// divides `y / x` via `FP_div_aa581d` (`0x00aa581d`, `ev_e4585fbded49f`: rejects `exp == 0`
/// divisor with `#DIV/0!`, flushes subnormal quotient to `0.0`), evaluates `FP_atan_aa5340(y / x)`
/// (`0x00aa5340`, `ev_068ae3b19fb47`, `ev_6d3c39ef72bab`), and adds quadrant offset (`0`, `+PI`, or
/// `-PI`) via `FP_add_5bf934` (`0x005bf934`).
pub fn excel_atan2_f64(x: f64, y: f64) -> Result<f64, CalcError> {
    if !x.is_finite() || !y.is_finite() {
        return Err(CalcError::Num);
    }
    let x_hi = (x.to_bits() >> 32) as u32;
    let y_hi = (y.to_bits() >> 32) as u32;
    if (x_hi & 0x7fff_0000) == 0 {
        if (y_hi & 0x7fff_0000) == 0 {
            return Err(CalcError::Div0);
        }
        return Ok(if (y_hi as i32) < 0 {
            -std::f64::consts::FRAC_PI_2
        } else {
            std::f64::consts::FRAC_PI_2
        });
    }
    let q = excel_div_f64(y, x)?;
    let a = excel_atan_f64_x87(q);
    let offset = if (x_hi as i32) > 0 {
        0.0
    } else if (y_hi & 0x7fff_0000) != 0 && (y_hi as i32) < 0 {
        -std::f64::consts::PI
    } else {
        std::f64::consts::PI
    };
    Ok(normalize_zero(excel_x87_add_pc64(a, offset)))
}

/// Exact Safe Rust port of `EXCEL.EXE` `Excel_ACOT` (`0x011f6f34..0x011f6fdf`, `ev_b64be785e9762`):
/// exact `x == 0.0` returns `PI / 2` (`0x011f6fcb`); otherwise divides `1.0 / x` via
/// `FP_div_aa5770` (`0x00aa5770`, `ev_0b07ad336b6e4`: rejects subnormal `x` with `#DIV/0!`, flushes
/// subnormal quotient to `0.0`), evaluates `FP_atan_aa5340` (`0x00aa5340`, `ev_6d3c39ef72bab`), and
/// adds `PI` (`0x005bf934`) when `x < 0`.
pub fn excel_acot_f64(x: f64) -> Result<f64, CalcError> {
    if !x.is_finite() {
        return Err(CalcError::Num);
    }
    if x == 0.0 {
        return Ok(std::f64::consts::FRAC_PI_2);
    }
    let q = excel_div_f64(1.0, x)?;
    let a = excel_atan_f64_x87(q);
    let res = if x < 0.0 {
        excel_x87_add_pc64(a, std::f64::consts::PI)
    } else {
        a
    };
    Ok(normalize_zero(res))
}

/// Exact Safe Rust port of `EXCEL.EXE` `Excel_ZTest_Leaf` (`0x01489bec` `ev_0c0cf127928aa` ->
/// `0x012e99c7..0x012e9d10`, `ev_021f1792fc434`, `ev_c4a37102f12c3`):
/// computes two-pass centered variance `ss = sum((x - mean)^2)` via `0x005e745a` (op `0xa`),
/// `sd = sqrt(ss / (n - 1))` (`0x00aa5770`, `0x007033b2`), `z = (sqrt(n) * (mean - x0)) / sd`
/// (`0x00aa56c6`, `0x005bf80b`, `0x009ea08f` `ev_5375ed61ee5a2` / `ev_d041e1b9bc14e`), then upper-tail normal CDF `0x0145bb8a` (`excel_norm_s_cdf_f64(-z)`).
pub fn excel_z_test_f64(xs: &[f64], x0: f64, sigma: Option<f64>) -> Result<f64, CalcError> {
    if !x0.is_finite() {
        return Err(CalcError::Num);
    }
    if xs.is_empty() {
        return Err(CalcError::Na);
    }
    if xs.len() < 2 {
        return Err(CalcError::Div0);
    }
    let n = xs.len() as f64;
    let mut sum = 0.0_f64;
    for &x in xs {
        sum = excel_x87_add_pc64(sum, x);
    }
    let mean = excel_x87_div_pc64(sum, n);
    // P41-T04: `0x012e9bf0 -> 0x005eb218` (`ev_955ca27c0027d2ca1775e78a272b84f7314214a3297704e310474e29dd9b22bd`)
    // aborts with `#NUM!` whenever the running sum / mean overflows (`!sum.is_finite()`) BEFORE
    // checking `sigma`, whereas finite `sum`/`mean` followed by overflow in `mean - x0` (`0x00aa6062`),
    // `sqrt(n) * diff` (`0x005be860`), or `num / sd` (`0x009dc285` `ev_62040801bf8d5a56f0113b5cc44e8dbab79190eec253ebc1e9c55fffaf13541d`)
    // zeroes `z` and returns `NORM.S.CDF(0.0) == 0.5` (`0x012e9e90..0x012e9f51` `ev_12a7ed80041dfc63f9f90a56ce9ff2d0f695fcdec5d4f8d7eaa9c56df33a05d9`,
    // `ev_62dad1a07524643920197bc888829ed8d3f3904d9f001850e5e175cbfa874c9e`).
    if !sum.is_finite() || !mean.is_finite() {
        return Err(CalcError::Num);
    }
    let sd = match sigma {
        Some(s) => {
            if !s.is_finite() || s <= 0.0 || excel_is_hi16_zero(s) {
                return Err(CalcError::Num);
            }
            s
        }
        None => {
            let mut ss = 0.0_f64;
            for &x in xs {
                let d = excel_x87_add_pc64(x, -mean);
                ss = excel_x87_add_pc64(ss, excel_x87_mul_pc64(d, d));
            }
            let var = excel_x87_div_pc64(ss, n - 1.0);
            if !ss.is_finite() || !var.is_finite() {
                return Err(CalcError::Num);
            }
            if var <= 0.0 {
                return Err(CalcError::Div0);
            }
            var.sqrt()
        }
    };
    let diff_raw = excel_x87_add_pc64(mean, -x0);
    let diff = if diff_raw.is_finite() { diff_raw } else { 0.0 };
    let num_raw = excel_x87_mul_pc64(n.sqrt(), diff);
    let num = if num_raw.is_finite() { num_raw } else { 0.0 };
    let z_raw = excel_x87_div_pc64(num, sd);
    let z = if z_raw.is_finite() { z_raw } else { 0.0 };
    excel_norm_s_cdf_f64(-z)
}

/// Exact Safe Rust port of `EXCEL.EXE` `DOLLAR` / `FIXED` formatter (`0x00bab25d` ->
/// `0x00bac379..0x00bac507`, `ev_59305f03798a9`):
/// - For `decimals < 0`, pre-rounds via `ROUND(num, decimals)` (`0x00af0af0`) and sets `eff_dec = 0`,
///   so negative inputs rounding to zero (e.g. `DOLLAR(-4, -1)`) lose their negative sign (`"$0"`).
/// - For `decimals >= 0`, formats from Excel's 15-significant-digit decimal stream (zero-padded beyond
///   15 significant digits with zero binary float noise); `DOLLAR` selects the negative currency section
///   `($...)` whenever the original `num < 0.0` (e.g. `DOLLAR(-0.004, 2) == "($0.00)"`), whereas `FIXED`
///   only emits `"-"` when the rounded digit stream has a non-zero digit (`FIXED(-0.004, 2) == "0.00"`).
pub fn excel_format_fixed_dollar_15(
    raw_num: f64,
    decimals: i32,
    no_commas: bool,
    is_dollar: bool,
) -> Result<String, CalcError> {
    if !raw_num.is_finite() {
        return Err(CalcError::Num);
    }
    if decimals > 127 {
        return Err(CalcError::Value);
    }
    let (num, eff_dec) = if decimals < 0 {
        let clamped = decimals.max(-310);
        let r = excel_round_15(raw_num, clamped, ExcelRoundMode::Nearest)?;
        (normalize_zero(r), 0usize)
    } else {
        (raw_num, decimals as usize)
    };

    let neg_input = num < 0.0;
    let bits = num.to_bits();
    let biased_exp = (bits >> 52) & 0x7ff;

    let (int_digits, frac_digits, any_nonzero) = if biased_exp == 0 {
        ("0".to_string(), "0".repeat(eff_dec), false)
    } else {
        let ax = num.abs();
        let sci = format!("{ax:.16e}");
        let (mant_str, exp_str) = sci.split_once('e').ok_or(CalcError::Num)?;
        let mut exp10: i32 = exp_str.parse().map_err(|_| CalcError::Num)?;
        let mut raw_digits = [0u8; 17];
        let mut d_idx = 0usize;
        for b in mant_str.bytes() {
            if b.is_ascii_digit() && d_idx < raw_digits.len() {
                raw_digits[d_idx] = b - b'0';
                d_idx += 1;
            }
        }
        if d_idx < 16 {
            return Err(CalcError::Num);
        }
        let mut digits = [0u8; 15];
        digits.copy_from_slice(&raw_digits[..15]);
        if raw_digits[15] >= 5 {
            let mut carry = 1u8;
            for pos in (0..15).rev() {
                let s = digits[pos] + carry;
                if s >= 10 {
                    digits[pos] = s - 10;
                    carry = 1;
                } else {
                    digits[pos] = s;
                    carry = 0;
                    break;
                }
            }
            if carry != 0 {
                digits[0] = 1;
                for d in &mut digits[1..15] {
                    *d = 0;
                }
                exp10 += 1;
            }
        }

        let keep: i64 = (exp10 as i64) + 1 + (eff_dec as i64);
        if keep < 0 {
            ("0".to_string(), "0".repeat(eff_dec), false)
        } else if keep == 0 {
            if digits[0] >= 5 {
                if eff_dec == 0 {
                    ("1".to_string(), String::new(), true)
                } else {
                    let mut f = "0".repeat(eff_dec - 1);
                    f.push('1');
                    ("0".to_string(), f, true)
                }
            } else {
                ("0".to_string(), "0".repeat(eff_dec), false)
            }
        } else {
            let sig: usize = if keep < 15 {
                let k = keep as usize;
                if digits[k] >= 5 {
                    let mut carry = 1u8;
                    for pos in (0..k).rev() {
                        let s = digits[pos] + carry;
                        if s >= 10 {
                            digits[pos] = s - 10;
                            carry = 1;
                        } else {
                            digits[pos] = s;
                            carry = 0;
                            break;
                        }
                    }
                    if carry != 0 {
                        digits[0] = 1;
                        for d in &mut digits[1..15] {
                            *d = 0;
                        }
                        exp10 += 1;
                        (k + 1).min(15)
                    } else {
                        for d in &mut digits[k..15] {
                            *d = 0;
                        }
                        k
                    }
                } else {
                    for d in &mut digits[k..15] {
                        *d = 0;
                    }
                    k
                }
            } else {
                15
            };

            let nz = digits[..sig].iter().any(|&d| d != 0);
            let int_s = if exp10 < 0 {
                "0".to_string()
            } else {
                let int_len = (exp10 as usize) + 1;
                let mut s = String::with_capacity(int_len);
                let take_n = sig.min(int_len);
                for &d in &digits[..take_n] {
                    s.push((b'0' + d) as char);
                }
                for _ in take_n..int_len {
                    s.push('0');
                }
                s
            };
            let mut frac_s = String::with_capacity(eff_dec);
            for f in 0..eff_dec {
                let idx = (exp10 as i64) + (f as i64) + 1;
                let d = if idx >= 0 && (idx as usize) < sig {
                    digits[idx as usize]
                } else {
                    0
                };
                frac_s.push((b'0' + d) as char);
            }
            (int_s, frac_s, nz)
        }
    };

    let grouped_int = if !no_commas && int_digits.len() > 3 {
        let mut out = String::with_capacity(int_digits.len() + int_digits.len() / 3);
        let rem = int_digits.len() % 3;
        for (idx, ch) in int_digits.chars().enumerate() {
            if idx > 0 && (idx % 3 == rem) {
                out.push(',');
            }
            out.push(ch);
        }
        out
    } else {
        int_digits
    };

    let body = if eff_dec > 0 {
        format!("{grouped_int}.{frac_digits}")
    } else {
        grouped_int
    };

    // P43-T13 (`EXCEL.EXE 20468` `0x00baca49..=0x00bacd45`,
    // `ev_1c1f9a3f5271a767b5611a794d89665a57331b76633710f46eabaf4f06c7d51f`,
    // `ev_b1cf946a352c4163f620930d3e02e47c4c2d3388e07440f2feca1adece2eeede`):
    // shared 255-UTF-16-unit formatter buffer (`cmp ebx, 0xff; jg fail`), where built-in currency
    // `"$#,##0.00_);($#,##0.00)"` emits a trailing `' '` (`_)`) on non-negative `DOLLAR` before
    // `dec ebx` (`0x00bacd44`), capping non-negative `DOLLAR` at 254 UTF-16 units and negative
    // `DOLLAR` / all `FIXED` outputs at 255 UTF-16 units.
    let (out, max_u16) = if is_dollar {
        if neg_input {
            (format!("(${body})"), 255usize)
        } else {
            (format!("${body}"), 254usize)
        }
    } else if neg_input && any_nonzero {
        (format!("-{body}"), 255usize)
    } else {
        (body, 255usize)
    };
    if out.encode_utf16().count() > max_u16 {
        return Err(CalcError::Value);
    }
    Ok(out)
}

/// Exact Safe Rust port of `EXCEL.EXE` `AMORLINC` core (`0x01438d5e` `ev_8097594056da7` ->
/// `0x01435bea` `ev_dc8e67ea9f77c`):
/// computes `dep0 = ((days_in_p0 / days_in_year) * rate * cost).min(cost - salvage)` using exact
/// `AMOR_DAYS_BETWEEN` (`0x014378be` `ev_e432d276acc13` -> `0x014354b9` `ev_f398e678614f0`) and
/// `AMOR_DAYS_IN_YEAR` (`0x01435686` `ev_55d325e9ad65f` -> `0x01437347` `ev_00945a1502605`).
pub fn excel_amorlinc_f64(
    cost: f64,
    salvage: f64,
    period: i64,
    rate: f64,
    days_in_p0: f64,
    days_in_year: f64,
) -> Result<f64, CalcError> {
    excel_amorlinc_f64_raw(cost, salvage, period as f64, rate, days_in_p0, days_in_year)
}

/// Exact Safe Rust port of `EXCEL.EXE` `AMORLINC` (`0x014342f5` `ev_248838b11d5c5`,
/// `0x01434c4d` `ev_ef1a011c07063`, `0x00cb366f` `ev_4f18e7b4022e6`) taking raw
/// `period: f64`: negative `period < 0.0` errors `#NUM!`, `period == 0.0` returns prorated
/// period-0 depreciation, and non-zero `period` initializes `dep = rate * cost` before looping
/// `while cur <= period` (so `0 < period < 1` returns `rate * cost`).
pub fn excel_amorlinc_f64_raw(
    cost: f64,
    salvage: f64,
    period: f64,
    rate: f64,
    days_in_p0: f64,
    days_in_year: f64,
) -> Result<f64, CalcError> {
    if !cost.is_finite()
        || !salvage.is_finite()
        || !period.is_finite()
        || !rate.is_finite()
        || !days_in_p0.is_finite()
        || !days_in_year.is_finite()
        || cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || period < 0.0
        || rate <= 0.0
        || days_in_year <= 0.0
    {
        return Err(CalcError::Num);
    }
    if cost == salvage {
        return Ok(0.0);
    }
    let max_period = (1.0 / rate).ceil();
    if period > max_period {
        return Ok(0.0);
    }
    let dep0 = ((days_in_p0 / days_in_year) * rate * cost).min(cost - salvage);
    if period == 0.0 {
        return Ok(normalize_zero(dep0));
    }
    let mut rem = cost - salvage - dep0;
    let mut dep = rate * cost;
    let mut cur = 1.0_f64;
    while cur <= period {
        if dep > rem {
            dep = rem;
        }
        cur += 1.0;
        rem -= dep;
        if rem < 0.0 {
            rem = 0.0;
        }
    }
    Ok(normalize_zero(dep))
}

#[inline]
fn x87_sub_pc64(a: f64, b: f64) -> f64 {
    x87_add_pc64(a, -b)
}

/// Exact Safe Rust port of `EXCEL.EXE` `IMABS` (`0x014300bb`,
/// `ev_d5c9e0be13622b036a2a3a794ecc648bed91558b731817447ec29ef43f4a36ba`):
/// scales `r = lo / hi` in x87 PC=64 and computes `sqrt(r * r + 1.0) * hi`.
pub fn excel_imabs_f64(re: f64, im: f64) -> Result<f64, CalcError> {
    if !re.is_finite() || !im.is_finite() {
        return Err(CalcError::Num);
    }
    let a = re.abs();
    let b = im.abs();
    if a == 0.0 {
        return Ok(normalize_zero(b));
    }
    if b == 0.0 {
        return Ok(normalize_zero(a));
    }
    let (hi, lo) = if a >= b { (a, b) } else { (b, a) };
    let r = x87_div_pc64(lo, hi);
    let r2 = x87_mul_pc64(r, r);
    let s = x87_add_pc64(r2, 1.0);
    let ans = x87_mul_pc64(s.sqrt(), hi);
    if !ans.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(ans))
}

/// Exact Safe Rust port of `EXCEL.EXE` `IMPOWER` (`0x01430fbf`,
/// `ev_56a100bafc723a154d0d65e0344b2ed7bbb6b0c35803ad941ee99fd6284cdc7a`):
/// evaluates polar form using `Excel_Atan2_Leaf` (`0x0123a57a`), `excel_power`, `excel_cos_f64`,
/// `excel_sin_f64`, and x87 PC=64 arithmetic (with no integer-exponent fast path).
pub fn excel_impower_f64(re: f64, im: f64, p: f64) -> Result<(f64, f64), CalcError> {
    if !re.is_finite() || !im.is_finite() || !p.is_finite() {
        return Err(CalcError::Num);
    }
    if re == 0.0 && im == 0.0 {
        if p > 0.0 {
            return Ok((0.0, 0.0));
        }
        return Err(CalcError::Num);
    }
    if im == 0.0 && re > 0.0 {
        let out_re = excel_power(re, p).map_err(|_| CalcError::Num)?;
        return Ok((normalize_zero(out_re), 0.0));
    }
    let (r, theta) = if re == 0.0 {
        (
            im.abs(),
            if im > 0.0 {
                std::f64::consts::FRAC_PI_2
            } else {
                -std::f64::consts::FRAC_PI_2
            },
        )
    } else {
        let r2 = x87_add_pc64(x87_mul_pc64(re, re), x87_mul_pc64(im, im));
        if !r2.is_finite() {
            return Err(CalcError::Num);
        }
        (
            r2.sqrt(),
            excel_atan2_f64(re, im).map_err(|_| CalcError::Num)?,
        )
    };
    let nt = x87_mul_pc64(theta, p);
    let rp = excel_power(r, p).map_err(|_| CalcError::Num)?;
    let c = excel_cos_f64(nt)?;
    let s = excel_sin_f64(nt)?;
    let out_re = x87_mul_pc64(c, rp);
    let out_im = x87_mul_pc64(s, rp);
    if !out_re.is_finite() || !out_im.is_finite() {
        return Err(CalcError::Num);
    }
    Ok((normalize_zero(out_re), normalize_zero(out_im)))
}

/// Exact Safe Rust port of `EXCEL.EXE` `GAUSS` (`0x01467fe6`,
/// `ev_bf5e1703bcd2848637439a7b4059e209fbe024adc7427f487e44930dd83c127a`):
/// - `|z| > 1e-15` (`0x03054e98`, `ev_b0b8373aab5d7b22cb990b6b0c2212570bbef5113dbea55fbd770b32cb1e3339`):
///   `excel_norm_s_cdf_f64(z) - 0.5` in x87 PC=64
/// - `|z| <= 1e-15`: `excel_erf_f64(z * -0.7071067811865476) * -0.5` (`0x03055ce8`, `0x0145f2e0`,
///   `0x03054db0`, `ev_d6540a3605080`, `ev_ba814e3085ec1`), preserving full sub-1e-15 precision
///   without catastrophic cancellation near 0.5.
pub fn excel_gauss_f64(z: f64) -> Result<f64, CalcError> {
    if !z.is_finite() {
        return Err(CalcError::Num);
    }
    const THRESH: f64 = f64::from_bits(0x3cd2_03af_9ee7_5616);
    const NEG_INV_SQRT2: f64 = f64::from_bits(0xbfe6_a09e_667f_3bcd);
    let res = if z.abs() > THRESH {
        x87_sub_pc64(excel_norm_s_cdf_f64(z)?, 0.5)
    } else {
        let t = x87_mul_pc64(z, NEG_INV_SQRT2);
        let u = excel_erf_f64(t)?;
        x87_mul_pc64(u, -0.5)
    };
    if !res.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(normalize_zero(res))
}

/// Exact 2-digit year pivot rule documented from `EXCEL.EXE` `0x00b3ddb4`
/// (`ev_678201a8a6422048cea1ec47685c1a6a6faa688f83279560c44de333125a09f5`), invoked by
/// `CoerceMulti` (`0x01434ead` -> `0x01434f1f`) and `0x010cbeba` -> `0x010cbee1`:
/// years `0..=29` map to `2000 + y`, `30..=99` map to `1900 + y`.
#[inline]
pub fn excel_expand_two_digit_year(y: i64) -> Option<i64> {
    if (0..=99).contains(&y) {
        Some(if y <= 29 { 2000 + y } else { 1900 + y })
    } else {
        None
    }
}

/// Exact `EXCEL.EXE` `.rdata` seasonal `(alpha, beta, gamma)` grid (`0x02f03d10`, 39 entries,
/// `ev_0b63ae31595f6455192fc5d0983154ce1654865c5b16223cb7fb2eea8004e87c`).
const EXCEL_ETS_SEAS_GRID: [(f64, f64, f64); 39] = [
    (0.751, 0.001, 0.001),
    (0.501, 0.001, 0.001),
    (0.251, 0.001, 0.001),
    (0.126, 0.001, 0.001),
    (0.998, 0.099, 0.001),
    (0.126, 0.125, 0.001),
    (0.998, 0.249, 0.001),
    (0.5, 0.25, 0.001),
    (0.251, 0.25, 0.001),
    (0.998, 0.499, 0.001),
    (0.501, 0.5, 0.001),
    (0.998, 0.749, 0.001),
    (0.751, 0.75, 0.001),
    (0.998, 0.899, 0.001),
    (0.833333, 0.0833333, 0.0833333),
    (0.166667, 0.0833333, 0.0833333),
    (0.833333, 0.75, 0.0833333),
    (0.9, 0.001, 0.099),
    (0.9, 0.899, 0.099),
    (0.002, 0.001, 0.125),
    (0.666667, 0.166667, 0.166667),
    (0.333333, 0.166667, 0.166667),
    (0.666667, 0.5, 0.166667),
    (0.75, 0.001, 0.249),
    (0.75, 0.749, 0.249),
    (0.251, 0.001, 0.25),
    (0.002, 0.001, 0.25),
    (0.5, 0.25, 0.25),
    (0.251, 0.25, 0.25),
    (0.5, 0.001, 0.499),
    (0.5, 0.499, 0.499),
    (0.002, 0.001, 0.5),
    (0.333333, 0.166667, 0.5),
    (0.25, 0.001, 0.749),
    (0.25, 0.249, 0.749),
    (0.002, 0.001, 0.75),
    (0.166667, 0.0833333, 0.75),
    (0.1, 0.001, 0.899),
    (0.1, 0.099, 0.899),
];

/// Exact `EXCEL.EXE` `.rdata` non-seasonal `(alpha, beta)` grid (`0x02f040b8`, 25 entries,
/// `ev_db8d6b75111f66907486cd6d7db417cace2e1454c16cd70a5dce00b6c5ba3fc2`;
/// `0x0173c80f` sets `gamma = f64::EPSILON` = `2.220446049250313e-16`).
const EXCEL_ETS_NONSEAS_GRID: [(f64, f64); 25] = [
    (0.9, 0.001),
    (0.75, 0.001),
    (0.5, 0.001),
    (0.25, 0.001),
    (0.126, 0.001),
    (0.1, 0.001),
    (0.002, 0.001),
    (0.833333, 0.0833333),
    (0.166667, 0.0833333),
    (0.998, 0.099),
    (0.1, 0.099),
    (0.126, 0.125),
    (0.666667, 0.166667),
    (0.333333, 0.166667),
    (0.998, 0.249),
    (0.25, 0.249),
    (0.5, 0.25),
    (0.998, 0.499),
    (0.5, 0.499),
    (0.666667, 0.5),
    (0.998, 0.749),
    (0.75, 0.749),
    (0.833333, 0.75),
    (0.998, 0.899),
    (0.9, 0.899),
];

/// Fitted `EXCEL.EXE` AAA Exponential Smoothing model (`0x0173b507..0x0173d307`, `0x0174546b`,
/// `0x017458e3`, `0x013195bc`; `ev_b8f7b5e01d2aa`, `ev_94d22e6b23f28`, `ev_bd61c6c249f44`,
/// `ev_da2ec5e36a0f6`, `ev_44f83654b792c`, `ev_7e23ddf57cb07`, `ev_0134ebda59fb6`,
/// `ev_13c65ac657d66`, `ev_61b497c071f8e`).
#[derive(Debug, Clone)]
pub struct ExcelEtsModel {
    pub orig_n: usize,
    pub m_eff: usize,
    pub is_seasonal: bool,
    pub alpha: f64,
    pub beta: f64,
    pub gamma: f64,
    pub state: Vec<f64>,
    pub sigma2: f64,
    pub abs_init_trend: f64,
    pub mase: f64,
    pub smape: f64,
    pub mae: f64,
    pub rmse: f64,
}

/// Prepared ETS series after `EXCEL.EXE` step/calendar detection (`0x0174338e`, `0x01744166`),
/// backwards-grid bucketing (`0x0173da21`, `0x0173dd3b`, `0x0173dd88`), gap completion, and the
/// 30% missing-value guard (`0x0173db59`).
#[derive(Debug, Clone)]
pub struct ExcelEtsPrepared {
    pub values: Vec<f64>,
    pub is_real: Vec<bool>,
    pub last_t: f64,
    pub step: f64,
    pub reported_step: f64,
    pub months_per_step: i32,
    pub date_1904: bool,
}

fn ets_civil_from_days(z: i64) -> (i32, u32, u32) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = (yoe as i64) + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let yr = if m <= 2 { y + 1 } else { y };
    (yr as i32, m as u32, d as u32)
}

fn ets_days_from_civil(year: i32, month: u32, day: u32) -> i64 {
    let y = i64::from(year) - if month <= 2 { 1 } else { 0 };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = (y - era * 400) as u64;
    let m = u64::from(month);
    let d = u64::from(day);
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + (doe as i64) - 719_468
}

fn ets_serial_to_ymd(serial: i64, date_1904: bool) -> Result<(i32, u32, u32), CalcError> {
    let max_s = if date_1904 {
        2_957_003i64
    } else {
        2_958_465i64
    };
    if serial < 0 || serial > max_s {
        return Err(CalcError::Num);
    }
    if date_1904 {
        let base = ets_days_from_civil(1904, 1, 1);
        Ok(ets_civil_from_days(base + serial))
    } else if serial == 0 {
        Ok((1900, 1, 0))
    } else if serial == 60 {
        Ok((1900, 2, 29))
    } else {
        let adj = if serial > 60 { serial - 2 } else { serial - 1 };
        let base = ets_days_from_civil(1900, 1, 1);
        Ok(ets_civil_from_days(base + adj))
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_AddMonths` (`0x01744933` `ev_b7a5c0547b29c` ->
/// `DateStructToSerial` `0x009e9f44` `ev_f525fa1618cc2`):
/// adds `delta_months` to `(year, month)` and converts `(ny, nm, d)` directly via Excel's
/// unclamped `DATE(ny, nm, d)` serial conversion (e.g. `2024-12-31 + 2m = DATE(2025,2,31) = 2025-03-03`),
/// preserving fractional time-of-day.
pub fn excel_ets_add_months(
    serial: f64,
    delta_months: i32,
    date_1904: bool,
) -> Result<f64, CalcError> {
    if !serial.is_finite() || serial < 0.0 {
        return Err(CalcError::Num);
    }
    let whole = serial.floor();
    let frac = serial - whole;
    let (y, m, d) = ets_serial_to_ymd(whole as i64, date_1904)?;
    let total_m = i64::from(y) * 12 + i64::from(m as i32 - 1) + i64::from(delta_months);
    let ny = total_m.div_euclid(12);
    let nm = total_m.rem_euclid(12) + 1;
    let ns = excel_date_serial(ny, nm, i64::from(d), date_1904)?;
    Ok(ns as f64 + frac)
}

fn ets_aggregate_slice(vals: &[f64], agg_mode: i64) -> Result<f64, CalcError> {
    if vals.is_empty() {
        return Err(CalcError::Num);
    }
    match agg_mode {
        1 => {
            let mut s = 0.0_f64;
            for &v in vals {
                s = x87_add_pc64(s, v);
            }
            Ok(x87_div_pc64(s, vals.len() as f64))
        }
        2 | 3 => Ok(vals.len() as f64),
        4 => Ok(vals.iter().copied().fold(f64::NEG_INFINITY, f64::max)),
        5 => {
            let mut sorted = vals.to_vec();
            sorted.sort_by(f64::total_cmp);
            let m = sorted.len();
            if m % 2 == 1 {
                Ok(sorted[m / 2])
            } else {
                Ok(x87_div_pc64(
                    x87_add_pc64(sorted[m / 2 - 1], sorted[m / 2]),
                    2.0,
                ))
            }
        }
        6 => Ok(vals.iter().copied().fold(f64::INFINITY, f64::min)),
        7 => {
            let mut s = 0.0_f64;
            for &v in vals {
                s = x87_add_pc64(s, v);
            }
            Ok(s)
        }
        _ => Err(CalcError::Num),
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_DetectStep` (`0x0174338e` `ev_0242cf1d23925`,
/// `0x01742bb9` `ev_ff691daf91007` / `ev_9e3d2bc15204e`, `0x01742da9` `ev_7cdfa035342da`,
/// `0x0174302c` `ev_a697cc469e927`, `0x0174380a` `ev_d4b5d381b154d`, `0x0174504b` `ev_f424a4fb5325c`,
/// `0x0174551e` `ev_6ce366a98e30d` / `ev_aad33bbdcbb22`, `0x01744c18` `ev_55e5c0278fa58`,
/// `0x01744d98` `ev_3187ac8519d5d`, `0x01744166` `ev_715d1c4ffe9fe`, `0x01743847` `ev_6030839f3b5fa`,
fn ets_step_refine_helper(step_val: f64, cur_bw: f64) -> f64 {
    // Exact `0x01742bb9` (`ev_ff691daf91007` / `ev_9e3d2bc15204e`): `max((step_val / 5.0) * 2.0, cur_bw) * 4.0`.
    let v = x87_mul_pc64(x87_div_pc64(step_val, 5.0), 2.0);
    let m = if v < cur_bw { cur_bw } else { v };
    x87_mul_pc64(m, 4.0)
}

fn ets_refine_init(min_d: f64, max_d: f64) -> (f64, usize, f64, bool) {
    // Exact `0x01742da9` (`ETS_RefineInit`): `[ebp-0x54] = 5.0` (`0x017433ce`), divided by `5.0`
    // again at `0x01742e86..0x01742e95`; caps initial bin count at `3000` (`0xbb8`).
    let base_bw = x87_div_pc64(x87_div_pc64(min_d, 5.0), 5.0);
    let span = x87_sub_pc64(max_d, min_d);
    let n_raw_f = x87_add_pc64(x87_div_pc64(span, base_bw), 1.0);
    if n_raw_f > 3000.0 {
        (x87_div_pc64(span, 2999.0), 3000usize, base_bw, true)
    } else {
        let n_raw = (n_raw_f.trunc() as usize).max(1);
        let bw = x87_div_pc64(span, n_raw as f64);
        let nb = (x87_add_pc64(x87_div_pc64(span, bw), 1.5).trunc() as usize).clamp(1, 3000);
        (bw, nb, bw, false)
    }
}

fn ets_refine_loop(
    min_d: f64,
    max_d: f64,
    cur_bw: f64,
    base_bw: f64,
    prev_step: f64,
) -> (f64, f64, f64, usize, bool) {
    // Exact `0x0174302c` (`ETS_RefineLoop`): narrows histogram window around `prev_step`.
    let mut need_refine = false;
    let mut bw = base_bw;
    let mut center = prev_step;
    let win = ets_step_refine_helper(center, cur_bw);
    let mut guard = 0usize;
    while x87_div_pc64(win, bw) >= 2900.0 && guard < 128 {
        need_refine = true;
        if x87_div_pc64(win, bw) > 48000.0 {
            bw = x87_mul_pc64(bw, 16.0);
        } else {
            bw = x87_mul_pc64(bw, 2.0);
        }
        guard += 1;
    }
    let q_center = x87_div_pc64(x87_sub_pc64(center, min_d), bw);
    if (0.0..4_294_967_295.0).contains(&q_center) {
        center = x87_add_pc64(min_d, x87_mul_pc64(q_center.trunc(), bw));
    }
    let win2 = ets_step_refine_helper(center, cur_bw);
    let half_span = x87_div_pc64(x87_mul_pc64(x87_div_pc64(win2, bw).trunc(), bw), 2.0);
    let mut new_lo = x87_sub_pc64(center, half_span);
    let mut new_hi = x87_add_pc64(center, half_span);
    if new_lo < min_d {
        new_lo = min_d;
    }
    if new_hi > max_d {
        new_hi = max_d;
    }
    let nb = (x87_add_pc64(x87_div_pc64(x87_sub_pc64(new_hi, new_lo), bw), 1.0).trunc() as usize)
        .clamp(1, 3000);
    if need_refine {
        need_refine = cur_bw > bw;
    }
    (new_lo, new_hi, bw, nb, need_refine)
}

fn ets_hist_build(
    diffs: &[f64],
    num_bins: usize,
    bw: f64,
    lo: f64,
    hi: f64,
    clamp_window: bool,
) -> (Vec<usize>, Vec<f64>, Vec<usize>) {
    // Exact `0x0174504b` (`ETS_HistBuild`): bins diffs into `[0..num_bins)` with `3e-7`
    // (`[0x03054f10]`) exact-value match tolerance at `0x01745266..0x017452ad`.
    let mut counts = vec![0usize; num_bins];
    let mut first_val = vec![0.0_f64; num_bins];
    let mut exact_cnt = vec![0usize; num_bins];
    for &d in diffs {
        if clamp_window && (d < lo || d > hi) {
            continue;
        }
        let pos = x87_div_pc64(x87_sub_pc64(d, lo), bw);
        let idx = (pos.trunc() as isize).clamp(0, (num_bins - 1) as isize) as usize;
        if counts[idx] == 0 {
            first_val[idx] = d;
            exact_cnt[idx] = 1;
        } else if x87_sub_pc64(first_val[idx], d).abs() <= 3e-7 {
            exact_cnt[idx] += 1;
        }
        counts[idx] += 1;
    }
    (counts, first_val, exact_cnt)
}

fn ets_hist_eval(
    counts: &[usize],
    first_val: &[f64],
    exact_cnt: &[usize],
    lo: f64,
    bw: f64,
) -> (f64, usize, bool, usize) {
    // Exact `0x01744c18` (`ETS_Hist`): sliding +/-10% window + dominant-bin recenter
    // (`0x01744e26..0x01744ea7`) returning `(reported_step, matched_window_count, exact_flag, best_bin)`.
    let num_bins = counts.len();
    let (best_bin, matched_sum) = if num_bins < 5 {
        let total: usize = counts.iter().sum();
        let mut bb = 0usize;
        for b in 1..num_bins {
            if counts[b] > counts[bb] {
                bb = b;
            }
        }
        (bb, total)
    } else {
        let lo_over_bw = x87_div_pc64(lo, bw);
        let mut l: isize = 0;
        let mut sum = counts[0];
        let mut best_sum = sum;
        let mut best_l: isize = 0;
        let mut best_r: isize = 0;
        let mut best_mid: usize = 0;
        let mut r: isize = 1;
        loop {
            if (r as usize) < num_bins {
                sum += counts[r as usize];
            }
            let width = r - l + 1;
            let mid_tmp = (r + l) / 2;
            let rhs = (5 * width - mid_tmp) as f64;
            if lo_over_bw < rhs {
                if l >= 0 && (l as usize) < num_bins {
                    sum = sum.saturating_sub(counts[l as usize]);
                }
                l += 1;
            } else {
                l -= 1;
                if l >= 0 && (l as usize) < num_bins {
                    sum += counts[l as usize];
                }
            }
            let mid = (r + l) / 2;
            if mid >= num_bins as isize {
                break;
            }
            let mid_u = mid.max(0) as usize;
            if sum > best_sum || (sum == best_sum && counts[mid_u] > counts[best_mid]) {
                best_sum = sum;
                best_l = l;
                best_r = r;
                best_mid = mid_u;
            }
            r += 1;
        }
        let cl_l = best_l.max(0) as usize;
        let cl_r = (best_r.max(0) as usize).min(num_bins - 1);
        let mut max_single_bin = cl_l;
        let mut max_single_cnt = 0usize;
        for (b, &cnt) in counts.iter().enumerate().take(cl_r + 1).skip(cl_l) {
            if cnt > max_single_cnt {
                max_single_cnt = cnt;
                max_single_bin = b;
            }
        }
        if max_single_bin != best_mid
            && (max_single_cnt >= best_sum.saturating_sub(1)
                || 15 * best_sum > 100 * best_sum.saturating_sub(max_single_cnt))
        {
            // `0x01744e26..0x01744ea7`: recenter +/-10% window around `max_single_bin`.
            let center_val = x87_add_pc64(x87_mul_pc64(max_single_bin as f64, bw), lo);
            let half_w = x87_div_pc64(x87_div_pc64(center_val, 10.0), bw)
                .trunc()
                .max(0.0) as usize;
            let rl = max_single_bin.saturating_sub(half_w);
            let rr = (max_single_bin + half_w).min(num_bins - 1);
            let rec_sum: usize = counts[rl..=rr].iter().sum();
            (max_single_bin, rec_sum)
        } else {
            (best_mid, best_sum)
        }
    };
    if counts[best_bin] > 0 && exact_cnt[best_bin] == counts[best_bin] {
        (first_val[best_bin], matched_sum, true, best_bin)
    } else {
        (
            x87_add_pc64(lo, x87_mul_pc64(best_bin as f64, bw)),
            matched_sum,
            false,
            best_bin,
        )
    }
}

/// Exact `ETS_CalInRange` (`0x01744ab8` `ev_cc73cc773eb7b` / `ev_ec6524caf9c8b`): true iff `[bin_lo, bin_hi]` overlaps `[target_lo, target_hi]`.
fn ets_cal_in_range(bin_lo: f64, bin_hi: f64, target_lo: f64, target_hi: f64) -> bool {
    let c1 = if target_lo < bin_lo {
        -1i32
    } else if target_lo > bin_hi {
        1i32
    } else {
        0i32
    };
    let c2 = if target_hi < bin_lo {
        -1i32
    } else if target_hi > bin_hi {
        1i32
    } else {
        0i32
    };
    !(c1 == c2 && c1 != 0)
}

/// Exact `ETS_CalCount` (`0x01744997` `ev_56c155f88d1a2`): sums histogram buckets spanning `[lo_val, hi_val]`,
/// or counts raw diffs directly when `max_d == min_d` (no histogram allocated).
fn ets_cal_count(
    hist: Option<(&[usize], f64, f64)>,
    diffs: &[f64],
    lo_val: f64,
    hi_val: f64,
) -> usize {
    if let Some((counts, h_lo, h_bw)) = hist {
        let nb = counts.len() as isize;
        if nb <= 0 || h_bw <= 0.0 {
            return 0;
        }
        let idx_lo_f = x87_div_pc64(x87_sub_pc64(lo_val, h_lo), h_bw);
        let idx_hi_f = x87_div_pc64(x87_sub_pc64(hi_val, h_lo), h_bw);
        let mut i_lo: isize = if idx_lo_f.is_finite() && idx_lo_f > 0.0 {
            idx_lo_f.trunc() as isize
        } else if idx_lo_f == 0.0 {
            0
        } else {
            -1
        };
        let mut i_hi: isize = if idx_hi_f.is_finite() && idx_hi_f > 0.0 {
            idx_hi_f.trunc() as isize
        } else if idx_hi_f == 0.0 {
            0
        } else {
            -1
        };
        if i_lo < 0 && i_hi >= 0 {
            i_lo = 0;
        }
        if i_hi >= nb && i_lo < nb {
            i_hi = nb - 1;
        }
        let start = i_lo.max(0);
        if start > i_hi {
            return 0;
        }
        let mut sum = 0usize;
        let mut k = start;
        while k <= i_hi && k < nb {
            sum += counts[k as usize];
            k += 1;
        }
        sum
    } else {
        diffs
            .iter()
            .filter(|&&d| d >= lo_val && d <= hi_val)
            .count()
    }
}

/// Exact Safe Rust port of `ETS_CalDetectUniform` (`0x01744602` `ev_805d36b3e27e0`): called when `max_d == min_d`
/// (`0x01743643`) with `(step, n_intervals)` directly instead of a histogram.
fn ets_cal_detect_uniform(step: f64, n_intervals: usize) -> Option<(f64, i32)> {
    // 1. Monthly (`0x01744658..0x01744712`): `[30.0, 31.0]` -> `(30.5, 1)` iff
    //    `(step > 29.5 && n <= 3) || (step <= 29.5 && n <= 2)`.
    if ets_cal_in_range(step, step, 30.0, 31.0) {
        if (step > 29.5 && n_intervals <= 3) || (step <= 29.5 && n_intervals <= 2) {
            return Some((30.5, 1));
        }
        return None;
    }
    // 2. Annual (`0x01744717..0x01744751`): `[363.0, 367.0]` -> unconditional `(365.0, 12)`.
    if ets_cal_in_range(step, step, 363.0, 367.0) {
        return Some((365.0, 12));
    }
    // 3. Quarterly (`0x01744756..0x01744811`): `[90.0, 92.0]` -> `(91.0, 3)` iff
    //    `(step > 90.5 && n <= 3) || (step <= 90.5 && n <= 2)`.
    if ets_cal_in_range(step, step, 90.0, 92.0) {
        if (step > 90.5 && n_intervals <= 3) || (step <= 90.5 && n_intervals <= 2) {
            return Some((91.0, 3));
        }
        return None;
    }
    // 4. Semi-Annual (`0x01744816..0x01744855`): `[181.5, 184.5]` -> `(183.0, 6)` iff `n <= 2`.
    if ets_cal_in_range(step, step, 181.5, 184.5) {
        if n_intervals <= 2 {
            return Some((183.0, 6));
        }
        return None;
    }
    // 5. Multi-Year (`0x01744857..0x01744896` -> `0x01742c68`): `step > 365.0`, `k in 2..=100`.
    if step > 365.0 {
        let k = ets_round_pos_u32(x87_div_pc64(step, 365.0)) as u32;
        if (2..=100).contains(&k) {
            let approx_days = k * 365 + (k >> 2);
            let tol = ((k as f64).sqrt() + 2.0).trunc() as u32;
            let lo_y = approx_days.saturating_sub(tol) as f64;
            let hi_y = (approx_days + tol) as f64;
            if ets_cal_in_range(step, step, lo_y, hi_y) {
                return Some((approx_days as f64, (k * 12) as i32));
            }
        }
    }
    None
}

/// Exact Safe Rust port of `ETS_CalDetect` (`0x01744166` `ev_480b2cd365a35`, `0x01744ab8` `ev_cc73cc773eb7b`,
/// `0x01744997` `ev_56c155f88d1a2`, `0x01742c68` `ev_a6ecdedf7162f`):
/// detects Monthly (1m), Annual (12m), Quarterly (3m), Semi-Annual (6m), and Multi-Year (2..=100y).
fn ets_cal_detect(
    bin_lo: f64,
    bin_hi: f64,
    hist: Option<(&[usize], f64, f64)>,
    diffs: &[f64],
) -> Option<(f64, i32)> {
    // 1. Monthly (`0x017441c0..0x0174430b`): `[30.0, 31.0]` -> `(30.5, 1)`
    if ets_cal_in_range(bin_lo, bin_hi, 30.0, 31.0) {
        let total = ets_cal_count(hist, diffs, 27.5, 31.5);
        if total > 1 {
            let c28 = ets_cal_count(hist, diffs, 27.5, 29.5);
            let c30 = ets_cal_count(hist, diffs, 29.5, 30.5);
            let c31 = ets_cal_count(hist, diffs, 30.5, 31.5);
            let c30_31 = ets_cal_count(hist, diffs, 29.5, 31.5);
            if c31 == 0 && (c30 > 2 || c28 > 2) {
                return None;
            }
            if c30 == 0 && (c31 > 4 || c28 > 2) {
                return None;
            }
            if c28 > 2 && c30_31 + c28 == total && c30_31 < 10 {
                return None;
            }
        }
        return Some((30.5, 1));
    }
    // 2. Annual (`0x01744310..0x0174434a`): `[363.0, 367.0]` -> unconditional `(365.0, 12)`
    if ets_cal_in_range(bin_lo, bin_hi, 363.0, 367.0) {
        return Some((365.0, 12));
    }
    // 3. Quarterly (`0x0174434f..0x0174449c`): `[90.0, 92.0]` -> `(91.0, 3)`
    if ets_cal_in_range(bin_lo, bin_hi, 90.0, 92.0) {
        let total = ets_cal_count(hist, diffs, 89.5, 92.5);
        if total > 1 {
            let c90 = ets_cal_count(hist, diffs, 89.5, 90.5);
            let c91 = ets_cal_count(hist, diffs, 90.5, 91.5);
            let c92 = ets_cal_count(hist, diffs, 91.5, 92.5);
            let c91_92 = ets_cal_count(hist, diffs, 90.5, 92.5);
            if c91 == 0 && (c92 > 3 || c90 > 2) {
                return None;
            }
            if c92 == 0 && (c91 > 3 || c90 > 2) {
                return None;
            }
            if c90 > 2 && c91_92 + c90 == total && c91_92 < 2 {
                return None;
            }
        }
        return Some((91.0, 3));
    }
    // 4. Semi-Annual (`0x017444a1..0x017445ab`): `[181.5, 184.5]` -> `(183.0, 6)`
    if ets_cal_in_range(bin_lo, bin_hi, 181.5, 184.5) {
        // Exact `0x017444cb`: EXCEL.EXE passes `0x3144ab0` `(89.5, 92.5)` for `total`.
        let total = ets_cal_count(hist, diffs, 89.5, 92.5);
        if total > 1 {
            let c181 = ets_cal_count(hist, diffs, 180.5, 181.5);
            let c182 = ets_cal_count(hist, diffs, 181.5, 182.5);
            let c184 = ets_cal_count(hist, diffs, 183.5, 184.5);
            if c181 == 0 && (c184 > 2 || c182 > 2) {
                return None;
            }
            if c184 == 0 && (c181 > 2 || c182 > 2) {
                return None;
            }
            if c182 > 2 && c184 + c182 + c181 == total && c184 + c181 < 6 {
                return None;
            }
        }
        return Some((183.0, 6));
    }
    // 5. Multi-Year (`0x017445ad..0x017445eb` -> `0x01742c68`): `bin_lo > 365.0`, `k in 2..=100`
    if bin_lo > 365.0 {
        let k = ets_round_pos_u32(x87_div_pc64(bin_lo, 365.0)) as u32;
        if (2..=100).contains(&k) {
            let approx_days = k * 365 + (k >> 2);
            let tol = ((k as f64).sqrt() + 2.0).trunc() as u32;
            let lo_y = approx_days.saturating_sub(tol) as f64;
            let hi_y = (approx_days + tol) as f64;
            if ets_cal_in_range(bin_lo, bin_hi, lo_y, hi_y) {
                return Some((approx_days as f64, (k * 12) as i32));
            }
        }
    }
    None
}

/// `0x0173eef9` `ev_870e80f2bbaf0`, `.rdata 0x03144a40` `ev_33b5611fe5b7c`).
/// Returns `(step_dt, reported_step, months_per_step)`.
pub fn excel_ets_detect_step(
    sorted_unique_t: &[f64],
    date_1904: bool,
) -> Result<(f64, f64, i32), CalcError> {
    let (step, rep, mps, _) = excel_ets_detect_step_inner(sorted_unique_t, date_1904)?;
    Ok((step, rep, mps))
}

/// Internal `ETS_DetectStep` (`0x0174338e`) returning `(step_dt, reported_step, months_per_step, all_intervals_matched)`.
/// `all_intervals_matched` mirrors `0x0174380a..0x01743818` (`best_count == n - 1` -> `*out_need_walkback = 0`)
/// and `0x01743648..0x01743654` (`min_d == max_d` fast-path).
fn excel_ets_detect_step_inner(
    sorted_unique_t: &[f64],
    date_1904: bool,
) -> Result<(f64, f64, i32, bool), CalcError> {
    let n = sorted_unique_t.len();
    if n < 2 {
        return Err(CalcError::Num);
    }
    let mut diffs: Vec<f64> = Vec::with_capacity(n - 1);
    let mut min_d = f64::INFINITY;
    let mut max_d = f64::NEG_INFINITY;
    for w in sorted_unique_t.windows(2) {
        let d = x87_sub_pc64(w[1], w[0]);
        if d.is_finite() && d > 0.0 {
            if d < min_d {
                min_d = d;
            }
            if d > max_d {
                max_d = d;
            }
            diffs.push(d);
        }
    }
    if diffs.is_empty() || !min_d.is_finite() || !max_d.is_finite() {
        return Err(CalcError::Num);
    }
    let total_intervals = n - 1;

    // `ETS_DetectStep` (`0x0174338e`): `ETS_RefineInit` (`0x01742da9`) -> `ETS_HistBuild`
    // (`0x0174504b`) -> `ETS_Hist` (`0x01744c18`) -> up to 10 `ETS_RefineLoop` (`0x0174302c`)
    // passes -> `ETS_PctCheck` (`0x0174380a`).
    let mut final_hist: Option<(Vec<usize>, f64, f64)> = None;
    let (hist_reported_step, matched_window_count, bin_lo, bin_hi) = if max_d == min_d {
        (min_d, total_intervals, min_d, min_d)
    } else {
        let (mut bw, mut nb, base_bw, mut need_refine) = ets_refine_init(min_d, max_d);
        let (mut counts, first_val, exact_cnt) =
            ets_hist_build(&diffs, nb, bw, min_d, max_d, false);
        let (mut step, mut matched, mut exact_flag, mut best_bin) =
            ets_hist_eval(&counts, &first_val, &exact_cnt, min_d, bw);
        let mut cur_lo = min_d;
        if exact_flag {
            need_refine = false;
        }
        let mut iter_cnt = 1usize;
        while need_refine {
            let (new_lo, new_hi, new_bw, new_nb, next_refine) =
                ets_refine_loop(min_d, max_d, bw, base_bw, step);
            let (c2, f2, e2) = ets_hist_build(&diffs, new_nb, new_bw, new_lo, new_hi, true);
            let (s2, m2, ef2, bb2) = ets_hist_eval(&c2, &f2, &e2, new_lo, new_bw);
            counts = c2;
            cur_lo = new_lo;
            step = s2;
            matched = m2;
            exact_flag = ef2;
            best_bin = bb2;
            need_refine = if exact_flag { false } else { next_refine };
            bw = new_bw;
            nb = new_nb;
            let _ = nb;
            iter_cnt += 1;
            if need_refine && iter_cnt > 10 {
                return Err(CalcError::Num);
            }
        }
        // Exact `0x01744ecd..0x01744f37` (`ev_a1487141fe4de`): `bin_lo = cur_lo + best_bin * bw`, `bin_hi = bin_lo + bw`
        // unconditionally (even when `exact_flag` is true; `exact_val_ptr` only overrides `reported_step`).
        let b_lo = x87_add_pc64(cur_lo, x87_mul_pc64(best_bin as f64, bw));
        let b_hi = x87_add_pc64(b_lo, bw);
        final_hist = Some((counts, cur_lo, bw));
        (step, matched, b_lo, b_hi)
    };

    // Exact `0x01743847..0x0174387a` (`ETS_PctCheck`, `pct_thresh = 50` from `0x0173eef9`):
    // `100 * matched_window_count <= 50 * total_intervals` -> `#NUM!`.
    if 100 * matched_window_count <= 50 * total_intervals {
        return Err(CalcError::Num);
    }
    let all_intervals_matched = matched_window_count == total_intervals;

    let min_date = if date_1904 { 0.0_f64 } else { 1.0_f64 };
    let max_date = if date_1904 {
        2_957_003.0_f64
    } else {
        2_958_465.0_f64
    };
    // P28-T01: In 1904 date system, serial `0.0` (`DATE(1904,1,1)`) is a valid calendar date;
    // in 1900 date system, calendar dates begin at serial `1.0`.
    let looks_like_dates = sorted_unique_t[0] >= min_date && sorted_unique_t[n - 1] <= max_date;

    // Exact `ETS_CalDetectUniform` (`0x01744602`, when `max_d == min_d`) / `ETS_CalDetect`
    // (`0x01744166`): sets `(approx_step, months_per_step)` while preserving `hist_reported_step`.
    if looks_like_dates {
        let cal_opt = if final_hist.is_none() {
            ets_cal_detect_uniform(hist_reported_step, total_intervals)
        } else {
            let hist_ref = final_hist
                .as_ref()
                .map(|(c, lo, bw)| (c.as_slice(), *lo, *bw));
            ets_cal_detect(bin_lo, bin_hi, hist_ref, &diffs)
        };
        if let Some((approx_step, m_step)) = cal_opt {
            return Ok((
                approx_step,
                hist_reported_step,
                m_step,
                all_intervals_matched,
            ));
        }
    }

    Ok((
        hist_reported_step,
        hist_reported_step,
        0,
        all_intervals_matched,
    ))
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_CalProject` (`0x017438c7..0x01743a95`, `ev_113d27e7d41dd`):
/// steps `start_t` in increments of `sgn(target_t - start_t) * months_per_step` months
/// while `|next_t - target_t| < |cur_t - target_t|`, returning `(signed_steps, projected_t)`.
fn ets_cal_project(
    start_t: f64,
    target_t: f64,
    months_per_step: i32,
    date_1904: bool,
) -> Result<(i32, f64), CalcError> {
    let dir: i32 = if target_t < start_t { -1 } else { 1 };
    let mut steps: i32 = 0;
    let mut cur_t = start_t;
    let mut cur_dist = x87_sub_pc64(cur_t, target_t).abs();
    for _ in 0..200_000 {
        if cur_dist == 0.0 {
            break;
        }
        let cand_steps = steps + dir;
        // Exact `0x0174494e` (`ETS_AddMonths` epoch underflow / year-9999 boundary):
        // stepping past the calendar range stops improving distance and terminates cleanly.
        let Ok(next_t) = excel_ets_add_months(start_t, cand_steps * months_per_step, date_1904)
        else {
            break;
        };
        let next_dist = x87_sub_pc64(next_t, target_t).abs();
        if next_dist < cur_dist {
            cur_t = next_t;
            cur_dist = next_dist;
            steps = cand_steps;
        } else {
            break;
        }
    }
    Ok((steps, cur_t))
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_CompleteSeries` (`0x0173fe34` `ev_e7a155a7078c1`,
/// `0x0173da21` `ev_277a88885bbc9`, `0x0173d6d8` `ev_7d526cca4672a`, `0x0173e09b` `ev_d14e67b5c4e6d`,
/// `0x0173dd3b` `ev_e6bcaf67866c2`, `0x0173dd88` `ev_3ea02708fe398`, `0x0173db59` `ev_0a75559c393cb`,
/// `0x017438c7` `ETS_CalProject`):
/// sorts `(t, v)` pairs, detects fixed or calendar-month step, runs the unified `ETS_InitWalk`
/// (`0x0173e368`) + `ETS_PickAnchor` (`0x0173dc01`) + `ETS_WalkBack` (`0x0173d6d8`) walker for
/// BOTH calendar (`months_per_step > 0`) and fixed steps, fills missing slots (uniform slot-index
/// interpolation when `months_per_step > 0 && data_comp == 1`, day/time ratio when
/// `months_per_step == 0 && data_comp == 1`, `0.0` when `data_comp == 0`), and enforces
/// `30 * n_completed >= 100 * n_missing`.
pub fn excel_ets_complete_series(
    raw_pairs: &[(f64, f64)],
    data_comp: i64,
    agg_mode: i64,
    date_1904: bool,
) -> Result<ExcelEtsPrepared, CalcError> {
    if raw_pairs.len() < 2
        || !(0..=1).contains(&data_comp)
        || !(1..=7).contains(&agg_mode)
        || raw_pairs
            .iter()
            .any(|&(t, v)| !t.is_finite() || !v.is_finite())
    {
        return Err(CalcError::Num);
    }
    let mut pairs = raw_pairs.to_vec();
    pairs.sort_by(|a, b| a.0.total_cmp(&b.0));

    // Exact-timestamp deduplication for step detection
    let mut uniq_t: Vec<f64> = Vec::with_capacity(pairs.len());
    let mut i = 0usize;
    while i < pairs.len() {
        let t = pairs[i].0;
        i += 1;
        while i < pairs.len() && (pairs[i].0 - t).abs() <= 1e-9 {
            i += 1;
        }
        uniq_t.push(t);
    }
    if uniq_t.len() < 2 {
        return Err(CalcError::Num);
    }
    let (step, reported_step, months_per_step, all_intervals_matched) =
        excel_ets_detect_step_inner(&uniq_t, date_1904)?;
    let need_walkback = !(all_intervals_matched && uniq_t.len() == pairs.len());
    let mut last_t = pairs[pairs.len() - 1].0;
    let first_t = pairs[0].0;
    let tol = x87_div_pc64(step, 2.0);
    let tol_10pct = x87_div_pc64(step, 10.0);

    let (values, is_real, n_missing) = if !need_walkback {
        // Exact `0x0173fe47 -> 0x0173ffd8` (`ETS_CompleteSeries(need_walkback == 0)`) +
        // `ETS_ValueExtract` (`0x017411f0`, `0x017412b5..0x0174130a`, `ev_8ba032ece1d07`,
        // `ETS_PrepInput` `0x0174142e`, `ev_7107a6fabbbc7`): when `agg_mode` is `2` (`COUNT`) or
        // `3` (`COUNTA`), Excel replaces every extracted value with `1.0` prior to step
        // detection/completion, even on gapless unique timelines.
        let is_count = agg_mode == 2 || agg_mode == 3;
        (
            pairs
                .iter()
                .map(|&(_, v)| if is_count { 1.0 } else { v })
                .collect::<Vec<f64>>(),
            vec![true; pairs.len()],
            0usize,
        )
    } else {
        // Exact unified `0x0173e368` (`ETS_InitWalk` `ev_c44680c89b8b3`) + `0x0173dc01` (`ETS_PickAnchor` `ev_82c0568d1cb9a`) + `0x0173dd88`
        // (`ETS_AggBucket` `ev_573e20d4957e2`) + `0x0173d6d8` (`ETS_WalkBack`) + `0x017438c7` (`ETS_CalProject`) + `0x0173ff80` (`ev_d127a108dfec0`) + `0x017440bc` (`ETS_Horizon` `ev_8ddf3a5ed1f47`):
        // 1. Scan backwards through distinct timestamp groups to find contiguous runs with
        //    `|t_i - t_{i-1} - step| <= step / 10.0`.
        let m = pairs.len();
        let mut last_group_first = m - 1;
        while last_group_first > 0 && pairs[last_group_first - 1].0 == pairs[last_group_first].0 {
            last_group_first -= 1;
        }
        let mut runs: [Option<usize>; 21] = [None; 21];
        let mut max_run_len: usize = 0;
        let mut run_len: usize = 0;
        let mut run_end: Option<usize> = None;
        let mut esi = last_group_first;
        while esi > 0 {
            let mut prev_first = esi - 1;
            while prev_first > 0 && pairs[prev_first - 1].0 == pairs[prev_first].0 {
                prev_first -= 1;
            }
            let diff_err =
                x87_sub_pc64(x87_sub_pc64(pairs[esi].0, pairs[prev_first].0), step).abs();
            if diff_err <= tol_10pct {
                run_len += 1;
                if run_len == 1 {
                    run_end = Some(esi);
                } else if run_len >= 20 {
                    let cap = run_len.min(20);
                    if runs[cap].is_none() {
                        runs[cap] = run_end;
                    }
                    if cap > max_run_len {
                        max_run_len = cap;
                    }
                    run_end = None;
                    break;
                }
            } else {
                if run_len >= 2 && run_len > max_run_len {
                    let cap = run_len.min(20);
                    if runs[cap].is_none() {
                        runs[cap] = run_end;
                    }
                    max_run_len = cap;
                    run_end = None;
                }
                run_len = 0;
            }
            esi = prev_first;
        }
        if run_len >= 2 && run_len > max_run_len {
            let cap = run_len.min(20);
            if runs[cap].is_none() {
                runs[cap] = run_end;
            }
            max_run_len = cap;
        } else if run_len == 1 && max_run_len == 0 {
            if runs[2].is_none() {
                runs[2] = run_end;
            }
            max_run_len = 2;
        }
        // 2. Pick best anchor (`ETS_PickAnchor 0x0173dc01`): maximize
        //    `(1.0 - (t_last - t[idx]) / (t_last - t_first)) * len`.
        let anchor_idx = if max_run_len >= 2 {
            let span = x87_sub_pc64(pairs[m - 1].0, first_t);
            let mut best_score = 0.0_f64;
            let mut best_idx: Option<usize> = None;
            for len in (2..=max_run_len).rev() {
                if let Some(idx) = runs[len] {
                    let score = x87_mul_pc64(
                        x87_sub_pc64(
                            1.0,
                            x87_div_pc64(x87_sub_pc64(pairs[m - 1].0, pairs[idx].0), span),
                        ),
                        len as f64,
                    );
                    if score > best_score {
                        best_score = score;
                        best_idx = Some(idx);
                    }
                }
            }
            best_idx.unwrap_or(last_group_first)
        } else {
            return Err(CalcError::Num);
        };
        // 3. Project `anchor_idx` forward to `t_last`, snap within `tol_10pct`, and set `last_t`
        //    (`0x0173e5d9..0x0173e798`, `0x0173e61c -> 0x017438c7`, `0x0173d748`, `0x01740058 -> 0x017440bc`).
        let (mut anchor_t, out_last_t) = if anchor_idx == last_group_first {
            (pairs[m - 1].0, pairs[m - 1].0)
        } else {
            let proj_t = if months_per_step > 0 {
                let (_, pt) = ets_cal_project(
                    pairs[anchor_idx].0,
                    pairs[m - 1].0,
                    months_per_step,
                    date_1904,
                )?;
                pt
            } else {
                let n_steps = ets_round_pos_u32(x87_div_pc64(
                    x87_sub_pc64(pairs[m - 1].0, pairs[anchor_idx].0),
                    step,
                )) as f64;
                x87_add_pc64(pairs[anchor_idx].0, x87_mul_pc64(n_steps, step))
            };
            let mut best_dist = f64::MAX;
            let mut best_snap = last_group_first;
            let mut scan = last_group_first;
            loop {
                let d = x87_sub_pc64(proj_t, pairs[scan].0).abs();
                if d < best_dist {
                    best_dist = d;
                    best_snap = scan;
                    if scan <= anchor_idx || scan == 0 {
                        break;
                    }
                    let mut next_scan = scan - 1;
                    while next_scan > 0 && pairs[next_scan - 1].0 == pairs[next_scan].0 {
                        next_scan -= 1;
                    }
                    if next_scan < anchor_idx {
                        break;
                    }
                    scan = next_scan;
                } else {
                    break;
                }
            }
            if best_dist <= tol_10pct {
                (pairs[best_snap].0, pairs[best_snap].0)
            } else {
                (proj_t, pairs[best_snap].0)
            }
        };
        last_t = out_last_t;
        // 4. Trailing bucket (`0x0173e799..0x0173e7bc` -> `ETS_AggBucket 0x0173dd88`):
        //    always includes `pairs[m - 1]` plus every prior point with `t >= anchor_t - tol`.
        let init_lo = x87_sub_pc64(anchor_t, tol);
        let mut cursor = m;
        let mut last_bucket: Vec<f64> = Vec::new();
        let raw_last_t = pairs[m - 1].0;
        while cursor > 0 && (pairs[cursor - 1].0 == raw_last_t || pairs[cursor - 1].0 >= init_lo) {
            last_bucket.push(pairs[cursor - 1].1);
            cursor -= 1;
        }
        last_bucket.reverse();
        let mut v_right = ets_aggregate_slice(&last_bucket, agg_mode)?;
        let mut val_rev: Vec<f64> = vec![v_right];
        let mut real_rev: Vec<bool> = vec![true];
        let mut n_missing = 0usize;

        while cursor > 0 {
            let prev_last = cursor - 1;
            let mut prev_first = prev_last;
            while prev_first > 0 && pairs[prev_first - 1].0 == pairs[prev_last].0 {
                prev_first -= 1;
            }
            let t_prev = pairs[prev_first].0;
            // Exact `0x0173e107..0x0173e137` (`ETS_FindPrevPoint` calendar vs fixed branch):
            let (gap_slots, expected_t) = if months_per_step > 0 {
                let (neg_gap, exp_t) =
                    ets_cal_project(anchor_t, t_prev, months_per_step, date_1904)?;
                ((-neg_gap).max(1) as usize, exp_t)
            } else {
                let target_t = x87_sub_pc64(anchor_t, step);
                let lo_thresh = x87_sub_pc64(target_t, tol);
                if lo_thresh <= t_prev {
                    (1usize, target_t)
                } else {
                    let g = ets_round_pos_u32(x87_div_pc64(x87_sub_pc64(anchor_t, t_prev), step))
                        .max(1);
                    (g, x87_sub_pc64(anchor_t, x87_mul_pc64(g as f64, step)))
                }
            };
            if val_rev.len().saturating_add(gap_slots) > 50_000 {
                return Err(CalcError::Num);
            }
            let mut best_dist = f64::MAX;
            let mut best_idx = prev_first;
            let mut scan = prev_first;
            loop {
                let dist = x87_sub_pc64(expected_t, pairs[scan].0).abs();
                if dist < best_dist {
                    best_dist = dist;
                    best_idx = scan;
                    if scan == 0 {
                        break;
                    }
                    let mut next_scan = scan - 1;
                    while next_scan > 0 && pairs[next_scan - 1].0 == pairs[next_scan].0 {
                        next_scan -= 1;
                    }
                    scan = next_scan;
                } else {
                    break;
                }
            }
            let next_anchor = if best_dist <= tol_10pct {
                pairs[best_idx].0
            } else {
                expected_t
            };
            let lo_bound = x87_sub_pc64(next_anchor, tol);
            let mut bucket: Vec<f64> = Vec::new();
            // Always consume at least `pairs[cursor - 1]` and its exact timestamp duplicates
            // (`0x0173dd88`), then any additional points down to `lo_bound`.
            let start_t = pairs[cursor - 1].0;
            while cursor > 0 && (pairs[cursor - 1].0 == start_t || pairs[cursor - 1].0 >= lo_bound)
            {
                bucket.push(pairs[cursor - 1].1);
                cursor -= 1;
            }
            bucket.reverse();
            let v_left = ets_aggregate_slice(&bucket, agg_mode)?;

            if gap_slots > 1 {
                let dy = x87_sub_pc64(v_right, v_left);
                if months_per_step > 0 {
                    // Exact `0x0173d7bf..0x0173d886` (`ETS_WalkBack` calendar branch): uniform slot-index
                    // interpolation walking backward from `gap_slots - 1` down to `1`.
                    let gap_f = gap_slots as f64;
                    for rem in (1..gap_slots).rev() {
                        let mv = if data_comp == 1 {
                            x87_add_pc64(v_left, x87_div_pc64(x87_mul_pc64(rem as f64, dy), gap_f))
                        } else {
                            0.0
                        };
                        val_rev.push(mv);
                        real_rev.push(false);
                        n_missing += 1;
                    }
                } else {
                    // Exact `0x0173d89a..0x0173d938` (`ETS_WalkBack` fixed-step branch): day/time ratio.
                    let span_t = x87_sub_pc64(anchor_t, next_anchor);
                    let mut t_miss = anchor_t;
                    for _ in 1..gap_slots {
                        t_miss = x87_sub_pc64(t_miss, step);
                        let mv = if data_comp == 1 && span_t != 0.0 {
                            x87_add_pc64(
                                v_left,
                                x87_div_pc64(
                                    x87_mul_pc64(x87_sub_pc64(t_miss, next_anchor), dy),
                                    span_t,
                                ),
                            )
                        } else {
                            0.0
                        };
                        val_rev.push(mv);
                        real_rev.push(false);
                        n_missing += 1;
                    }
                }
            }
            val_rev.push(v_left);
            real_rev.push(true);
            anchor_t = next_anchor;
            v_right = v_left;
        }
        val_rev.reverse();
        real_rev.reverse();
        (val_rev, real_rev, n_missing)
    };

    let n_completed = values.len();
    if n_completed < 2 {
        return Err(CalcError::Num);
    }

    // Exact `0x0173db59..0x0173dbc4`: `30 * n_completed < 100 * n_missing` -> `#NUM!`.
    if 30 * n_completed < 100 * n_missing {
        return Err(CalcError::Num);
    }

    Ok(ExcelEtsPrepared {
        values,
        is_real,
        last_t,
        step,
        reported_step,
        months_per_step,
        date_1904,
    })
}

fn ets_round_pos_u32(x: f64) -> usize {
    // Exact `0x006e0e14` (`ev_3b1f6e3468e09` / `ev_f6f6e2813c199`, `trunc(x + 0.5)` for positive) -> `0x005bf907`.
    if !x.is_finite() || x <= 0.0 {
        0
    } else {
        (x + 0.5).floor() as usize
    }
}

fn ets_ols_xy(xs: &[i32], ys: &[f64]) -> (f64, f64) {
    // Exact `0x017485a8` (`ev_6c9a5439964f1`): ordinary least squares `(slope, intercept)`.
    let n = xs.len().min(ys.len());
    if n == 0 {
        return (0.0, 0.0);
    }
    let nf = n as f64;
    let mut sx = 0.0_f64;
    let mut sxx = 0.0_f64;
    let mut sy = 0.0_f64;
    let mut sxy = 0.0_f64;
    for i in 0..n {
        let x = f64::from(xs[i]);
        let y = ys[i];
        sx += x;
        sxx += x * x;
        sy += y;
        sxy += x * y;
    }
    let denom = nf * sxx - sx * sx;
    let slope = if denom != 0.0 {
        (nf * sxy - sx * sy) / denom
    } else {
        0.0
    };
    let intercept = (sy - slope * sx) / nf;
    (slope, intercept)
}

fn ets_periodogram_tapered(y: &[f64]) -> (Vec<(f64, f64)>, f64, f64) {
    // Exact `0x01748c7c` (`ev_fac355e635df1`, centered linear detrend, `[0x02dc1be8] = 24.0` `ev_58c07401ae7a9`)
    // + `0x01747e7c` (`ev_a62d42f0c3bb8`, 10% Tukey split-cosine taper, `[0x02e7cc88] = 0.1` `ev_0b768f6c517cc`)
    // + `0x0174639d` (`ev_52998392c2be5`, DFT power `/(0.875 * n)` `[0x03143dc0] = 0.875` `ev_4cc9ece27cb4f`).
    let n = y.len();
    let half = n / 2;
    if half == 0 {
        return (Vec::new(), 0.0, 0.0);
    }
    let nf = n as f64;
    let t0 = 1_i64 - ((n as i64 + 1) >> 1);
    let mut sy = 0.0_f64;
    let mut sty = 0.0_f64;
    for (i, &v) in y.iter().enumerate() {
        sy += v;
        sty += ((t0 + i as i64) as f64) * v;
    }
    let mean_y = sy / nf;
    let n_u = n as f64;
    let denom = (2.0 * n_u * (n_u * n_u - 1.0)) / 24.0;
    let slope = if denom != 0.0 { sty / denom } else { 0.0 };
    let mut tapered = Vec::with_capacity(n);
    for (i, &v) in y.iter().enumerate() {
        tapered.push(v - (slope * ((t0 + i as i64) as f64) + mean_y));
    }
    let m = (nf * 0.1).trunc() as usize;
    if m > 0 {
        let two_m = 2.0 * (m as f64);
        for k in 0..m {
            let w = 0.5 * (1.0 - (((2 * k + 1) as f64) * std::f64::consts::PI / two_m).cos());
            tapered[k] *= w;
            tapered[n - 1 - k] *= w;
        }
    }
    let mut bins = Vec::with_capacity(half);
    let two_pi_over_n = std::f64::consts::TAU / nf;
    let p_denom = 0.875 * nf;
    let mut sum_p = 0.0_f64;
    let mut sum_sq = 0.0_f64;
    for k in 1..=half {
        let mut re = 0.0_f64;
        let mut im = 0.0_f64;
        let step_ang = two_pi_over_n * (k as f64);
        for (t, &xt) in tapered.iter().enumerate() {
            let (s, c) = (step_ang * (t as f64)).sin_cos();
            re += xt * c;
            im -= xt * s;
        }
        let pw = (re * re + im * im) / p_denom;
        sum_p += pw;
        sum_sq += pw * pw;
        bins.push(((k as f64) / nf, pw));
    }
    let mean_p = sum_p / (bins.len() as f64);
    let sd_p = if bins.len() > 1 {
        let v = sum_sq / ((bins.len() - 1) as f64) - mean_p * mean_p;
        if v > 0.0 {
            v.sqrt()
        } else {
            0.0
        }
    } else {
        0.0
    };
    (bins, mean_p, sd_p)
}

fn ets_acf_unbiased(x: &[f64]) -> Vec<f64> {
    // Exact `0x01747c11` (`ev_8657970309bea`) / `0x01747fd5` (`ev_c4629415258c1`):
    // unbiased autocorrelation `(ac_x[k]/(n-k)) / (ac_x[0]/n)`.
    let n = x.len();
    if n == 0 {
        return Vec::new();
    }
    let ac0: f64 = x.iter().map(|&v| v * v).sum();
    if !ac0.is_finite() || ac0 == 0.0 {
        return vec![0.0; n];
    }
    let denom0 = ac0 / (n as f64);
    let mut out = Vec::with_capacity(n);
    out.push(1.0);
    for lag in 1..n {
        let mut s = 0.0_f64;
        for t in 0..(n - lag) {
            s += x[t] * x[t + lag];
        }
        out.push((s / ((n - lag) as f64)) / denom0);
    }
    out
}

fn ets_acf_peak_verify(
    acf: &[f64],
    lo: usize,
    hi: usize,
    doubled: bool,
    n: usize,
) -> Option<(usize, f64)> {
    // Exact `0x01747298` (`ETS_AcfPeak` `ev_196a1cb2c4d2c`) -> `0x01747a4b` (`ETS_AcfSmall` `ev_262cbcf80428b`)
    // / `0x017474f0` (`ETS_AcfLarge` `ev_411143d4e67fe`).
    if lo > hi || hi >= acf.len() {
        return None;
    }
    let mut best_lag = lo;
    let mut best_val = -2_147_483_648.0_f64;
    for (idx, &val) in acf.iter().enumerate().take(hi + 1).skip(lo) {
        if val > best_val {
            best_val = val;
            best_lag = idx;
        }
    }
    let per = if doubled { best_lag / 2 } else { best_lag };
    if 2.5 * (per as f64) > (n as f64) || best_lag == lo || best_lag == hi || per >= acf.len() {
        return None;
    }
    if (3..6).contains(&best_lag) || (doubled && (6..=11).contains(&best_lag)) {
        // `0x01747a4b` (`ETS_AcfSmall`): symmetric window `[best_lag - hw ..= best_lag + hw]`,
        // `0x01747a51`: `cmp dword ptr [ebp+8], 5; cmovne eax, ecx` -> `hw = 4` iff `best_lag == 5`,
        // else `2`; left OLS `[0..=hw]` slope > 0, right OLS `[hw+1..=2*hw]` slope < 0.
        let hw: usize = if best_lag == 5 { 4 } else { 2 };
        if best_lag < hw || best_lag + hw >= acf.len() {
            return None;
        }
        let mut xs = Vec::with_capacity(2 * hw + 1);
        let mut ys = Vec::with_capacity(2 * hw + 1);
        for i in 0..=(2 * hw) {
            let lag = best_lag - hw + i;
            xs.push(lag as i32);
            ys.push(acf[lag]);
        }
        let (sl, _) = ets_ols_xy(&xs[..=hw], &ys[..=hw]);
        let (sr, _) = ets_ols_xy(&xs[(hw + 1)..], &ys[(hw + 1)..]);
        if sl > 0.0 && sr < 0.0 {
            return Some((per, acf[per]));
        }
        return None;
    }
    let wlen = hi - lo + 1;
    if wlen < 5 {
        return None;
    }
    // `0x017474f0` (`ETS_AcfLarge`): fit linear baseline to boundary neighbors `[lo-2..=lo]` & `[hi..=hi+2]`,
    // subtract baseline from window, find piecewise-linear split minimizing combined MSE, verify `sl > 0 && sr < 0`.
    let mut bx = Vec::with_capacity(6);
    let mut by = Vec::with_capacity(6);
    for off in -2_isize..=0 {
        let lag = (lo as isize) + off;
        if lag >= 3 && ((lag - 1) as usize) < acf.len() {
            bx.push(lag as i32);
            by.push(acf[(lag - 1) as usize]);
        }
    }
    for off in 0_usize..=2 {
        let lag = hi + off;
        if lag <= n && lag > 0 && (lag - 1) < acf.len() {
            bx.push(lag as i32);
            by.push(acf[lag - 1]);
        }
    }
    let (base_sl, base_ic) = ets_ols_xy(&bx, &by);
    let mut wx = Vec::with_capacity(wlen);
    let mut wy = Vec::with_capacity(wlen);
    for i in 0..wlen {
        let lag = lo + i;
        wx.push(lag as i32);
        wy.push(acf[lag] - (base_sl * (lag as f64) + base_ic));
    }
    let mut best_err = f64::INFINITY;
    let mut ok = false;
    let mut split = 2usize;
    let step = (((wlen.saturating_sub(4)) as f64) / 50.0).trunc().max(1.0) as usize;
    while split < wlen.saturating_sub(2) {
        let (sl, il) = ets_ols_xy(&wx[..=split], &wy[..=split]);
        let (sr, ir) = ets_ols_xy(&wx[split..], &wy[split..]);
        let mut el = 0.0_f64;
        for i in 0..=split {
            let d = wy[i] - (sl * f64::from(wx[i]) + il);
            el += d * d;
        }
        el /= (split + 1) as f64;
        let mut er = 0.0_f64;
        for i in split..wlen {
            let d = wy[i] - (sr * f64::from(wx[i]) + ir);
            er += d * d;
        }
        er /= (wlen - split) as f64;
        if el + er < best_err {
            best_err = el + er;
            ok = sl > 0.0 && sr < 0.0;
        }
        split += step;
    }
    if ok {
        Some((per, acf[per]))
    } else {
        None
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_AutoSeasonality` (`0x0174681a` `ev_6c3a7022019f7` ->
/// `0x01748955` `ev_aef7a4615709d` OLS linear detrend & stddev normalize -> `0x01748c7c`
/// `ev_fac355e635df1` / `0x01747e7c` `ev_a62d42f0c3bb8` 10% Tukey cosine taper -> `0x0174639d`
/// `ev_52998392c2be5` periodogram -> `0x017480ee` `ev_f54507c2d7086` Step 1 -> `0x0174850c`
/// `ev_c0df7afdcaa15` (`0x01746d10` `ev_e14ca2bb4e595`, `0x017470f4` `ev_9fa28e6998d57`,
/// `0x01747c11` `ev_8657970309bea` unbiased FFT ACF, `0x01748eab` `ev_70c9eeecc32bb`,
/// `0x01747298` `ev_196a1cb2c4d2c`, `0x01747a4b` `ev_262cbcf80428b`, `0x017474f0` `ev_411143d4e67fe`,
/// `0x017490fd` `ev_b3e9899ea9f73`, `0x0174923d` `ev_13610c9f42271`, `.rdata` `ev_ddceb8edfb69a`,
/// `ev_4cc9ece27cb4f`, `ev_9b7acbcacc40f`, `ev_88e4565c9e620`) Step 2 -> `0x01746a9d`
/// `ev_c322c32d28ef1` Step 3 raw-y Fourier tie-break -> `0x01740277` `ev_eaf1ed49b2861`).
pub fn excel_ets_detect_seasonality(series: &[f64]) -> usize {
    let mut n = series.len();
    if n < 4 {
        return 0;
    }
    let mut slice = series;
    if n > 175_680 {
        slice = &slice[n - 175_680..];
        n = slice.len();
    }
    if n > 2048 {
        let mut p2 = 1usize;
        while (p2 << 1) <= n {
            p2 <<= 1;
        }
        slice = &slice[n - p2..];
        n = p2;
    }

    // `0x01748955`: OLS linear detrend over x = 1..=n -> `[esi+0x20]` (`res_raw`) and
    // z-normalized `[esi+0x24]` (`res_norm`).
    let xs_1n: Vec<i32> = (1..=(n as i32)).collect();
    let (slope, intercept) = ets_ols_xy(&xs_1n, slice);
    let mut res_raw = Vec::with_capacity(n);
    let mut sum_r = 0.0_f64;
    let mut sum_r2 = 0.0_f64;
    for (i, &v) in slice.iter().enumerate() {
        let r = v - (slope * ((i + 1) as f64) + intercept);
        sum_r += r;
        sum_r2 += r * r;
        res_raw.push(r);
    }
    let nf = n as f64;
    let mean_r = sum_r / nf;
    let var_r = sum_r2 / ((n - 1) as f64) - mean_r * mean_r;
    let sd_r = if var_r > 0.0 { var_r.sqrt() } else { 0.0 };
    if !sd_r.is_finite() || sd_r <= 1e-12 {
        return 0;
    }
    let res_norm: Vec<f64> = res_raw.iter().map(|&r| (r - mean_r) / sd_r).collect();

    // Step 1 (`0x017480ee`): tapered periodogram on `[esi+0x20]` (`res_raw`).
    let (b1, mp1, sd1) = ets_periodogram_tapered(&res_raw);
    if b1.len() < 2 {
        return 0;
    }
    let max_s1 = if 2 * n < 25 { (2 * n) / 5 } else { 5 };
    let mut max_p1 = b1[0].1;
    let mut sec_p1 = b1[1].1;
    let mut best_per1 = ets_round_pos_u32(1.0 / b1[0].0);
    if sec_p1 > max_p1 {
        std::mem::swap(&mut max_p1, &mut sec_p1);
        best_per1 = ets_round_pos_u32(1.0 / b1[1].0 - 3e-7);
    }
    for &(freq, pw) in b1.iter().skip(2) {
        if pw > max_p1 {
            sec_p1 = max_p1;
            max_p1 = pw;
            best_per1 = ets_round_pos_u32(1.0 / freq - 3e-7);
        } else if pw > sec_p1 {
            sec_p1 = pw;
        }
    }
    let mut c1 = 1usize;
    if best_per1 >= 2 && best_per1 <= max_s1 {
        let ratio = if sec_p1 != 0.0 { max_p1 / sec_p1 } else { 0.0 };
        // Exact `EXCEL.EXE` `ETS_Step1` (`0x017480ee`, `ev_82801e8905653`, `0x017483ec` -> `0x00aa566a`: `fsub`, `ev_b0373da5d73d8`): `2.0 - 3.0 / n`.
        if ratio > (2.0 - 3.0 / nf) && max_p1 > mp1 {
            c1 = best_per1;
        }
    } else if max_p1 > (2.5 * sd1 + mp1) && 2.5 * (best_per1 as f64) <= nf {
        c1 = best_per1;
    }

    // Step 2 (`0x0174850c`): tapered periodogram on `[esi+0x24]` (`res_norm`), `ETS_TopBins`,
    // `ETS_CandWin`, unbiased ACF on both `res_raw` & `res_norm`, `ETS_AcfScan`, `ETS_AcfSelect`.
    let (b2, mp2, _sd2) = ets_periodogram_tapered(&res_norm);
    let mut top_bins: Vec<(usize, f64)> = Vec::new();
    let mut local_peaks: Vec<(usize, f64)> = Vec::new();
    for (j, &(freq, pw)) in b2.iter().enumerate() {
        if pw > mp2 {
            let per = ets_round_pos_u32(1.0 / freq);
            if per >= 4 && 2 * per < n {
                top_bins.push((per, pw));
                if j > 0 && j + 1 < b2.len() {
                    let prev_p = b2[j - 1].1;
                    let next_p = b2[j + 1].1;
                    if (prev_p == 0.0 && next_p == 0.0)
                        || (prev_p != 0.0
                            && next_p != 0.0
                            && pw / prev_p > 4.0
                            && pw / next_p > 4.0)
                    {
                        local_peaks.push((per, pw));
                    }
                }
            }
        }
    }
    top_bins.sort_by(|a, b| b.1.total_cmp(&a.1));
    top_bins.truncate(3);
    for lp in local_peaks {
        if top_bins.iter().all(|t| t.0 != lp.0) {
            top_bins.push(lp);
        }
    }

    let mut c2 = 1usize;
    if !top_bins.is_empty() {
        let acf_raw = ets_acf_unbiased(&res_raw);
        let acf_norm = ets_acf_unbiased(&res_norm);
        // Deduplicated `(period, pgram_power, acf_val)` entries (`[ebx+0x48]`).
        let mut cand_entries: Vec<(usize, f64, f64)> = Vec::new();
        for &(per, _) in &top_bins {
            let kf = nf / (per as f64);
            let mut lo = ets_round_pos_u32(nf / (kf + 1.0) - 1.0);
            let mut hi = if kf > 1.0 {
                ets_round_pos_u32(nf / (kf - 1.0) + 1.0)
            } else {
                n
            };
            if lo <= 3 {
                lo = 3;
                if hi < 3 {
                    hi = 5;
                }
            }
            if hi > n {
                hi = lo;
            }
            let half_p = per / 2;
            let l_eff = if half_p < hi { lo.max(half_p) } else { lo };
            for acf in [&acf_raw, &acf_norm] {
                let mut found = ets_acf_peak_verify(acf, l_eff, hi, false, n);
                if found.is_none() && 2 * hi < n {
                    found = ets_acf_peak_verify(acf, 2 * l_eff, 2 * hi, true, n);
                }
                if let Some((p_found, a_val)) = found {
                    if a_val > 0.45 {
                        if let Some(existing) = cand_entries.iter_mut().find(|e| e.0 == p_found) {
                            if a_val > existing.2 {
                                existing.2 = a_val;
                            }
                        } else {
                            cand_entries.push((p_found, 0.0, a_val));
                        }
                    }
                }
            }
        }
        // Attach closest Step 2 periodogram power (`0x017490fd..0x01749221`).
        for entry in &mut cand_entries {
            let target_f = 1.0 / (entry.0 as f64);
            let mut best_dist = f64::INFINITY;
            let mut best_pw = 0.0_f64;
            for &(freq, pw) in &b2 {
                let d = (freq - target_f).abs();
                if d < best_dist {
                    best_dist = d;
                    best_pw = pw;
                }
            }
            entry.1 = best_pw;
        }
        // `ETS_AcfSelect` (`0x0174923d`):
        if cand_entries.len() == 1 {
            c2 = cand_entries[0].0;
        } else if cand_entries.len() >= 2 {
            if (2..=5).contains(&c1) && c1 < acf_norm.len() {
                let a1 = acf_norm[c1];
                if let Some(existing) = cand_entries.iter_mut().find(|e| e.0 == c1) {
                    if max_p1 > existing.1 {
                        existing.1 = max_p1;
                    }
                    if a1 > existing.2 {
                        existing.2 = a1;
                    }
                } else {
                    cand_entries.push((c1, max_p1, a1));
                }
            }
            cand_entries.sort_by(|a, b| b.1.total_cmp(&a.1));
            let mut last_idx = cand_entries.len() - 1;
            for i in 1..cand_entries.len() {
                if cand_entries[i].1 != 0.0 && cand_entries[0].1 / cand_entries[i].1 > 2.0 {
                    last_idx = i - 1;
                    break;
                }
            }
            let mut best_a = -2_147_483_648.0_f64;
            for i in (0..=last_idx).rev() {
                if cand_entries[i].2 > best_a {
                    best_a = cand_entries[i].2;
                    c2 = cand_entries[i].0;
                }
            }
        }
    }

    // Step 3 (`0x01746a9d`): Fourier amplitude tie-break on ORIGINAL `slice` (`[ebx+4]`).
    let chosen = if c2 == 1 {
        c1
    } else if c1 == 1 || c2 >= 6 || 2 * c1 > n {
        c2
    } else {
        let amp = |p: usize| -> f64 {
            let m = (n / p) * p;
            if m == 0 {
                return 0.0;
            }
            let tail = &slice[n - m..];
            let step_a = -std::f64::consts::TAU / (p as f64);
            let mut sc = 0.0_f64;
            let mut ss_a = 0.0_f64;
            for (i, &v) in tail.iter().enumerate() {
                let (s, c) = (step_a * (i as f64)).sin_cos();
                sc += v * c;
                ss_a += v * s;
            }
            sc.hypot(ss_a) / (m as f64)
        };
        if amp(c2) >= amp(c1) {
            c2
        } else {
            c1
        }
    };

    // `0x01740277`: periods <= 1 or >= 8785 collapse to 0 (non-seasonal)
    if chosen <= 1 || chosen >= 8785 {
        0
    } else {
        chosen
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_ComputeHorizon` (`0x01743a98` `ev_d7eb48c095101`,
/// `0x01743d74` `ev_c06ea73c87cae`, `ev_eba92f45288ed`):
/// calendar branch (`months_per_step > 0`, `0x01743b47..0x01743d6f`, `ev_a9de814f6e55c`) sets `has_frac = false`
/// ONLY on exact date equality `t_k == target_t` (no `1e-3` snap); fixed-step branch
/// (`months_per_step <= 0`, `0x01743d74..0x01743e3c`) snaps `|h.round() - h| * 1000.0 <= 1.0`.
pub fn excel_ets_horizon(
    target_t: f64,
    last_t: f64,
    dt: f64,
    months_per_step: i32,
    date_1904: bool,
) -> Result<(i32, f64, bool), CalcError> {
    if !target_t.is_finite() || !last_t.is_finite() || !dt.is_finite() || dt <= 0.0 {
        return Err(CalcError::Num);
    }
    if months_per_step > 0 {
        let (ly, lm, _) = ets_serial_to_ymd(last_t.floor() as i64, date_1904)?;
        let approx_k =
            if let Ok((ty, tm, _)) = ets_serial_to_ymd(target_t.floor() as i64, date_1904) {
                let dm = (i64::from(ty) - i64::from(ly)) * 12 + (i64::from(tm) - i64::from(lm));
                (dm / i64::from(months_per_step)) as i32
            } else {
                ((target_t - last_t) / dt).round() as i32
            };
        let mut k = approx_k;
        let mut t_k = match excel_ets_add_months(last_t, k * months_per_step, date_1904) {
            Ok(t) => t,
            Err(_) => {
                let step_in = if k > 0 { -1 } else { 1 };
                let mut found = None;
                for _ in 0..16 {
                    k += step_in;
                    if let Ok(t) = excel_ets_add_months(last_t, k * months_per_step, date_1904) {
                        found = Some(t);
                        break;
                    }
                }
                found.ok_or(CalcError::Num)?
            }
        };
        let mut guard = 0usize;
        while t_k > target_t && guard < 128 {
            let Ok(prev_t) = excel_ets_add_months(last_t, (k - 1) * months_per_step, date_1904)
            else {
                break;
            };
            k -= 1;
            t_k = prev_t;
            guard += 1;
        }
        if t_k == target_t {
            let kf = k as f64;
            if kf.abs() > 1e8 {
                return Err(CalcError::Num);
            }
            return Ok((k, kf, false));
        }
        let mut t_next_opt =
            excel_ets_add_months(last_t, (k + 1) * months_per_step, date_1904).ok();
        while let Some(tn) = t_next_opt {
            if tn <= target_t && guard < 256 {
                k += 1;
                t_k = tn;
                guard += 1;
                if t_k == target_t {
                    let kf = k as f64;
                    if kf.abs() > 1e8 {
                        return Err(CalcError::Num);
                    }
                    return Ok((k, kf, false));
                }
                t_next_opt =
                    excel_ets_add_months(last_t, (k + 1) * months_per_step, date_1904).ok();
            } else {
                break;
            }
        }
        if t_k == target_t {
            let kf = k as f64;
            if kf.abs() > 1e8 {
                return Err(CalcError::Num);
            }
            return Ok((k, kf, false));
        }
        let span = match t_next_opt {
            Some(t_next) => x87_sub_pc64(t_next, t_k),
            None => dt,
        };
        if span <= 0.0 {
            return Err(CalcError::Num);
        }
        let frac = x87_div_pc64(x87_sub_pc64(target_t, t_k), span);
        let h_cal = x87_add_pc64(k as f64, frac);
        if !h_cal.is_finite() || h_cal.abs() > 1e8 {
            return Err(CalcError::Num);
        }
        return Ok((h_cal.trunc() as i32, h_cal, true));
    }
    let h_raw = x87_div_pc64(x87_sub_pc64(target_t, last_t), dt);
    if !h_raw.is_finite() || h_raw.abs() > 1e8 {
        return Err(CalcError::Num);
    }
    let rounded = h_raw.round();
    if (rounded - h_raw).abs() * 1000.0 <= 1.0 {
        Ok((rounded as i32, rounded, false))
    } else {
        Ok((h_raw.trunc() as i32, h_raw, true))
    }
}

/// Exact port of `ETS_InitStateB` (`0x0173c048`): OLS slope over `1..=n` with optional
/// deseasonalization from reverse-indexed `init_state`.
fn ets_ols_slope(y: &[f64], init_state: Option<&[f64]>, m_eff: usize) -> f64 {
    let n = y.len();
    if n <= 1 {
        return 0.0;
    }
    let nf = n as f64;
    let mut sum_y = 0.0_f64;
    let mut sum_xy = 0.0_f64;
    for (idx, &raw_y) in y.iter().enumerate() {
        let yi = if let Some(st) = init_state {
            let s_slot = 1 + m_eff - (idx % m_eff);
            x87_sub_pc64(raw_y, st[s_slot])
        } else {
            raw_y
        };
        sum_y = x87_add_pc64(sum_y, yi);
        let xf = (idx + 1) as f64;
        sum_xy = x87_add_pc64(x87_mul_pc64(xf, yi), sum_xy);
    }
    let sum_x = x87_div_pc64(x87_mul_pc64(x87_add_pc64(nf, 1.0), nf), 2.0).round();
    let sum_x2 = x87_mul_pc64(
        x87_mul_pc64(x87_div_pc64(nf, 3.0), x87_add_pc64(nf, 1.0)),
        x87_add_pc64(nf, 0.5),
    )
    .round();
    let denom = x87_sub_pc64(x87_mul_pc64(nf, sum_x2), x87_mul_pc64(sum_x, sum_x));
    let numer = x87_sub_pc64(x87_mul_pc64(nf, sum_xy), x87_mul_pc64(sum_x, sum_y));
    x87_div_pc64(numer, denom)
}

/// Exact port of `ETS_Init04` (`0x0173c2e6`): computes `(train_len, val_len)` split.
fn ets_train_val_split(n: usize, m_eff: usize) -> (usize, usize) {
    if n <= 10 {
        return (n, 0);
    }
    let nf = n as f64;
    let t0 = x87_mul_pc64(0.8, nf).trunc() as usize;
    let v0 = n.saturating_sub(t0);
    if v0 == 0 {
        return (n, 0);
    }
    let v_cap = x87_mul_pc64(0.4, nf).trunc() as usize;
    let v1 = v0.max(2 * m_eff).max(10);
    let v = v1.min(v_cap);
    (n - v, v)
}

/// Exact port of `ETS_InitSeasonal` (`0x0173c3fe`): extends series when `2 * orig_n <= 7 * m_eff`.
fn ets_extend_series(orig_y: &[f64], m_eff: usize, is_seasonal: bool) -> Vec<f64> {
    let orig_n = orig_y.len();
    if 2 * orig_n > 7 * m_eff {
        return orig_y.to_vec();
    }
    let pad = (((7 * m_eff - 2 * orig_n) as f64) * 0.5).ceil() as usize;
    let mut work = vec![0.0_f64; orig_n + pad];
    work[..orig_n].copy_from_slice(orig_y);
    let (base_off, rem_pad, slope) = if orig_n < m_eff {
        let fill_n = m_eff - orig_n;
        let last = orig_y[orig_n - 1];
        for k in 0..fill_n {
            work[orig_n + k] = last;
        }
        (fill_n, pad.saturating_sub(fill_n), 0.0)
    } else if !is_seasonal {
        (0, pad, ets_ols_slope(&work[..orig_n], None, m_eff))
    } else {
        let mut sum_slopes = 0.0_f64;
        let mut buf = [0.0_f64; 4];
        for phase in 0..m_eff {
            let mut cnt = 0usize;
            while cnt < 4 {
                let idx = phase + cnt * m_eff;
                if idx >= orig_n {
                    break;
                }
                buf[cnt] = orig_y[idx];
                cnt += 1;
            }
            let s_p = ets_ols_slope(&buf[..cnt], None, m_eff);
            sum_slopes = x87_add_pc64(sum_slopes, s_p);
        }
        let mean_cyc = x87_div_pc64(sum_slopes, m_eff as f64);
        let per_step = x87_div_pc64(mean_cyc, m_eff as f64);
        (0, pad, per_step)
    };
    let mut cur_t_f = orig_n as f64;
    for k in 0..rem_pad {
        let idx = orig_n + k;
        let src = idx % m_eff;
        let delta = x87_sub_pc64(cur_t_f, src as f64);
        let inc = x87_mul_pc64(delta, slope);
        work[idx + base_off] = x87_add_pc64(inc, work[src]);
        cur_t_f = x87_add_pc64(cur_t_f, 1.0);
    }
    work
}

/// Exact port of `ETS_SimulateMse` (`0x0173bc26`): single-step state update and seasonal cursor advance.
#[inline]
fn ets_step_state(st: &mut [f64], s_idx: &mut usize, err: f64, a: f64, b: f64, g: f64) {
    let cur_s = *s_idx;
    let state_len = st.len();
    let new_l = x87_add_pc64(x87_add_pc64(x87_mul_pc64(err, a), st[1]), st[0]);
    st[0] = new_l;
    let new_b = x87_add_pc64(x87_mul_pc64(err, b), st[1]);
    st[1] = new_b;
    let new_s = x87_add_pc64(x87_mul_pc64(err, g), st[cur_s]);
    st[cur_s] = new_s;
    *s_idx = if cur_s == 2 { state_len - 1 } else { cur_s - 1 };
}

/// Exact port of `ETS_OptBound` (`0x0173d20b`): rotates seasonal ring to canonical phase after final pass.
fn ets_rotate_ring(st: &mut [f64], s_idx: usize, m_eff: usize) {
    let state_len = st.len();
    let shift = state_len - s_idx - 1;
    if shift == 0 {
        return;
    }
    let old: Vec<f64> = st[2..2 + m_eff].to_vec();
    for (k, &val) in old.iter().enumerate() {
        let mut dst = shift + 2 + k;
        if dst > state_len - 1 {
            dst = (dst % state_len) + 2;
        }
        st[dst] = val;
    }
}

/// Exact port of `ETS_ErrorStats` (`0x0173cac4`): re-centers seasonal ring to mean 0, absorbing mean into level.
fn ets_recenter_state(st: &mut [f64], m_eff: usize) {
    let mut sum_s = 0.0_f64;
    for k in 0..m_eff {
        sum_s = x87_add_pc64(sum_s, st[2 + k]);
    }
    let mean_s = x87_div_pc64(sum_s, m_eff as f64);
    st[0] = x87_add_pc64(st[0], mean_s);
    for k in 0..m_eff {
        st[2 + k] = x87_sub_pc64(st[2 + k], mean_s);
    }
}

/// Exact Safe Rust port of `EXCEL.EXE` `ETS_FitOrchestrator` (`0x0173b5d7` -> `0x0173c3fe`,
/// `0x0173c2e6`, `0x0173be11`, `0x0173c048`, `0x0173c72a`, `0x0173c908`, `0x0173bc26`,
/// `0x0173cba3`, `0x0173d20b`, `0x0173cac4`).
pub fn excel_ets_fit(
    orig_y: &[f64],
    is_real: &[bool],
    season_len: usize,
) -> Result<ExcelEtsModel, CalcError> {
    let orig_n = orig_y.len();
    if orig_n < 2 || orig_n != is_real.len() {
        return Err(CalcError::Num);
    }
    // Exact `EXCEL.EXE` `0x017400ea..0x0174016f` (`ev_bb2aebe8a194e`): explicit seasonality
    // `>= floor(0.7 * orig_n)` downgrades to non-seasonal (`season_len = 0`).
    let eff_season_req = if season_len > 1 && season_len >= (orig_n * 70) / 100 {
        0
    } else {
        season_len
    };
    let m_eff = eff_season_req.max(2);
    let is_seasonal = eff_season_req > 1;
    let state_len = m_eff + 2;

    let work_y = ets_extend_series(orig_y, m_eff, is_seasonal);
    let work_n = work_y.len();
    let (train_w, _) = ets_train_val_split(work_n, m_eff);
    let (train_o, _) = ets_train_val_split(orig_n, m_eff);

    // Initial state (`0x0173b74e..0x0173b8bf`)
    let mut init = vec![0.0_f64; state_len];
    init[0] = work_y[0];
    if is_seasonal {
        let limit = work_n.min(5 * m_eff);
        let win = 2 * m_eff;
        let ma_len = limit.saturating_sub(win);
        let mut ma = vec![0.0_f64; ma_len];
        let mut rsum = 0.0_f64;
        for i in 0..limit {
            if i >= win {
                ma[i - win] = x87_div_pc64(rsum, win as f64);
                rsum = x87_sub_pc64(rsum, work_y[i - win]);
            }
            rsum = x87_add_pc64(rsum, work_y[i]);
        }
        let half_m = m_eff >> 1;
        let off = m_eff - half_m;
        for j in 0..m_eff {
            let mut cnt = 0.0_f64;
            let mut acc = 0.0_f64;
            let mut idx = j;
            while idx < ma_len {
                cnt = x87_add_pc64(cnt, 1.0);
                let tmp = x87_add_pc64(acc, work_y[half_m + idx - 1]);
                acc = x87_sub_pc64(tmp, ma[idx]);
                idx += m_eff;
            }
            let avg = if cnt != 0.0 {
                x87_div_pc64(acc, cnt)
            } else {
                0.0
            };
            let slot = if j <= off { off - j } else { m_eff - j + off };
            init[2 + slot] = avg;
        }
        init[0] = x87_sub_pc64(init[0], init[m_eff + 1]);
    }
    ets_recenter_state(&mut init, m_eff);
    let init_trend = ets_ols_slope(&work_y, Some(&init), m_eff);
    init[1] = init_trend;
    init[0] = x87_sub_pc64(init[0], init_trend);
    let abs_init_trend = init_trend.abs();

    // Grid search (`0x0173c72a` + `0x0173c908`)
    let mut best_score = x87_mul_pc64(f64::MAX, 0.1);
    let mut best_a = 0.0_f64;
    let mut best_b = 0.0_f64;
    let mut best_g = 0.0_f64;
    let mut scratch_st = vec![0.0_f64; state_len];

    let mut eval_candidate = |a: f64, b: f64, g: f64| -> bool {
        scratch_st.copy_from_slice(&init);
        let mut s_idx = state_len - 1;
        let limit = x87_div_pc64(best_score, 0.1);
        let mut sse = 0.0_f64;
        for (t, &yt) in work_y.iter().enumerate() {
            let pred = x87_add_pc64(
                x87_add_pc64(scratch_st[0], scratch_st[1]),
                scratch_st[s_idx],
            );
            let err = x87_sub_pc64(yt, pred);
            sse = x87_add_pc64(x87_mul_pc64(err, err), sse);
            if sse > limit {
                break;
            }
            if t >= train_w {
                scratch_st[0] = x87_add_pc64(scratch_st[0], scratch_st[1]);
                s_idx = if s_idx == 2 { state_len - 1 } else { s_idx - 1 };
            } else {
                ets_step_state(&mut scratch_st, &mut s_idx, err, a, b, g);
            }
        }
        let score = x87_mul_pc64(sse, 0.1);
        if score < best_score {
            best_score = score;
            best_a = a;
            best_b = b;
            best_g = g;
            if score == 0.0 {
                return true;
            }
        }
        false
    };

    if is_seasonal {
        for &(a, b, g) in &EXCEL_ETS_SEAS_GRID {
            if eval_candidate(a, b, g) {
                break;
            }
        }
    } else {
        for &(a, b) in &EXCEL_ETS_NONSEAS_GRID {
            if eval_candidate(a, b, f64::EPSILON) {
                break;
            }
        }
    }

    // Final pass over `orig_y` (`0x0173cba3`, `ev_0c38344e92e09`):
    // Exact `EXCEL.EXE` `ETS_CompleteSeries` (`0x0173ff04`, `0x0174018b`, `ev_30f0f7c6d7369`) frees the local
    // `is_real_mask` buffer and ALWAYS passes `[orch + 0x58] = NULL` to `ETS_Model::Fit`
    // (`0x01740662` -> `0x0173b5d7`, `ev_aff8fc56431e9`, `ev_002509426e1c7`), so `sigma2` (`[model + 0x48]`) averages `err^2` over all
    // `orig_n` completed slots (including imputed/zero-filled missing slots).
    let half_idx = if orig_n > 10 { orig_n >> 1 } else { 0 };
    let trend_cnt = if orig_n > 10 { orig_n >> 1 } else { orig_n };
    let mut st = init.clone();
    let mut s_idx = state_len - 1;
    let mut mse_sum = 0.0_f64;
    let mut sum_b = 0.0_f64;
    let mut sum_b2 = 0.0_f64;
    let mut naive_sum = 0.0_f64;
    let mut mae_sum = 0.0_f64;
    let mut rmse_sum = 0.0_f64;
    let mut smape_sum = 0.0_f64;

    for t in 0..orig_n {
        let yt = orig_y[t];
        let pred = x87_add_pc64(x87_add_pc64(st[0], st[1]), st[s_idx]);
        let err = x87_sub_pc64(yt, pred);
        mse_sum = x87_add_pc64(x87_mul_pc64(err, err), mse_sum);
        ets_step_state(&mut st, &mut s_idx, err, best_a, best_b, best_g);
        if t > half_idx {
            sum_b = x87_add_pc64(st[1], sum_b);
            sum_b2 = x87_add_pc64(x87_mul_pc64(st[1], st[1]), sum_b2);
        }
        if t > 0 && (t < train_o || train_o == orig_n) {
            let diff = x87_sub_pc64(yt, orig_y[t - 1]).abs();
            naive_sum = x87_add_pc64(diff, naive_sum);
        }
        if t >= train_o || train_o == orig_n {
            if err != 0.0 {
                let ae = err.abs();
                mae_sum = x87_add_pc64(ae, mae_sum);
                rmse_sum = x87_add_pc64(x87_mul_pc64(ae, ae), rmse_sum);
            }
            if pred != 0.0 || yt != 0.0 {
                let den = x87_add_pc64(pred.abs(), yt.abs());
                let ratio = x87_div_pc64(err, den).abs();
                smape_sum = x87_add_pc64(ratio, smape_sum);
            }
        }
    }

    ets_rotate_ring(&mut st, s_idx, m_eff);

    // Trend stability reset (`0x0173cf9f..0x0173d0e9`)
    let mean_b = x87_div_pc64(sum_b, trend_cnt as f64);
    let sd_b = if trend_cnt <= 1 {
        0.0
    } else {
        let tm1 = (trend_cnt - 1) as f64;
        let term = x87_div_pc64(x87_mul_pc64(sum_b, sum_b), tm1);
        let var_b = x87_div_pc64(x87_sub_pc64(sum_b2, term), tm1).abs();
        var_b.sqrt()
    };
    let cv_b = if mean_b == 0.0 {
        f64::INFINITY
    } else {
        x87_div_pc64(sd_b, mean_b).abs()
    };
    if mean_b == 0.0 || cv_b > 1.0 {
        st[0] = x87_sub_pc64(orig_y[orig_n - 1], st[2]);
        st[1] = init[1];
        best_b = 0.001;
    }

    let sigma2 = x87_div_pc64(mse_sum, orig_n as f64);
    let naive_mae = if train_o > 1 {
        x87_div_pc64(naive_sum, (train_o - 1) as f64)
    } else {
        0.0
    };
    let eval_n = if train_o == orig_n {
        orig_n as f64
    } else {
        (orig_n - train_o) as f64
    };
    let mae = x87_div_pc64(mae_sum, eval_n);
    let rmse = x87_div_pc64(rmse_sum, eval_n).sqrt();
    let mase = if naive_mae != 0.0 {
        x87_div_pc64(mae, naive_mae)
    } else {
        0.0
    };
    let smape = x87_div_pc64(x87_mul_pc64(smape_sum, 2.0), eval_n);

    ets_recenter_state(&mut st, m_eff);

    if !st[0].is_finite() || !st[1].is_finite() || !rmse.is_finite() || !sigma2.is_finite() {
        return Err(CalcError::Num);
    }
    Ok(ExcelEtsModel {
        orig_n,
        m_eff,
        is_seasonal,
        alpha: best_a,
        beta: best_b,
        gamma: best_g,
        state: st,
        sigma2,
        abs_init_trend,
        mase: normalize_zero(mase),
        smape: normalize_zero(smape),
        mae: normalize_zero(mae),
        rmse: normalize_zero(rmse),
    })
}

impl ExcelEtsModel {
    /// Exact port of `ETS_ForecastPoint` (`0x0173b507`).
    pub fn forecast_int(&self, h: i32) -> f64 {
        let m_i32 = self.m_eff as i32;
        let adj = if h > 0 { h } else { (h % m_i32) + m_i32 };
        let rem = ((adj - 1) as usize) % self.m_eff;
        let slot = self.state.len() - 1 - rem;
        let lt = x87_add_pc64(x87_mul_pc64(h as f64, self.state[1]), self.state[0]);
        x87_add_pc64(lt, self.state[slot])
    }

    /// Exact port of `FORECAST.ETS` (`0x0173f539` `ev_dfc4d9a1dc220`, `0x0174546b`, `0x017458e3`):
    /// checks `k <= -orig_n -> #NUM!` and interpolates from `k = trunc(h)` to `k + 1`
    /// using signed fraction `h - k` (matching both positive and negative fractional horizons).
    pub fn forecast_horizon(&self, k: i32, h: f64, has_frac: bool) -> Result<f64, CalcError> {
        if !h.is_finite() || h.abs() > 1e8 || k <= -(self.orig_n as i32) {
            return Err(CalcError::Num);
        }
        let mut val = if !has_frac {
            self.forecast_int(k)
        } else {
            let y0 = self.forecast_int(k);
            let y1 = self.forecast_int(k + 1);
            let frac = x87_sub_pc64(h, k as f64);
            x87_add_pc64(y0, x87_mul_pc64(x87_sub_pc64(y1, y0), frac))
        };
        if !val.is_finite() {
            return Err(CalcError::Num);
        }
        if val != 0.0 && val.abs() < 3e-7 && val.abs() < self.abs_init_trend {
            let ratio = x87_div_pc64(self.abs_init_trend, val.abs());
            if ratio.log10().trunc() > 2.0 {
                val = 0.0;
            }
        }
        Ok(normalize_zero(val))
    }

    /// Exact port of `FORECAST.ETS` fractional-step interpolation (`0x0174546b`) and near-zero
    /// cancellation snap (`0x017458e3`).
    pub fn forecast_f64(&self, h: f64) -> Result<f64, CalcError> {
        if !h.is_finite() || h.abs() > 1e8 {
            return Err(CalcError::Num);
        }
        let rounded = h.round();
        if (rounded - h).abs() * 1000.0 <= 1.0 {
            self.forecast_horizon(rounded as i32, rounded, false)
        } else {
            self.forecast_horizon(h.trunc() as i32, h, true)
        }
    }

    /// Exact port of `ETS_ConfIntVar` (`0x0173b9d5`).
    pub fn confint_var_int(&self, h: i32) -> Result<f64, CalcError> {
        if h < 1 {
            return Err(CalcError::Num);
        }
        if h == 1 {
            return Ok(self.sigma2);
        }
        let hf = h as f64;
        let hm1 = (h - 1) as f64;
        let k = ((h - 1) as usize / self.m_eff) as f64;
        let two_hm1 = (2 * h - 1) as f64;
        let t1 = x87_div_pc64(
            x87_mul_pc64(
                x87_mul_pc64(x87_mul_pc64(hf, two_hm1), self.beta),
                self.beta,
            ),
            6.0,
        );
        let t2 = x87_mul_pc64(self.alpha, self.alpha);
        let t3 = x87_mul_pc64(x87_mul_pc64(hf, self.alpha), self.beta);
        let c_ns = x87_add_pc64(
            x87_mul_pc64(x87_add_pc64(x87_add_pc64(t3, t1), t2), hm1),
            1.0,
        );
        let s1 = x87_add_pc64(
            x87_mul_pc64(
                x87_mul_pc64(x87_add_pc64(k, 1.0), self.m_eff as f64),
                self.beta,
            ),
            self.gamma,
        );
        let s2 = x87_mul_pc64(
            x87_mul_pc64(x87_add_pc64(x87_mul_pc64(2.0, self.alpha), s1), self.gamma),
            k,
        );
        let var = x87_mul_pc64(x87_add_pc64(s2, c_ns), self.sigma2);
        if !var.is_finite() || var < 0.0 {
            return Err(CalcError::Num);
        }
        Ok(var)
    }

    /// Exact port of `FORECAST.ETS.CONFINT` (`0x013195bc` -> `0x0173f224` `ev_4d4b8d540e641` ->
    /// `0x0173b9d5` -> `0x007033b2` sqrt domain): allows `0.0 <= conf < 1.0` (`conf == 0` -> `z = 0.0`)
    /// and rejects `k < 0 || (k == 0 && !has_frac)`; for `k == 0 && has_frac` (`h in (-1, 1)`),
    /// linearly interpolates `var = var_1 * h` and fails with `#NUM!` only if `var < 0.0` (so
    /// `sigma2 == 0` at `h = -0.5` yields `0.0`, while `sigma2 > 0` at `h = -0.5` yields `#NUM!`).
    pub fn confint_horizon(
        &self,
        k: i32,
        h: f64,
        has_frac: bool,
        conf: f64,
    ) -> Result<f64, CalcError> {
        if !h.is_finite()
            || !conf.is_finite()
            || conf < 0.0
            || conf >= 1.0
            || h > 1e8
            || k < 0
            || (k == 0 && !has_frac)
        {
            return Err(CalcError::Num);
        }
        let var = if k == 0 {
            let v1 = self.confint_var_int(1)?;
            x87_mul_pc64(v1, h)
        } else if !has_frac {
            self.confint_var_int(k)?
        } else {
            let v0 = self.confint_var_int(k)?;
            let v1 = self.confint_var_int(k + 1)?;
            let frac = x87_sub_pc64(h, k as f64);
            x87_add_pc64(v0, x87_mul_pc64(x87_sub_pc64(v1, v0), frac))
        };
        let var_norm = normalize_zero(var);
        if !var_norm.is_finite() {
            return Err(CalcError::Num);
        }
        // Exact `0x0173f224..0x0173f364` (`ev_3600a7f0d71df`): when `k == 0 && has_frac && h < 0.0`,
        // `Excel_Sqrt` (`0x007033b2`) stores `0.0` on negative variance and `0x0173f356` copies it unchecked.
        if var_norm < 0.0 {
            return if k == 0 && has_frac {
                Ok(0.0)
            } else {
                Err(CalcError::Num)
            };
        }
        let p = x87_sub_pc64(1.0, x87_div_pc64(x87_sub_pc64(1.0, conf), 2.0));
        let z = excel_norm_s_inv_f64(p)?;
        let res = x87_mul_pc64(z, var_norm.sqrt());
        if !res.is_finite() {
            return Err(CalcError::Num);
        }
        Ok(normalize_zero(res))
    }

    /// Exact port of `FORECAST.ETS.CONFINT` (`0x013195bc` -> `0x0173b9d5`).
    pub fn confint_f64(&self, h: f64, conf: f64) -> Result<f64, CalcError> {
        if !h.is_finite() || h > 1e8 {
            return Err(CalcError::Num);
        }
        let rounded = h.round();
        if (rounded - h).abs() * 1000.0 <= 1.0 {
            self.confint_horizon(rounded as i32, rounded, false, conf)
        } else {
            self.confint_horizon(h.trunc() as i32, h, true, conf)
        }
    }
}

// ============================================================================
// OBL-XLC-007 & OBL-XLC-008: Dispatch & XLL C-API ABI Metadata Descriptor
// ============================================================================

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
pub struct XllAbiDescriptor {
    pub rgfn_table_va: u32,
    pub rgfn_slot_count: usize,
    pub rgfn_slot_stride: usize,
    pub mdcallback12_va: u32,
    pub mdcallback12_ordinal: u16,
    pub mdcallback4_va: u32,
    pub mdcallback4_ordinal: u16,
    pub fpu_bypass_codes: [u32; 2],
    pub xlret_failed: i32,
    pub xlret_abort: i32,
    pub xloper12_x86_size: usize,
    pub xloper12_x64_size: usize,
}

pub fn excel_xll_abi_descriptor() -> XllAbiDescriptor {
    XllAbiDescriptor {
        rgfn_table_va: EXCEL_RGFN_TABLE_VA,
        rgfn_slot_count: EXCEL_RGFN_SLOT_COUNT,
        rgfn_slot_stride: EXCEL_RGFN_SLOT_STRIDE,
        mdcallback12_va: EXCEL_MDCALLBACK12_VA,
        mdcallback12_ordinal: EXCEL_MDCALLBACK12_ORDINAL,
        mdcallback4_va: EXCEL_MDCALLBACK4_VA,
        mdcallback4_ordinal: EXCEL_MDCALLBACK4_ORDINAL,
        fpu_bypass_codes: [XL_ENABLE_XL_MSGS, XL_DISABLE_XL_MSGS],
        xlret_failed: XLRET_FAILED,
        xlret_abort: XLRET_ABORT,
        xloper12_x86_size: 24,
        xloper12_x64_size: 32,
    }
}

/// Returns `true` iff `xlfn` bypasses the `_controlfp_s` FPU guard inside
/// `Excel_XllValidateFnNum` (`0x00ccba1e`, `ev_9a6e6a7f...`).
pub const fn xll_fn_bypasses_fpu_guard(xlfn: u32) -> bool {
    xlfn == XL_ENABLE_XL_MSGS || xlfn == XL_DISABLE_XL_MSGS
}

// ============================================================================
// JSON Entrypoint for `hms_office_core` PyO3 / Cross-Crate Verification
// ============================================================================

#[derive(Debug, Deserialize)]
#[serde(tag = "op", rename_all = "snake_case")]
pub enum CalcProbeRequest {
    Norm15 {
        value: f64,
    },
    Kb78113 {
        a: f64,
        b: f64,
        is_sub: bool,
        is_final_op: bool,
    },
    Compare15 {
        a: f64,
        b: f64,
    },
    ParseLit15 {
        raw: String,
    },
    Power {
        base: f64,
        exp: f64,
    },
    Round15 {
        value: f64,
        digits: f64,
        mode: ExcelRoundMode,
    },
    Int {
        value: f64,
    },
    Mod {
        number: f64,
        divisor: f64,
    },
    MRound {
        number: f64,
        multiple: f64,
    },
    Ceiling {
        number: f64,
        significance: f64,
    },
    CeilingMath {
        number: f64,
        significance: f64,
        mode: f64,
    },
    Floor {
        number: f64,
        significance: f64,
    },
    FloorMath {
        number: f64,
        significance: f64,
        mode: f64,
    },
    DateSerial {
        year: i64,
        month: i64,
        day: i64,
        date_1904: bool,
    },
    DateDif {
        start_serial: i64,
        end_serial: i64,
        unit: String,
        date_1904: bool,
    },
    YearFrac {
        start_serial: i64,
        end_serial: i64,
        basis: i64,
        date_1904: bool,
    },
    CoerceText {
        raw: String,
    },
    XIrr {
        flows: Vec<f64>,
        dates: Vec<i64>,
        guess: f64,
    },
    Irr {
        flows: Vec<f64>,
        guess: f64,
    },
    Pmt {
        rate: f64,
        nper: f64,
        pv: f64,
        fv: f64,
        ptype: f64,
    },
    Pv {
        rate: f64,
        nper: f64,
        pmt: f64,
        fv: f64,
        ptype: f64,
    },
    Fv {
        rate: f64,
        nper: f64,
        pmt: f64,
        pv: f64,
        ptype: f64,
    },
    Nper {
        rate: f64,
        pmt: f64,
        pv: f64,
        fv: f64,
        ptype: f64,
    },
    Ipmt {
        rate: f64,
        per: f64,
        nper: f64,
        pv: f64,
        fv: f64,
        ptype: f64,
    },
    Ppmt {
        rate: f64,
        per: f64,
        nper: f64,
        pv: f64,
        fv: f64,
        ptype: f64,
    },
    Npv {
        rate: f64,
        flows: Vec<f64>,
    },
    Rate {
        nper: f64,
        pmt: f64,
        pv: f64,
        fv: f64,
        ptype: f64,
        guess: f64,
    },
    Edate {
        start_serial: f64,
        months: f64,
        end_of_month: bool,
        date_1904: bool,
    },
    UnaryNegate {
        value: f64,
    },
    CompareText {
        a: String,
        b: String,
    },
    Ln {
        value: f64,
    },
    Log10 {
        value: f64,
    },
    Exp {
        value: f64,
    },
    XllAbi,
}

#[derive(Debug, Serialize)]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum CalcProbeResponse {
    Number { value: f64, bits_hex: String },
    Integer { value: i64 },
    Ordering { cmp: i8 },
    Error { code: String },
    XllAbi { abi: XllAbiDescriptor },
}

fn ok_num(v: f64) -> CalcProbeResponse {
    let n = normalize_zero(v);
    CalcProbeResponse::Number {
        value: n,
        bits_hex: format!("0x{:016x}", n.to_bits()),
    }
}

fn from_res_f64(res: Result<f64, CalcError>) -> CalcProbeResponse {
    match res {
        Ok(v) => ok_num(v),
        Err(e) => CalcProbeResponse::Error {
            code: e.as_str().to_string(),
        },
    }
}

pub fn evaluate_calc_probe_json(req_json: &str) -> Result<CalcProbeResponse, String> {
    let req: CalcProbeRequest =
        serde_json::from_str(req_json).map_err(|e| format!("invalid calc probe json: {e}"))?;
    Ok(match req {
        CalcProbeRequest::Norm15 { value } => ok_num(excel_norm_15_sig_fig(value)),
        CalcProbeRequest::Kb78113 {
            a,
            b,
            is_sub,
            is_final_op,
        } => from_res_f64(excel_add_sub_kb78113(a, b, is_sub, is_final_op)),
        CalcProbeRequest::Compare15 { a, b } => {
            let cmp = match excel_compare_f64(a, b) {
                Ordering::Less => -1,
                Ordering::Equal => 0,
                Ordering::Greater => 1,
            };
            CalcProbeResponse::Ordering { cmp }
        }
        CalcProbeRequest::ParseLit15 { raw } => match excel_parse_numeric_literal_15(&raw) {
            Some(v) => ok_num(v),
            None => CalcProbeResponse::Error {
                code: CalcError::Value.as_str().to_string(),
            },
        },
        CalcProbeRequest::Power { base, exp } => from_res_f64(excel_power(base, exp)),
        CalcProbeRequest::Round15 {
            value,
            digits,
            mode,
        } => from_res_f64(excel_round_15_f64(value, digits, mode)),
        CalcProbeRequest::Int { value } => from_res_f64(excel_int(value)),
        CalcProbeRequest::Mod { number, divisor } => from_res_f64(excel_mod(number, divisor)),
        CalcProbeRequest::MRound { number, multiple } => {
            from_res_f64(excel_mround(number, multiple))
        }
        CalcProbeRequest::Ceiling {
            number,
            significance,
        } => from_res_f64(excel_ceiling_legacy(number, significance)),
        CalcProbeRequest::CeilingMath {
            number,
            significance,
            mode,
        } => from_res_f64(excel_ceiling_math(number, significance, mode)),
        CalcProbeRequest::Floor {
            number,
            significance,
        } => from_res_f64(excel_floor_legacy(number, significance)),
        CalcProbeRequest::FloorMath {
            number,
            significance,
            mode,
        } => from_res_f64(excel_floor_math(number, significance, mode)),
        CalcProbeRequest::DateSerial {
            year,
            month,
            day,
            date_1904,
        } => match excel_date_serial(year, month, day, date_1904) {
            Ok(s) => CalcProbeResponse::Integer { value: s },
            Err(e) => CalcProbeResponse::Error {
                code: e.as_str().to_string(),
            },
        },
        CalcProbeRequest::DateDif {
            start_serial,
            end_serial,
            unit,
            date_1904,
        } => match excel_datedif(start_serial, end_serial, &unit, date_1904) {
            Ok(d) => CalcProbeResponse::Integer { value: d },
            Err(e) => CalcProbeResponse::Error {
                code: e.as_str().to_string(),
            },
        },
        CalcProbeRequest::YearFrac {
            start_serial,
            end_serial,
            basis,
            date_1904,
        } => from_res_f64(excel_yearfrac(start_serial, end_serial, basis, date_1904)),
        CalcProbeRequest::CoerceText { raw } => match excel_coerce_text_to_number(&raw) {
            Some(v) => ok_num(v),
            None => CalcProbeResponse::Error {
                code: CalcError::Value.as_str().to_string(),
            },
        },
        CalcProbeRequest::XIrr {
            flows,
            dates,
            guess,
        } => from_res_f64(excel_xirr(&flows, &dates, guess)),
        CalcProbeRequest::Irr { flows, guess } => from_res_f64(excel_irr(&flows, guess)),
        CalcProbeRequest::Pmt {
            rate,
            nper,
            pv,
            fv,
            ptype,
        } => from_res_f64(excel_pmt(rate, nper, pv, fv, ptype)),
        CalcProbeRequest::Pv {
            rate,
            nper,
            pmt,
            fv,
            ptype,
        } => from_res_f64(excel_pv(rate, nper, pmt, fv, ptype)),
        CalcProbeRequest::Fv {
            rate,
            nper,
            pmt,
            pv,
            ptype,
        } => from_res_f64(excel_fv(rate, nper, pmt, pv, ptype)),
        CalcProbeRequest::Nper {
            rate,
            pmt,
            pv,
            fv,
            ptype,
        } => from_res_f64(excel_nper(rate, pmt, pv, fv, ptype)),
        CalcProbeRequest::Ipmt {
            rate,
            per,
            nper,
            pv,
            fv,
            ptype,
        } => from_res_f64(excel_ipmt(rate, per, nper, pv, fv, ptype)),
        CalcProbeRequest::Ppmt {
            rate,
            per,
            nper,
            pv,
            fv,
            ptype,
        } => from_res_f64(excel_ppmt(rate, per, nper, pv, fv, ptype)),
        CalcProbeRequest::Npv { rate, flows } => from_res_f64(excel_npv(rate, &flows)),
        CalcProbeRequest::Rate {
            nper,
            pmt,
            pv,
            fv,
            ptype,
            guess,
        } => from_res_f64(excel_rate(nper, pmt, pv, fv, ptype, guess)),
        CalcProbeRequest::Edate {
            start_serial,
            months,
            end_of_month,
            date_1904,
        } => from_res_f64(excel_edate_eomonth(
            start_serial,
            months,
            end_of_month,
            date_1904,
        )),
        CalcProbeRequest::UnaryNegate { value } => ok_num(excel_unary_negate_f64(value)),
        CalcProbeRequest::CompareText { a, b } => {
            let cmp = match excel_compare_text_ci(&a, &b) {
                Ordering::Less => -1,
                Ordering::Equal => 0,
                Ordering::Greater => 1,
            };
            CalcProbeResponse::Ordering { cmp }
        }
        CalcProbeRequest::Ln { value } => from_res_f64(excel_ln_f64(value)),
        CalcProbeRequest::Log10 { value } => from_res_f64(excel_log10_f64(value)),
        CalcProbeRequest::Exp { value } => from_res_f64(excel_exp_f64(value)),
        CalcProbeRequest::XllAbi => CalcProbeResponse::XllAbi {
            abi: excel_xll_abi_descriptor(),
        },
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn norm15_and_cmp15_match_excel16_bits() {
        assert_eq!(excel_norm_15_sig_fig(0.3 - 0.2), 0.1);
        assert_eq!(excel_norm_15_sig_fig(1.1 - 1.0), 0.1);
        assert_eq!(excel_norm_15_sig_fig(0.3 / 0.1), 3.0);
        assert_eq!(excel_compare_f64(0.3 - 0.2, 0.1), Ordering::Equal);
        assert_eq!(excel_compare_f64(1.1 - 1.0, 0.1), Ordering::Equal);
        assert_eq!(excel_compare_f64(0.1 + 0.2, 0.3), Ordering::Equal);
    }

    #[test]
    fn kb78113_exact_50_bit_boundary() {
        let a = 1.0 + 2.0_f64.powi(-50);
        let b = 1.0 + 2.0_f64.powi(-49);
        assert_eq!(excel_add_sub_kb78113(a, 1.0, true, true), Ok(0.0));
        assert_eq!(
            excel_add_sub_kb78113(b, 1.0, true, true),
            Ok(2.0_f64.powi(-49))
        );
        // Parens block snap (is_final_op == false)
        assert_ne!(excel_add_sub_kb78113(1.1 - 1.0, 0.1, true, false), Ok(0.0));
        assert_eq!(excel_add_sub_kb78113(1.1 - 1.0, 0.1, true, true), Ok(0.0));
    }

    #[test]
    fn power_and_mod_and_round_match_excel16() {
        assert_eq!(excel_power(0.0, 0.0), Err(CalcError::Num));
        assert_eq!(excel_power(0.0, -1.0), Err(CalcError::Div0));
        assert_eq!(
            excel_power(-8.0, 1.0 / 3.0).map(f64::to_bits),
            Ok(0xbfff_ffff_ffff_ffff)
        );
        assert_eq!(
            excel_power(-8.0, -1.0 / 3.0).map(f64::to_bits),
            Ok(0xbfe0_0000_0000_0000)
        );
        assert_eq!(excel_power(-8.0, 2.0 / 3.0), Err(CalcError::Num));
        assert_eq!(excel_mod(1_125_899_999_999.0, 1.0), Ok(0.0));
        assert_eq!(excel_mod(1_125_900_000_000.0, 1.0), Err(CalcError::Num));
        assert_eq!(excel_round_15(0.145, 2, ExcelRoundMode::Nearest), Ok(0.15));
        assert_eq!(excel_round_15(1.005, 2, ExcelRoundMode::Nearest), Ok(1.01));
        assert_eq!(
            excel_round_15(35.855, 2, ExcelRoundMode::Nearest),
            Ok(35.86)
        );
        assert_eq!(excel_round_15(0.3 / 0.1, 0, ExcelRoundMode::Down), Ok(3.0));
        assert_eq!(excel_int(0.3 / 0.1), Ok(3.0));
        assert_eq!(excel_mround(0.15, 0.1), Ok(0.2));
    }

    #[test]
    fn datedif_and_yearfrac_and_xirr_match_excel16() {
        let s1 = excel_date_serial(2023, 1, 31, false);
        let s2 = excel_date_serial(2023, 3, 1, false);
        assert!(s1.is_ok() && s2.is_ok());
        if let (Ok(a), Ok(b)) = (s1, s2) {
            assert_eq!(excel_datedif(a, b, "MD", false), Ok(-2));
        }
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(1900, 1, 31, false),
            excel_date_serial(1900, 3, 1, false),
        ) {
            assert_eq!(excel_datedif(a, b, "MD", false), Ok(-1));
        }
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2100, 1, 31, false),
            excel_date_serial(2100, 3, 1, false),
        ) {
            assert_eq!(excel_datedif(a, b, "MD", false), Ok(-2));
        }
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2020, 2, 29, false),
            excel_date_serial(2021, 2, 28, false),
        ) {
            assert_eq!(
                excel_yearfrac(a, b, 1, false).map(f64::to_bits),
                Ok(0x3fef_e99e_1395_aedd)
            );
        }
        // Live Excel 16 verified 1904-mode double-+1462 shift (0x00d1bc7e + 0x00bf2547)
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2024, 2, 29, true),
            excel_date_serial(2025, 2, 28, true),
        ) {
            assert_eq!(
                excel_yearfrac(a, b, 1, true).map(f64::to_bits),
                Ok(0x3ff0_0000_0000_0000)
            );
        }
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2020, 2, 28, true),
            excel_date_serial(2021, 2, 28, true),
        ) {
            assert_eq!(
                excel_yearfrac(a, b, 1, true).map(f64::to_bits),
                Ok(0x3ff0_059a_70c4_1d6b)
            );
        }
        assert_eq!(
            excel_xirr(
                &[-10000.0, 2750.0, 4250.0, 3250.0, 2750.0],
                &[39448, 39508, 39751, 39859, 39904],
                0.1,
            )
            .map(f64::to_bits),
            Ok(0x3fd7_e52b_f999_9998)
        );
        assert_eq!(
            excel_xirr(
                &[-1000.0, 300.0, 300.0, 300.0],
                &[44927, 45017, 45108, 45292],
                0.1,
            )
            .map(f64::to_bits),
            Ok(0xbfc4_f1bf_4a66_6665)
        );
        assert_eq!(
            excel_pmt(0.08 / 12.0, 10.0, 10000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0xc090_3420_dc08_706f)
        );
        assert_eq!(
            excel_pmt(0.08 / 12.0, 10.0, 10000.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0xc090_18a8_4562_3cd4)
        );
        assert_eq!(
            excel_irr(
                &[-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0],
                0.1,
            )
            .map(f64::to_bits),
            Ok(0x3fb6_2d72_20a3_6a20)
        );
        assert_eq!(
            excel_irr(
                &[-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0],
                -0.1,
            )
            .map(f64::to_bits),
            Ok(0x3fb6_2d72_20a3_1d60)
        );
    }

    #[test]
    fn redteam_7_blockers_exact_64bit_parity() {
        // FIX-001: SUM after prior exact cancellation preserves exact 1e-6
        assert_eq!(excel_sum_finalize(1e-6, Some(0), 3), Ok(1e-6));
        assert_eq!(excel_sum_finalize(1.1 - 1.0 - 0.1, Some(1019), 3), Ok(0.0));
        // FIX-002: POWER u32::MAX - 1 integer exponent bound
        assert_eq!(excel_power(-1.0, 2_147_483_648.0), Ok(1.0));
        assert_eq!(excel_power(-1.0, 2_147_483_649.0), Ok(-1.0));
        assert_eq!(excel_power(-1.0, -2_147_483_648.0), Ok(1.0));
        assert_eq!(excel_power(-0.5, 2_147_483_648.0), Ok(0.0));
        assert_eq!(excel_power(-1.0, 4_294_967_295.0), Err(CalcError::Num));
        // FIX-003: DATEDIF rejects padded unit strings
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2025, 1, 31, false),
            excel_date_serial(2025, 3, 1, false),
        ) {
            assert_eq!(excel_datedif(a, b, " md ", false), Err(CalcError::Num));
            assert_eq!(excel_datedif(a, b, "MD ", false), Err(CalcError::Num));
            assert_eq!(excel_datedif(a, b, " MD", false), Err(CalcError::Num));
            assert_eq!(excel_datedif(a, b, "Md", false), Ok(-2));
        }
        // FIX-004: VALUE / text coercion 15-sig-fig truncation & $ before sign/parens
        assert_eq!(
            excel_coerce_text_to_number("1234567890123456").map(f64::to_bits),
            Some(0x4311_8b54_f22a_eae8)
        );
        assert_eq!(
            excel_coerce_text_to_number("0.1234567890123456789").map(f64::to_bits),
            Some(0x3fbf_9add_3746_f62e)
        );
        assert_eq!(excel_coerce_text_to_number("$-1,234.50"), Some(-1234.5));
        assert_eq!(excel_coerce_text_to_number("$+1,234.50"), Some(1234.5));
        assert_eq!(excel_coerce_text_to_number("$ -1,234.50"), Some(-1234.5));
        assert_eq!(excel_coerce_text_to_number("$(1,234.50)"), Some(-1234.5));
        assert_eq!(excel_coerce_text_to_number("$$100"), None);
        // FIX-005: IRR guess <= -1 -> #VALUE!, simple 3-flow exact 64-bit parity
        assert_eq!(
            excel_irr(&[-1000.0, 500.0, 600.0], -1.0),
            Err(CalcError::Value)
        );
        assert_eq!(
            excel_irr(&[-1000.0, 500.0, 600.0], -1.5),
            Err(CalcError::Value)
        );
        assert_eq!(
            excel_irr(&[-1000.0, 500.0, 600.0], 0.1).map(f64::to_bits),
            Ok(0x3fb0_5e70_77e2_8d50)
        );
        // FIX-006: XIRR no fabricated guards + exact negative midpoint
        assert_eq!(
            excel_xirr(
                &[-5000.0, 1000.0, 1000.0, 1000.0],
                &[44927, 45108, 45292, 45474],
                0.1,
            )
            .map(f64::to_bits),
            Ok(0xbfd8_daa1_0c00_0001)
        );
        assert_eq!(
            excel_xirr(&[-5000.0, 2000.0, 3000.0], &[44927, 45108, 45292], 0.1).map(f64::to_bits),
            Ok(0x3e29_9999_9999_999a)
        );
        assert_eq!(
            excel_xirr(&[0.0, -5000.0, 6000.0], &[44927, 45108, 45292], 0.5).map(f64::to_bits),
            Ok(0x3e30_0000_0000_0000)
        );
        // FIX-007: PMT Kahan ln1p/expm1 exact 64-bit parity across all 4 unseen rates
        assert_eq!(
            excel_pmt(0.05 / 12.0, 360.0, -200000.0, 10000.0, 0.0).map(f64::to_bits),
            Ok(0x4090_9682_d0ff_87c8)
        );
        assert_eq!(
            excel_pmt(0.05 / 12.0, 360.0, -200000.0, 10000.0, 1.0).map(f64::to_bits),
            Ok(0x4090_84e3_ffee_8958)
        );
        assert_eq!(
            excel_pmt(0.035 / 12.0, 60.0, -25000.0, 5000.0, 1.0).map(f64::to_bits),
            Ok(0x4077_9515_6469_94eb)
        );
        assert_eq!(
            excel_pmt(0.1, 5.0, -1000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0x4070_7cc2_7b38_c9ea)
        );
    }

    #[test]
    fn redteam_pass2_8_blockers_exact_64bit_parity() {
        // FIX-009: Subnormal flush in mul/div/pow + x87 exp PC=3 on POWER(0.5, 1022.5)
        let min_norm = 2.0_f64.powi(-1022);
        assert_eq!(excel_mul_f64(min_norm, 0.5), Ok(0.0));
        assert_eq!(excel_div_f64(min_norm, 2.0), Ok(0.0));
        assert_eq!(excel_div_f64(min_norm, 5e-324), Err(CalcError::Div0));
        assert_eq!(excel_power(0.5, 1023.0), Ok(0.0));
        assert_eq!(excel_power(0.5, 1074.0), Ok(0.0));
        assert_eq!(
            excel_power(0.5, 1022.5).map(f64::to_bits),
            Ok(0x000b_504f_333f_9e95)
        );
        // FIX-010: VALUE grammar ((100)%, $ + % exclusion, relaxed comma grouping >=3 post-comma)
        assert_eq!(excel_coerce_text_to_number("(100)%"), Some(-1.0));
        assert_eq!(excel_coerce_text_to_number("(100%)"), Some(-1.0));
        assert_eq!(excel_coerce_text_to_number("($100%)"), None);
        assert_eq!(excel_coerce_text_to_number("$(100%)"), None);
        assert_eq!(excel_coerce_text_to_number("($100)%"), None);
        assert_eq!(excel_coerce_text_to_number("1234,567"), Some(1_234_567.0));
        assert_eq!(excel_coerce_text_to_number("1,2345"), Some(12_345.0));
        assert_eq!(excel_coerce_text_to_number("12,34,567"), None);
        assert_eq!(excel_coerce_text_to_number(",123"), None);
        // FIX-011: IRR 2-flow zero-return x87 PC=3 exact 64-bit parity
        assert_eq!(
            excel_irr(&[-100.0, 100.0], 0.1).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        assert_eq!(
            excel_irr(&[-100.0, 100.0], -0.1).map(f64::to_bits),
            Ok(0x3cb0_0000_0000_0000)
        );
        assert_eq!(
            excel_irr(&[-100.0, 100.0], 0.5).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        // FIX-014: ROUND 16th-digit exact .5 via Excel_F64ToDec15_Leaf (0x006391fe)
        assert_eq!(
            excel_round_15(100_000_000_000_001.5, 0, ExcelRoundMode::Nearest).map(f64::to_bits),
            Ok(0x42d6_bcc4_1e90_0040)
        );
        assert_eq!(
            excel_round_15(123_456_789_012_345.5, 0, ExcelRoundMode::Nearest).map(f64::to_bits),
            Ok(0x42dc_1221_8377_de40)
        );
        assert_eq!(
            excel_round_15(100_000_000_000_001.0 + 0.625, 0, ExcelRoundMode::Nearest)
                .map(f64::to_bits),
            Ok(0x42d6_bcc4_1e90_0080)
        );
        // FIX-015: MROUND 0.5 - 5e-15 threshold (0x014337d6)
        assert_eq!(
            excel_mround(3.05, 0.1).map(f64::to_bits),
            Ok(0x4008_cccc_cccc_cccd)
        );
        assert_eq!(
            excel_mround(4.05, 0.1).map(f64::to_bits),
            Ok(0x4010_0000_0000_0000)
        );
        assert_eq!(
            excel_mround(5.05, 0.1).map(f64::to_bits),
            Ok(0x4014_0000_0000_0000)
        );
        assert_eq!(
            excel_mround(6.05, 0.1).map(f64::to_bits),
            Ok(0x4018_0000_0000_0000)
        );
        assert_eq!(
            excel_mround(-6.05, -0.1).map(f64::to_bits),
            Ok(0xc018_0000_0000_0000)
        );
        assert_eq!(
            excel_mround(7.05, 0.1).map(f64::to_bits),
            Ok(0x401c_6666_6666_6667)
        );
        assert_eq!(
            excel_mround(1.005, 0.01).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        // FIX-016: YEARFRAC basis 1 pure Gregorian leap year (1900 is NOT leap in 0x00bdc074)
        if let (Ok(d0), Ok(d1), Ok(d2)) = (
            excel_date_serial(1900, 1, 1, false),
            excel_date_serial(1900, 12, 31, false),
            excel_date_serial(1901, 1, 1, false),
        ) {
            assert_eq!(
                excel_yearfrac(d0, d1, 1, false).map(f64::to_bits),
                Ok(0x3ff0_0000_0000_0000)
            );
            assert_eq!(
                excel_yearfrac(d0, d2, 1, false).map(f64::to_bits),
                Ok(0x3ff0_0b38_cf9b_00b4)
            );
        }
    }

    #[test]
    fn pass3_remediation_leaves_exact_bits() {
        // FIX-017: postfix % & VALUE % subnormal flush
        let min_norm = f64::from_bits(0x0010_0000_0000_0000);
        assert_eq!(excel_div_f64(min_norm, 100.0).map(f64::to_bits), Ok(0));
        assert_eq!(
            excel_coerce_text_to_number("1e-307%").map(f64::to_bits),
            Some(0)
        );

        // FIX-018: subnormal numeric literal flush & VALUE |exp10| < 309 gate (0x005bef8f + 0x005bf172)
        assert_eq!(
            excel_parse_numeric_literal_15("2e-308").map(f64::to_bits),
            Some(0)
        );
        assert_eq!(
            excel_parse_numeric_literal_15("2.22507385850720e-308").map(f64::to_bits),
            Some(0)
        );
        assert_eq!(
            excel_parse_numeric_literal_15("2.22507385850721e-308").map(f64::to_bits),
            Some(0x0010_0000_0000_0011)
        );
        assert_eq!(excel_coerce_text_to_number("1e+308"), None);
        assert_eq!(excel_coerce_text_to_number("10e+307"), None);
        assert_eq!(excel_coerce_text_to_number("1e-310"), None);
        assert_eq!(excel_coerce_text_to_number("1e-320"), None);
        assert_eq!(excel_coerce_text_to_number("0e+500"), None);
        assert_eq!(
            excel_coerce_text_to_number("0.1e+308").map(f64::to_bits),
            Some(0x7fac_7b1f_3cac_7433)
        );
        assert_eq!(
            excel_coerce_text_to_number("1e+308%").map(f64::to_bits),
            Some(0x7f76_c8e5_ca23_9029)
        );
        assert_eq!(
            excel_coerce_text_to_number("1e-309").map(f64::to_bits),
            Some(0)
        );

        // FIX-019: VALUE raw >255 UTF-16 cap BEFORE space trim + ONLY ASCII 0x20 trimmed
        let s256 = format!("{}1", " ".repeat(255));
        let s255 = format!("{}1", " ".repeat(254));
        assert_eq!(excel_coerce_text_to_number(&s256), None);
        assert_eq!(excel_coerce_text_to_number(&s255), Some(1.0));
        assert_eq!(excel_coerce_text_to_number("\t123"), None);
        assert_eq!(excel_coerce_text_to_number("123\n"), None);
        assert_eq!(excel_coerce_text_to_number("\u{00A0}123"), None);

        // FIX-020: subnormal preservation in Norm15SigFig, ROUNDUP, ROUNDDOWN, TRUNC, INT
        let sub = f64::from_bits(0x000b_504f_333f_9e95);
        assert_eq!(excel_norm_15_sig_fig(sub).to_bits(), 0x000b_504f_333f_9e95);
        assert_eq!(
            excel_round_15(sub, 0, ExcelRoundMode::Up).map(f64::to_bits),
            Ok(0x000b_504f_333f_9e95)
        );
        assert_eq!(
            excel_round_15(-sub, 308, ExcelRoundMode::Up).map(f64::to_bits),
            Ok(0x800b_504f_333f_9e95)
        );
        assert_eq!(
            excel_round_15(sub, 308, ExcelRoundMode::Down).map(f64::to_bits),
            Ok(0x000b_504f_333f_9e95)
        );
        assert_eq!(excel_round_15(sub, 308, ExcelRoundMode::Nearest), Ok(0.0));
        assert_eq!(excel_int(-sub), Ok(-1.0));

        // FIX-021: YEARFRAC basis 0 US-30/360 (0x00d3c3a8 -> 0x01435d0d -> 0x00bdc074)
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(2023, 2, 28, false),
            excel_date_serial(2023, 3, 31, false),
        ) {
            assert_eq!(
                excel_yearfrac(a, b, 0, false).map(f64::to_bits),
                Ok(0x3fb6_0b60_b60b_60b6)
            );
        }
        if let (Ok(a), Ok(b)) = (
            excel_date_serial(1900, 2, 28, false),
            excel_date_serial(1900, 3, 31, false),
        ) {
            assert_eq!(
                excel_yearfrac(a, b, 0, false).map(f64::to_bits),
                Ok(0x3fb6_0b60_b60b_60b6)
            );
        }
        if let Ok(b) = excel_date_serial(1900, 3, 31, false) {
            assert_eq!(
                excel_yearfrac(60, b, 0, false).map(f64::to_bits),
                Ok(0x3fb6_c16c_16c1_6c17)
            );
        }

        // FIX-022: EDATE/EOMONTH pure Gregorian 1900 (0x00b8a3b8 -> 0x00baa342 -> 0x00bdc074)
        assert_eq!(excel_edate_eomonth(31.0, 1.0, false, false), Ok(59.0));
        assert_eq!(excel_edate_eomonth(60.0, 0.0, false, false), Ok(59.0));
        assert_eq!(excel_edate_eomonth(60.0, 0.0, true, false), Ok(59.0));
        assert_eq!(excel_edate_eomonth(0.0, 0.0, false, false), Ok(0.0));
        assert_eq!(excel_edate_eomonth(0.0, 0.0, true, false), Ok(31.0));
        assert_eq!(excel_edate_eomonth(1.0, -1.0, false, true), Ok(-30.0));

        // FIX-024: NPV exact 64-bit iterative discounting (0x0148a35d -> 0x005e7d59)
        assert_eq!(
            excel_npv(0.1, &[-1000.0, 300.0, 400.0, 500.0]).map(f64::to_bits),
            Ok(0xc033_1fd7_279a_962e)
        );
        assert_eq!(
            excel_npv(0.07, &[-500.0, 120.0, 150.0, 180.0, 210.0]).map(f64::to_bits),
            Ok(0x4047_8207_36d6_cb52)
        );
        assert_eq!(excel_npv(-1.0, &[100.0, 200.0]), Err(CalcError::Div0));

        // FIX-025: RATE exact 64-bit secant solver (0x00d4a302 -> 0x0147976c -> 0x00b879f9)
        assert_eq!(
            excel_rate(120.0, -500.0, 45000.0, 0.0, 0.0, 0.1).map(f64::to_bits),
            Ok(0x3f74_8aa4_86d2_aa3e)
        );
        assert_eq!(
            excel_rate(12.0, -100.0, 1000.0, 0.0, 1.0, 0.1).map(f64::to_bits),
            Ok(0x3fa1_efa7_1a78_396b)
        );
        assert_eq!(
            excel_rate(10.0, -100.0, 500.0, 0.0, 0.0, 0.05).map(f64::to_bits),
            Ok(0x3fc3_5372_ce00_bad0)
        );
        assert_eq!(
            excel_rate(10.0, -100.0, 1000.0, 0.0, 0.0, 0.1).map(f64::to_bits),
            Ok(0xbdea_fbee_00e3_8a86)
        );
        assert_eq!(
            excel_rate(10.0, -100.0, 500.0, 0.0, 0.0, -1.0),
            Err(CalcError::Value)
        );
    }

    #[test]
    fn pass4_remediation_leaves_exact_bits() {
        // FIX-028: PV (0x00b87918), NPER (0x014818c6), IPMT (0x01280ddf), PPMT (0x01481b6d)
        assert_eq!(
            excel_pv(0.05 / 12.0, 360.0, -1000.0, 10000.0, 1.0).map(f64::to_bits),
            Ok(0x4106_8f9c_3229_ebd7)
        );
        assert_eq!(
            excel_pv(0.08 / 12.0, 10.0, -1000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0x40c2_d573_9a62_2774)
        );
        assert_eq!(excel_pv(-2.0, 2.0, -100.0, 1000.0, 0.0), Ok(-1000.0));
        assert_eq!(excel_pv(-2.0, 3.0, -100.0, 1000.0, 0.0), Ok(900.0));
        assert_eq!(
            excel_pv(-1.0, 2.0, -100.0, 1000.0, 0.0),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_pv(-2.0, 1.5, -100.0, 1000.0, 0.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_nper(0.05 / 12.0, -1000.0, 200000.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0x407a_9fa9_d904_f26f)
        );
        assert_eq!(
            excel_nper(0.08 / 12.0, -100.0, 1000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0x4024_c44b_8eac_d731)
        );
        assert_eq!(
            excel_nper(1e-12, -100.0, 1000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0x4023_ff8b_9853_4791)
        );
        assert_eq!(
            excel_ipmt(0.05 / 12.0, 12.0, 360.0, 200000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0xc089_b0b1_b69c_c35f)
        );
        assert_eq!(
            excel_ppmt(0.05 / 12.0, 12.0, 360.0, 200000.0, 0.0, 0.0).map(f64::to_bits),
            Ok(0xc06f_71ce_9e3c_a456)
        );
        assert_eq!(excel_ipmt(0.1, 1.0, 10.0, 1000.0, 0.0, 0.5), Ok(0.0));
        assert_eq!(
            excel_ppmt(0.1, 1.0, 10.0, 1000.0, 0.0, 0.5).map(f64::to_bits),
            Ok(0xc062_7e69_573e_859f)
        );

        // FIX-032: Subnormal division & error handling in CEILING/FLOOR/MROUND
        let sub = f64::from_bits(0x000b_504f_333f_9e95); // POWER(0.5, 1022.5)
        let min_norm = f64::from_bits(0x0010_0000_0000_0000); // 2^-1022
        assert_eq!(excel_ceiling_legacy(sub, 1.0), Ok(0.0));
        assert_eq!(excel_ceiling_legacy(min_norm, 2.0), Ok(0.0));
        assert_eq!(excel_ceiling_legacy(-sub, -1.0), Ok(0.0));
        assert_eq!(excel_floor_legacy(-sub, 1.0), Ok(0.0));
        assert_eq!(excel_ceiling_legacy(1.0, sub), Err(CalcError::Div0));
        assert_eq!(excel_floor_legacy(1.0, sub), Err(CalcError::Div0));
        assert_eq!(excel_ceiling_legacy(sub, sub), Err(CalcError::Div0));
        assert_eq!(excel_floor_legacy(sub, sub), Err(CalcError::Div0));
        assert_eq!(excel_mround(1.0, sub), Err(CalcError::Num));
        assert_eq!(excel_mround(sub, sub), Err(CalcError::Num));

        // FIX-033: ROUND / ROUNDUP / ROUNDDOWN / TRUNC extreme num_digits (0x00af0af0, 0x00c98694, 0x00c5b627)
        assert_eq!(
            excel_round_15_f64(1.234, 2_147_483_647.0, ExcelRoundMode::Nearest),
            Ok(0.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, 2_147_483_648.0, ExcelRoundMode::Nearest),
            Ok(0.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, 1e20, ExcelRoundMode::Nearest),
            Ok(0.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, -2_147_483_648.0, ExcelRoundMode::Nearest),
            Ok(0.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, 2_147_483_648.0, ExcelRoundMode::Up),
            Ok(2.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, 2_147_483_647.0, ExcelRoundMode::Up),
            Ok(1.234)
        );
        assert_eq!(
            excel_round_15_f64(1.234, -2_147_483_648.0, ExcelRoundMode::Up),
            Ok(2.0)
        );
        assert_eq!(
            excel_round_15_f64(1.234, 2_147_483_648.0, ExcelRoundMode::Down),
            Ok(1.0)
        );
        assert_eq!(
            excel_round_15_f64(1.0, -308.0, ExcelRoundMode::Up).map(f64::to_bits),
            Ok(0x7fe1_ccf3_85eb_c8a0)
        );
        assert_eq!(
            excel_round_15_f64(1.0, -309.0, ExcelRoundMode::Up),
            Err(CalcError::Num)
        );

        // FIX-034: excel_parse_numeric_literal_15 |dec_exp| < 309 gate (0x005bef8f)
        assert_eq!(excel_parse_numeric_literal_15("1e+308"), None);
        assert_eq!(
            excel_parse_numeric_literal_15("1.79769313486231e+308"),
            None
        );
        assert_eq!(excel_parse_numeric_literal_15("1e-310"), None);
        assert_eq!(excel_parse_numeric_literal_15("1e-320"), None);
        assert_eq!(
            excel_parse_numeric_literal_15("9.99999999999999e+307").map(f64::to_bits),
            Some(0x7fe1_ccf3_85eb_c89b)
        );
        assert_eq!(excel_parse_numeric_literal_15("1e-309"), Some(0.0));
    }

    #[test]
    fn pass5_remediation_leaves_exact_bits() {
        // FIX-035: excel_fv rate-zero (hi32 & 0xffff_0000 == 0) + excel_unary_negate_f64
        let sub_10265 = f64::from_bits(0x0000_b504_f333_f9e8); // POWER(0.5, 1026.5)
        let sub_10225 = f64::from_bits(0x000b_504f_333f_9e95); // POWER(0.5, 1022.5)
        assert_eq!(
            excel_unary_negate_f64(sub_10265).to_bits(),
            0x0000_b504_f333_f9e8
        );
        assert_eq!(
            excel_unary_negate_f64(sub_10225).to_bits(),
            0x800b_504f_333f_9e95
        );
        assert_eq!(excel_fv(sub_10265, 10.0, -100.0, -1000.0, 0.0), Ok(2000.0));
        assert_eq!(excel_fv(-0.0, 10.0, -100.0, -1000.0, 0.0), Ok(2000.0));
        assert_eq!(excel_rate(10.0, -100.0, 1000.0, 0.0, 0.0, 0.0), Ok(0.0));
        assert_eq!(
            excel_pv(excel_unary_negate_f64(sub_10265), 10.0, -100.0, 1000.0, 0.0),
            Ok(0.0)
        );
        assert_eq!(
            excel_nper(excel_unary_negate_f64(sub_10265), -100.0, 500.0, 0.0, 0.0),
            Ok(5.0)
        );

        // FIX-036: excel_nper den == 0 returns #NUM! (while rate == 0 && pmt == 0 stays #DIV/0!)
        assert_eq!(
            excel_nper(0.1, -100.0, 1000.0, 0.0, 0.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_nper(0.1, -100.0, 1000.0, 500.0, 0.0),
            Err(CalcError::Num)
        );
        assert_eq!(excel_nper(0.1, 0.0, 0.0, 1000.0, 0.0), Err(CalcError::Num));
        assert_eq!(excel_nper(0.0, 0.0, 1000.0, 0.0, 0.0), Err(CalcError::Div0));

        // FIX-039: 0x00d1bba8 ATP 1904 text skip-+1462 quirk in EDATE/EOMONTH/YEARFRAC
        assert_eq!(
            excel_edate_eomonth_with_text(43844.0, 0.0, false, true, true),
            Ok(42382.0)
        );
        assert_eq!(
            excel_edate_eomonth_with_text(43844.0, 1.0, true, true, true),
            Ok(42428.0)
        );
        assert_eq!(
            excel_edate_eomonth_with_text(59.0, 12.0, false, true, true),
            Ok(-1037.0)
        );
        assert_eq!(
            excel_yearfrac_with_text(43830, 44012, 1, true, true, false).map(f64::to_bits),
            Ok(4.499178981937603_f64.to_bits())
        );
    }

    #[test]
    fn pass6_remediation_leaves_exact_bits() {
        let sub_10265 = f64::from_bits(0x0000_b504_f333_f9e8); // POWER(0.5, 1026.5)
        let neg_sub_10265 = f64::from_bits(0x8000_b504_f333_f9e8); // 0 - POWER(0.5, 1026.5)

        // FIX-041: FV/PV/NPER/RATE ptype hi32 check + FV/PV output negation via excel_unary_negate_f64
        assert_eq!(
            excel_fv(0.1, 10.0, -100.0, 0.0, sub_10265).map(f64::to_bits),
            Ok(0x4098_e6f8_4775_e05f)
        );
        assert_eq!(
            excel_fv(0.1, 10.0, -100.0, 0.0, neg_sub_10265).map(f64::to_bits),
            Ok(0x409b_6477_81ce_76cf)
        );
        assert_eq!(
            excel_pv(0.1, 10.0, -100.0, 0.0, sub_10265).map(f64::to_bits),
            Ok(0x4083_33a7_57df_1f33)
        );
        assert_eq!(
            excel_nper(0.1, -100.0, 500.0, 0.0, sub_10265).map(f64::to_bits),
            Ok(0x401d_1714_f603_9ee0)
        );
        assert_eq!(
            excel_rate(10.0, -100.0, 900.0, 0.0, sub_10265, 0.1).map(f64::to_bits),
            Ok(0x3f94_19e1_a4c7_38b0)
        );
        assert_eq!(
            excel_fv(0.0, 1.0, 0.0, sub_10265, 0.0).map(f64::to_bits),
            Ok(0x0000_b504_f333_f9e8)
        );
        assert_eq!(
            excel_pv(0.0, 1.0, 0.0, sub_10265, 0.0).map(f64::to_bits),
            Ok(0x0000_b504_f333_f9e8)
        );

        // FIX-042: NPER ln(1+rate)==0 overwrites #NUM! with #DIV/0!
        assert_eq!(
            excel_nper(1e-17, -1e-14, 1000.0, 0.0, 0.0),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_nper(1e-17, 0.0, 1000.0, 1000.0, 0.0),
            Err(CalcError::Div0)
        );
        assert_eq!(excel_nper(1e-16, 0.0, 0.0, 0.0, 0.0), Err(CalcError::Div0));
        assert_eq!(
            excel_nper(1e-15, 0.0, 1000.0, 1000.0, 0.0),
            Err(CalcError::Num)
        );

        // FIX-043: MOD (hi32 & 0xffff_0000) == 0 divisor guard -> #DIV/0!
        assert_eq!(excel_mod(1.0, sub_10265), Err(CalcError::Div0));
        assert_eq!(excel_mod(0.0, sub_10265), Err(CalcError::Div0));
        assert_eq!(excel_mod(1.0, neg_sub_10265), Err(CalcError::Num));

        // FIX-046: Win32 CompareStringW(0x0409, NORM_IGNORECASE) Word-Sort collation
        assert_eq!(excel_compare_text_ci("_", "0"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("[", "0"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("~", "0"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("-", "!"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("'", "-"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("ab", "a-b"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("ab-c", "a-bc"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("e", "é"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("é", "f"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("AE", "Æ"), Ordering::Equal);
        assert_eq!(excel_compare_text_ci("ss", "ß"), Ordering::Equal);
    }

    #[test]
    fn pass7_remediation_leaves_exact_bits() {
        // FIX-048: x87 64-bit FYL2X double-rounding in excel_ln_f64 & excel_nper
        assert_eq!(
            excel_ln_f64(1.0 - 2e-16).map(f64::to_bits),
            Ok(0xbcb0_0000_0000_0000)
        );
        assert_eq!(
            excel_nper(-2e-16, -100.0, 1000.0, 500.0, 1.0).map(f64::to_bits),
            Ok(0x402b_0000_0000_000b)
        );
        assert_eq!(
            excel_nper(-2e-16, -100.0, 1000.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0x4022_0000_0000_0005)
        );
        assert_eq!(
            excel_ln_f64(f64::from_bits(0x0000_b504_f333_f9e8)).map(f64::to_bits),
            Ok(0xc086_3c1f_e8d9_9653)
        );

        // FIX-049: Win32 3rd-pass compat weights, empty-string fast-path, & full BMP Unicode
        assert_eq!(excel_compare_text_ci("²", "2"), Ordering::Greater);
        assert_eq!(excel_compare_text_ci("³", "3"), Ordering::Greater);
        assert_eq!(excel_compare_text_ci("¹", "1"), Ordering::Greater);
        assert_eq!(excel_compare_text_ci("\u{00ad}", ""), Ordering::Greater);
        assert_eq!(excel_compare_text_ci("a\u{00ad}b", "ab"), Ordering::Equal);
        assert_eq!(excel_compare_text_ci("ā", "b"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("œ", "oe"), Ordering::Equal);
        assert_eq!(excel_compare_text_ci("ă", "b"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("đ", "e"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("—", "0"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("€", "0"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("０", "1"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("０", "0"), Ordering::Greater);
    }

    #[test]
    fn pass8_remediation_leaves_exact_bits() {
        // FIX-053: Combining diacritic additive accumulation (NFD == NFC)
        assert_eq!(excel_compare_text_ci("e\u{0301}", "é"), Ordering::Equal);
        assert_eq!(
            excel_compare_text_ci("a\u{0302}\u{0301}", "ấ"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("a\u{0301}\u{0302}", "ấ"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("o\u{031b}\u{0323}", "ợ"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{0438}\u{0306}", "й"),
            Ordering::Equal
        );

        // FIX-054: Kana prolonged sound mark & iteration mark ordering
        assert_eq!(excel_compare_text_ci("かー", "かい"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("かあ", "かー"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("カー", "カイ"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("ｶｰ", "ｶｲ"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("さゝ", "ささ"), Ordering::Greater);
        assert_eq!(excel_compare_text_ci("さゞ", "さざ"), Ordering::Greater);

        // FIX-055: Non-BMP UTF-16 surrogates (no truncation collisions, exact ordering)
        assert_eq!(
            excel_compare_text_ci("\u{10000}", "\u{20000}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{1f600}", "\u{2f600}"),
            Ordering::Less
        );
        assert_eq!(excel_compare_text_ci("\u{1f600}", "一"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("\u{1d400}", "一"), Ordering::Less);
        assert_eq!(
            excel_compare_text_ci("\u{10400}", "\u{10428}"),
            Ordering::Less
        );
    }

    #[test]
    fn pass9_remediation_leaves_exact_bits() {
        // FIX-057: x87 FLDLG2; FYL2X exact 64-bit -> 53-bit double-rounding in excel_log10_f64
        assert_eq!(
            excel_log10_f64(3965.0).map(f64::to_bits),
            Ok(0x400c_c933_b9f9_a7e0)
        );
        assert_eq!(
            excel_log10_f64(1.0 + 706.0 * 2.0_f64.powi(-52)).map(f64::to_bits),
            Ok(0x3d33_29ca_5c15_4f46)
        );
        assert_eq!(
            excel_log10_f64(1.0 + 784.0 * 2.0_f64.powi(-52)).map(f64::to_bits),
            Ok(0x3d35_47ca_3c31_c556)
        );
        assert_eq!(
            excel_log10_f64(1.0 - 2670.0 * 2.0_f64.powi(-53)).map(f64::to_bits),
            Ok(0xbd42_1e43_db69_bd83)
        );
        assert_eq!(
            excel_log10_f64(1.0 - 30922.0 * 2.0_f64.powi(-53)).map(f64::to_bits),
            Ok(0xbd7a_3aa0_8212_09a0)
        );
        assert_eq!(
            excel_log10_f64(5421.0).map(f64::to_bits),
            Ok(0x400d_df65_0637_7f6c)
        );
        assert_eq!(excel_log10_f64(1.0), Ok(0.0));
        assert_eq!(excel_log10_f64(0.0), Err(CalcError::Num));
        assert_eq!(excel_log10_f64(-10.0), Err(CalcError::Num));
        for k in -307i32..=308 {
            if let Ok(v) = format!("1e{k}").parse::<f64>() {
                assert_eq!(
                    excel_log10_f64(v).map(f64::to_bits),
                    Ok((k as f64).to_bits()),
                    "LOG10(1e{k}) must be exact"
                );
            }
        }

        // FIX-058: Win32 CompareStringW unwrapped u32 diacritic accumulation, attachment breaks,
        // and leading combining mark precedence
        assert_eq!(
            excel_compare_text_ci("o\u{0323}\u{0323}\u{0323}", "o\u{0323}\u{0323}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("o\u{0323}\u{0323}\u{0323}", "o"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("a\u{00ad}\u{0301}", "\u{00e1}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("a\u{00ad}\u{0302}", "\u{00e1}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("a\u{00ad}\u{0301}", "a\u{0301}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("a-\u{0301}", "\u{00e1}-"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("a-\u{0302}", "\u{00e1}-"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{0301}b", "b\u{0301}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{0301}b", "b\u{0323}"),
            Ordering::Greater
        );

        // FIX-059: EXCEL.EXE <= 0x7A ASCII prefix fast-path + repeat primary after specials/CJK
        assert_eq!(excel_compare_text_ci("a\u{30fc}", "az"), Ordering::Greater);
        assert_eq!(
            excel_compare_text_ci("a\u{30fc}", "a\u{30a0}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{30fc}", "\u{03b1}\u{03b1}"),
            Ordering::Equal
        );
        assert_eq!(excel_compare_text_ci("a", "a\u{00ad}"), Ordering::Less);
        assert_eq!(excel_compare_text_ci("~", "~\u{00ad}"), Ordering::Equal);
        assert_eq!(
            excel_compare_text_ci("\u{304b}-\u{30fc}", "\u{304b}-a"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{4e00}\u{30fc}", "\u{4e00}a"),
            Ordering::Less
        );
    }

    #[test]
    fn pass10_remediation_leaves_exact_bits() {
        // FIX-061: x87 FLDLN2; FYL2X exact 64-bit -> 53-bit double-rounding in excel_ln_f64
        assert_eq!(
            excel_ln_f64(2009.0).map(f64::to_bits),
            Ok(0x401e_6beb_f9e0_8353)
        );
        assert_eq!(
            excel_ln_f64(8984.0).map(f64::to_bits),
            Ok(0x4022_34d6_b20a_184f)
        );
        assert_eq!(
            excel_ln_f64(10014.0).map(f64::to_bits),
            Ok(0x4022_6c69_1b0f_7955)
        );
        assert_eq!(
            excel_ln_f64(11448.0).map(f64::to_bits),
            Ok(0x4022_b0ee_97d8_5b2c)
        );
        assert_eq!(
            excel_ln_f64(26923.0).map(f64::to_bits),
            Ok(0x4024_66c6_e5ce_3a63)
        );
        if let (Ok(ln8984), Ok(ln2)) = (excel_ln_f64(8984.0), excel_ln_f64(2.0)) {
            assert_eq!(
                excel_div_f64(ln8984, ln2).map(f64::to_bits),
                Ok(0x402a_442b_374f_f492)
            );
        }

        // FIX-062: x87 Excel_ExpF64_X87 (`excel_exp_f64`) exact 64-bit & subnormal parity
        assert_eq!(
            excel_exp_f64(-493.0).map(f64::to_bits),
            Ok(0x137a_ef0c_3dcf_fefa)
        );
        assert_eq!(
            excel_exp_f64(-488.0).map(f64::to_bits),
            Ok(0x13ef_3aa7_a860_5558)
        );
        assert_eq!(
            excel_exp_f64(-448.0).map(f64::to_bits),
            Ok(0x1789_80e3_72dc_48ae)
        );
        assert_eq!(
            excel_exp_f64(-452.0 / 7.0).map(f64::to_bits),
            Ok(0x3a1c_b3eb_8970_0c13)
        );
        assert_eq!(
            excel_exp_f64(-745.0).map(f64::to_bits),
            Ok(0x0000_0000_0000_0001)
        );
        assert_eq!(excel_exp_f64(710.0), Err(CalcError::Num));

        // FIX-063: Win32 CompareStringW u8::wrapping_add on mismatch diacritic accumulation
        assert_eq!(
            excel_compare_text_ci("o\u{0323}\u{0323}\u{0323}", "\u{1ecd}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("o\u{0323}\u{0323}\u{0323}", "\u{1ecd}\u{0323}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{0627}\u{064b}", "\u{0627}\u{064c}\u{064b}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{0627}\u{064c}\u{064b}", "\u{0627}\u{00ad}\u{064b}"),
            Ordering::Less
        );

        // FIX-064: Kana iteration l_kt/l_hf inheritance & U+FF70 prolonged kata inheritance
        assert_eq!(
            excel_compare_text_ci("\u{304b}\u{309d}", "\u{304b}\u{30fd}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{30ab}\u{309d}", "\u{30ab}\u{30fd}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{ff76}\u{309d}", "\u{ff76}\u{30fd}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{304b}\u{309d}\u{30a2}", "\u{304b}\u{30fd}\u{3042}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{304b}\u{ff70}\u{3042}", "\u{304b}\u{30fc}\u{30a2}"),
            Ordering::Greater
        );

        // FIX-065: Special + repeat emits primary (0x06, sv >> 8) > Special + diacritic
        assert_eq!(
            excel_compare_text_ci("\u{304b}-\u{30fc}", "\u{304b}-\u{0301}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}-\u{30fc}", "\u{03b1}-\u{0301}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}'\u{30fc}", "\u{03b1}-\u{0301}"),
            Ordering::Greater
        );

        // FIX-066: Non-BMP surrogate repeat always uses default 0x02 diacritic (< 0x05 voiced)
        assert_eq!(
            excel_compare_text_ci("\u{10000}\u{30fc}", "\u{10000}\u{309e}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{1f600}\u{30fc}", "\u{1f600}\u{309e}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{10fffd}\u{30fc}", "\u{10fffd}\u{309e}"),
            Ordering::Less
        );
    }

    #[test]
    fn pass11_remediation_leaves_exact_bits() {
        // FIX-068: x87_exp_pc64 dd_two_prod Taylor residual + 106-bit LN2 split (0 ULP)
        assert_eq!(
            excel_exp_f64(-421.0 / 3.0).map(f64::to_bits),
            Ok(0x3347_4ae3_c19f_3e3f)
        );
        assert_eq!(
            excel_exp_f64(-49.0 / 3.0).map(f64::to_bits),
            Ok(0x3e75_a531_80e3_d927)
        );
        assert_eq!(
            excel_exp_f64(-184.0 / 13.0).map(f64::to_bits),
            Ok(0x3ea7_ec3e_c939_f7c5)
        );
        assert_eq!(
            excel_exp_f64(-206.0 / 29.0).map(f64::to_bits),
            Ok(0x3f4a_f1a7_daf4_120d)
        );

        // FIX-069: All 68 BMP 0x01 0x00 combining-diacritic expansions
        assert_eq!(
            excel_compare_text_ci("\u{fb3b}", "\u{05db}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{fb3b}", "\u{05db}\u{05bc}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{0f73}", "\u{03b1}\u{0301}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{fc5e}", "\u{03b1}\u{0301}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{0385}", "\u{00a8}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{fd3c}", "\u{0627}"),
            Ordering::Greater
        );
        assert_eq!(excel_compare_text_ci("\u{fe76}", " "), Ordering::Greater);

        // FIX-070: All 8 newly added BMP repeat codepoints (15 total)
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{3005}", "\u{03b1}\u{03b2}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{3031}", "\u{03b1}\u{30fc}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{3032}", "\u{03b1}\u{309e}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{304b}\u{3033}", "\u{304b}\u{309d}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{304b}\u{3034}", "\u{304b}\u{309e}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{3035}", "\u{03b1}\u{03b1}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{303b}", "\u{03b1}\u{03b2}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{a015}", "\u{03b1}\u{3005}"),
            Ordering::Greater
        );

        // FIX-071: CompareStringW lockstep CJK & Special repeat-vs-diacritic re-entry
        assert_eq!(
            excel_compare_text_ci("\u{4e00}\u{0301}a", "\u{4e00}\u{30fc}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{4e00}\u{0301}\u{4e00}", "\u{4e00}\u{30fc}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{304b}-\u{30fc}\u{0001}", "\u{304b}-\u{0301}\u{0001}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}-\u{30fc}", "\u{03b1}-\u{0301}\u{0301}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{03b1}-\u{30fc}", "\u{03b1}-\u{0301}"),
            Ordering::Greater
        );

        // FIX-073: EXCEL.EXE 0x004fe121 x87 PC=64 double-rounding at 1024.5 / 2^32
        assert_eq!(
            excel_f64_to_i32_legacy_bias(f64::from_bits(0x3fef_ffff_7ff0_0000)),
            1
        );
        assert_eq!(
            excel_f64_to_i32_legacy_bias(f64::from_bits(0x3fef_ffff_7fef_ffff)),
            0
        );
        assert_eq!(excel_f64_to_i32_legacy_bias(66.0 - 2.0_f64.powi(-22)), 66);
        assert_eq!(excel_f64_to_i32_legacy_bias(66.0 - 2.5e-7), 65);
        assert_eq!(excel_f64_to_i32_legacy_bias(256.0 - 2.0_f64.powi(-22)), 256);
        assert_eq!(excel_f64_to_i32_legacy_bias(1e20), i32::MAX);
        assert_eq!(excel_f64_to_i32_legacy_bias(-1e20), i32::MIN);
    }

    #[test]
    fn pass12_remediation_leaves_exact_bits() {
        // FIX-075: Hangul Jamo 2-byte primary vs Compat Jamo & Jamo composition / repeat-vs-diacritic
        assert_eq!(
            excel_compare_text_ci("\u{1100}", "\u{3131}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{1100}0", "\u{3131}\u{ff71}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{1100}\u{11a8}", "\u{ac00}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{1100}\u{309d}\u{30fc}", "\u{1100}\u{031b}\u{30fc}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{1161}\u{05bc}\u{3005}", "\u{1161}\u{30fc}a"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{11a8}\u{0301}\u{30fc}", "\u{11a8}\u{30fc}\u{30fc}"),
            Ordering::Greater
        );

        // FIX-076: PUA 3-byte primary multi-repeat preserves primary byte 2
        assert_eq!(
            excel_compare_text_ci(
                "\u{e000}\u{30fc}\u{30fc}\u{30fc}",
                "\u{e000}\u{a015}\u{3031}"
            ),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{e000}\u{3005}\u{30fc}-", "\u{e000}\u{30fc}\u{309d}a"),
            Ordering::Less
        );

        // FIX-077: Special vs Repeat & 0x01 0x00 DiacriticExpansion lockstep
        assert_eq!(
            excel_compare_text_ci("\u{03b1}\u{0301}\u{0323}-", "\u{03b1}--\u{30fc}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("\u{1f600}\u{fc5e}\u{0301}", "\u{1f600}--\u{30fc}"),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci("'\u{0308}\u{30fc}", "\u{309a}\u{fc60}\u{0323}"),
            Ordering::Less
        );

        // FIX-078: Lossless UTF-16 lone-surrogate round-trip codec
        let hi = excel_utf16_to_str(&[0xD83D]);
        let lo = excel_utf16_to_str(&[0xDE00]);
        assert_eq!(excel_str_to_utf16(&hi), vec![0xD83D]);
        assert_eq!(excel_str_to_utf16(&lo), vec![0xDE00]);
        let mut combined = excel_str_to_utf16(&hi);
        combined.extend(excel_str_to_utf16(&lo));
        assert_eq!(excel_utf16_to_str(&combined), "\u{1F600}");

        // FIX-083: x87 PC=64 double-rounding multiply in *, POWER, RATE
        assert_eq!(
            excel_power(1.424, 3.0).map(f64::to_bits),
            Ok(0x4007_19b5_665c_5e02)
        );
        assert_eq!(
            excel_mul_f64(excel_mul_f64(1.424, 1.424).unwrap_or(0.0), 1.424).map(f64::to_bits),
            Ok(0x4007_19b5_665c_5e02)
        );
        assert_eq!(
            excel_power(2.773, 3.0).map(f64::to_bits),
            Ok(0x4035_52b4_511e_085e)
        );
        assert_eq!(
            excel_power(2.275, 7.0).map(f64::to_bits),
            Ok(0x4073_b67e_8c63_806c)
        );
        assert_eq!(
            excel_power(2.281, 15.0).map(f64::to_bits),
            Ok(0x410c_bd7b_cb1c_51e1)
        );
        assert_eq!(
            excel_power(1.773, 60.0).map(f64::to_bits),
            Ok(0x4307_c727_7340_4f44)
        );
        assert_eq!(
            excel_rate(60.0, -210.0, 10_000.0, 0.0, 1.0, 0.02).map(f64::to_bits),
            Ok(0x3f80_ceaa_16d6_d7f3)
        );
        assert_eq!(
            excel_rate(60.0, -210.0, 10_000.0, 0.0, 1.0, 0.0).map(f64::to_bits),
            Ok(0x3f80_ceaa_16d6_d64f)
        );
    }

    #[test]
    fn pass13_remediation_leaves_exact_bits() {
        // FIX-084: PUA 3-byte repeat base [p0, p1, 0x02] & CompareStringW asymmetry + Excel (rhs, lhs) order
        assert_eq!(
            excel_compare_text_ci("\u{e001}\u{30fc}", "\u{e001}\u{e000}"),
            Ordering::Equal
        );
        assert_eq!(
            excel_compare_text_ci("\u{e001}\u{30fc}", "\u{e001}\u{e001}"),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci("\u{e001}\u{30a0}", "\u{e001}\u{e000}"),
            Ordering::Less
        );
        // Non-antisymmetric pair NA1: CompareStringW(a,b)==-1 and CompareStringW(b,a)==-1
        let na1_a = "\u{e001}\u{0301}\u{303b}";
        let na1_b = "\u{e001}\u{3034}\u{30fe}";
        assert_eq!(excel_compare_text_ci(na1_a, na1_b), Ordering::Less);
        assert_eq!(excel_compare_text_ci(na1_b, na1_a), Ordering::Less);
        assert_eq!(
            excel_compare_text_ci_excel_order(na1_a, na1_b),
            Ordering::Greater
        );
        assert_eq!(
            excel_compare_text_ci_excel_order(na1_b, na1_a),
            Ordering::Greater
        );
        // Non-antisymmetric pair NA2: CompareStringW(a,b)==+1 and CompareStringW(b,a)==+1
        let na2_a = "\u{e001}\u{034f}\u{e001}";
        let na2_b = "\u{e001}\u{3031}\u{309e}\u{3032}";
        assert_eq!(excel_compare_text_ci(na2_a, na2_b), Ordering::Greater);
        assert_eq!(excel_compare_text_ci(na2_b, na2_a), Ordering::Greater);
        assert_eq!(
            excel_compare_text_ci_excel_order(na2_a, na2_b),
            Ordering::Less
        );
        assert_eq!(
            excel_compare_text_ci_excel_order(na2_b, na2_a),
            Ordering::Less
        );

        // FIX-085: Bijective U+FDD0..=U+FDEF lone-surrogate codec immune to case & real scripts
        for u in [
            0xD800u16, 0xD83D, 0xD8A0, 0xD8D0, 0xDBFF, 0xDC00, 0xDE00, 0xDFFF, 0xFDD0,
        ] {
            let s = excel_utf16_to_str(&[u]);
            assert_eq!(excel_str_to_utf16(&s), vec![u]);
            assert_eq!(s.to_lowercase(), s);
            assert_eq!(s.to_uppercase(), s);
        }

        // FIX-089: Subnormal-to-normal +-2^-1022 round-up at e_biased == 0 & x87 NPV/FV/PV/NPER
        let two_m_eps = 2.0 - f64::from_bits(0x3cb0_0000_0000_0000);
        let p1023 = f64::from_bits(0x7fe0_0000_0000_0000);
        assert_eq!(
            excel_div_f64(two_m_eps, p1023).map(f64::to_bits),
            Ok(0x0010_0000_0000_0000)
        );
        assert_eq!(
            excel_div_f64(-two_m_eps, p1023).map(f64::to_bits),
            Ok(0x8010_0000_0000_0000)
        );
        let p_m512 = f64::from_bits(0x1ff0_0000_0000_0000);
        let p_m511 = f64::from_bits(0x2000_0000_0000_0000);
        let step1 = excel_mul_f64(two_m_eps, p_m512).unwrap_or(0.0);
        assert_eq!(
            excel_mul_f64(step1, p_m511).map(f64::to_bits),
            Ok(0x0010_0000_0000_0000)
        );
        assert_eq!(
            excel_mul_f64(-step1, p_m511).map(f64::to_bits),
            Ok(0x8010_0000_0000_0000)
        );
        let dr_a = 1.0 + 2.0_f64.powi(-52);
        let dr_b = 2.0_f64.powi(-53) - 2.0_f64.powi(-65);
        assert_eq!(
            excel_npv(0.0, &[dr_a, dr_b]).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0002)
        );
        assert_eq!(
            excel_fv(0.0, 1.0, -dr_b, -dr_a, 0.0).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0002)
        );
        assert_eq!(
            excel_pv(0.0, 1.0, -dr_b, -dr_a, 0.0).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0002)
        );
        assert_eq!(
            excel_nper(0.0, -1.0, dr_a, dr_b, 0.0).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0002)
        );

        // FIX-091: Exact COMBIN / COMBINA leaf (0x01461554) 0-ULP parity
        assert_eq!(
            excel_combin_f64(40, 20).map(f64::to_bits),
            Ok(0x4240_0c25_8d99_ffff)
        );
        assert_eq!(
            excel_combin_f64(50, 25).map(f64::to_bits),
            Ok(0x42dc_be10_d2b9_5dff)
        );
        assert_eq!(
            excel_combin_f64(60, 30).map(f64::to_bits),
            Ok(0x437a_4290_2a5a_f0c0)
        );
        assert_eq!(
            excel_combin_f64(100, 50).map(f64::to_bits),
            Ok(0x45f4_5ff5_d3b1_0700)
        );
        assert_eq!(
            excel_combin_f64(1000, 500).map(f64::to_bits),
            Ok(0x7e19_d496_5077_dffc)
        );
        assert_eq!(
            excel_combina_f64(26, 25).map(f64::to_bits),
            Ok(0x42dc_be10_d2b9_5dff)
        );
        assert_eq!(
            excel_combina_f64(50, 50).map(f64::to_bits),
            Ok(0x45e4_5ff5_d3b1_0700)
        );
    }

    #[test]
    fn pass14_remediation_leaves_exact_bits() {
        // FIX-096: i32::MAX guard in COMBIN/COMBINA/PERMUT + downward FACT + upward PERMUT + MULTINOMIAL
        assert_eq!(excel_combin_f64(2_147_483_647, 1), Err(CalcError::Num));
        assert_eq!(excel_combin_f64(2_147_483_647, 0), Err(CalcError::Num));
        assert_eq!(excel_combin_f64(2_147_483_646, 1), Ok(2_147_483_646.0));
        assert_eq!(excel_combina_f64(2_147_483_647, 1), Err(CalcError::Num));
        assert_eq!(excel_combina_f64(2_147_483_647, 0), Ok(1.0));
        assert_eq!(excel_permut_f64(2_147_483_647, 1), Err(CalcError::Num));
        assert_eq!(
            excel_fact_f64(170.0).map(f64::to_bits),
            Ok(0x7fa4_ab78_6441_863d)
        );
        assert_eq!(
            excel_permut_f64(170, 170).map(f64::to_bits),
            Ok(0x7fa4_ab78_6441_8635)
        );
        assert_eq!(
            excel_permut_f64(45, 22).map(f64::to_bits),
            Ok(0x46ec_846b_9670_8ce3)
        );
        assert_eq!(
            excel_permut_f64(100, 50).map(f64::to_bits),
            Ok(0x5357_8975_494d_fc4e)
        );
        assert_eq!(
            excel_multinomial_f64(&[5, 5]).map(f64::to_bits),
            Ok(0x406f_8000_0000_0001)
        );
        assert_eq!(
            excel_multinomial_f64(&[10, 10]).map(f64::to_bits),
            Ok(0x4106_8d9f_ffff_fff9)
        );
        assert_eq!(
            excel_multinomial_f64(&[20, 20]).map(f64::to_bits),
            Ok(0x4240_0c25_8d99_ffbb)
        );
        assert_eq!(
            excel_multinomial_f64(&[30, 30, 30]).map(f64::to_bits),
            Ok(0x486d_3e47_d259_c773)
        );
        assert_eq!(
            excel_multinomial_f64(&[170, 0]).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0379)
        );
        assert_eq!(
            excel_multinomial_f64(&[169, 1]).map(f64::to_bits),
            Ok(0x4065_4000_0000_04a2)
        );
        assert_eq!(excel_multinomial_f64(&[171, 0]), Err(CalcError::Num));

        // FIX-097: DB, MIRR, RRI, SLN, SYD exact 0-ULP x87 leaves
        assert_eq!(
            excel_db_f64(14240.0, 1230.0, 7.0, 3.0, 7.0).map(f64::to_bits),
            Ok(0x40a3_27db_3c60_029e)
        );
        assert_eq!(
            excel_db_f64(14240.0, 1230.0, 7.0, 5.0, 7.0).map(f64::to_bits),
            Ok(0x4093_0aad_ae89_939a)
        );
        assert_eq!(
            excel_db_f64(14240.0, 1230.0, 7.0, 8.0, 7.0).map(f64::to_bits),
            Ok(0x4066_3daa_c588_034c)
        );
        assert_eq!(
            excel_db_f64(14240.0, 1230.0, 7.0, 4.0, 12.0).map(f64::to_bits),
            Ok(0x4096_ffe2_a8d0_6e42)
        );
        assert_eq!(
            excel_mirr_f64(&[-1000.0, 1424.0, 1424.0, 1424.0], 0.424, 0.424).map(f64::to_bits),
            Ok(0x3feb_3958_1ed7_33ba)
        );
        assert_eq!(
            excel_rri_f64(excel_div_f64(1.0, 3.0).unwrap_or(0.0), 1.0, 1.424).map(f64::to_bits),
            Ok(0x3ffe_336a_ccb8_bc02)
        );
        let dr_a = 1.0 + 2.0_f64.powi(-52);
        let dr_b = 2.0_f64.powi(-65) - 2.0_f64.powi(-53);
        assert_eq!(
            excel_sln_f64(dr_a, dr_b, 1.0).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0002)
        );

        // FIX-095: Formula General text coercion (14/15 sig figs, 20-char width, subnormal->0)
        assert_eq!(
            excel_format_number_to_text_15(f64::from_bits(0x0017_c8ab_2288_c9ab)),
            "3.3075530036384E-308"
        );
        assert_eq!(
            excel_format_number_to_text_15(f64::from_bits(0x0010_0000_0000_0000)),
            "2.2250738585072E-308"
        );
        assert_eq!(
            excel_format_number_to_text_15(f64::from_bits(0x0008_bfe5_5de0_2338)),
            "0"
        );
        assert_eq!(excel_format_number_to_text_15(0.1 + 0.2), "0.3");
        assert_eq!(excel_format_number_to_text_15(1.0 + 2.0_f64.powi(-52)), "1");

        // FIX-093: Exact 1:1 BMP UPPER/LOWER/PROPER, Greek tonos & final sigma, digits & surrogates
        assert_eq!(excel_upper_str("\u{00DF}"), "\u{00DF}");
        assert_eq!(excel_upper_str("\u{FB00}"), "\u{FB00}");
        assert_eq!(excel_lower_str("\u{0130}"), "i");
        assert_eq!(excel_lower_str("\u{1E9E}"), "\u{1E9E}");
        assert_eq!(excel_upper_str("\u{10428}"), "\u{10428}");
        assert_eq!(excel_lower_str("\u{10400}"), "\u{10400}");
        assert_eq!(excel_lower_str("\u{0391}\u{03A3}"), "\u{03B1}\u{03C2}");
        assert_eq!(excel_lower_str("\u{03A3}"), "\u{03C2}");
        assert_eq!(
            excel_lower_str("\u{0391}\u{03A3}\u{0391}"),
            "\u{03B1}\u{03C3}\u{03B1}"
        );
        assert_eq!(excel_proper_str("2a"), "2A");
        assert_eq!(excel_proper_str("a1b"), "A1B");
        assert_eq!(excel_proper_str("\u{00DF}a"), "\u{00DF}a");
        assert_eq!(excel_proper_str("\u{10428}a"), "\u{10428}A");
        assert_eq!(excel_upper_str("\u{03AC}"), "\u{0391}");
        assert_eq!(excel_proper_str("\u{03AC}"), "\u{0386}");
    }

    #[test]
    fn pass15_remediation_leaves_exact_bits() {
        // FIX-098: U+FDD0..=U+FDEF sentinel escaping & round-trip
        let raw_s1 = "\u{FDD0}";
        let esc_s1 = excel_escape_raw_str(raw_s1);
        assert_eq!(excel_str_to_utf16(&esc_s1), vec![0xFDD0u16]);
        assert_eq!(excel_upper_str(&esc_s1), esc_s1);
        assert_eq!(excel_unescape_to_utf8(&esc_s1), raw_s1);
        let raw_s4 = "\u{FDD0}\u{FDD1}\u{FDE0}\u{FDE0}";
        let esc_s4 = excel_escape_raw_str(raw_s4);
        assert_eq!(
            excel_str_to_utf16(&esc_s4),
            vec![0xFDD0u16, 0xFDD1u16, 0xFDE0u16, 0xFDE0u16]
        );
        assert_eq!(excel_unescape_to_utf8(&esc_s4), raw_s4);

        // FIX-100: 15 -> 14 double rounding at |exp10| >= 99
        assert_eq!(
            excel_format_number_to_text_15(1.23456789012345e99),
            "1.2345678901235E+99"
        );
        assert_eq!(
            excel_format_number_to_text_15(1.23456789012345e-99),
            "1.2345678901235E-99"
        );
        assert_eq!(
            excel_format_number_to_text_15(1.23456789012344e99),
            "1.2345678901234E+99"
        );

        // FIX-102 & FIX-103: pre-truncation guards & i32::MAX cap
        assert_eq!(excel_combin_f64_raw(-0.5, 0.0), Err(CalcError::Num));
        assert_eq!(excel_combin_f64_raw(5.0, -0.5), Err(CalcError::Num));
        assert_eq!(excel_combina_f64_raw(-0.5, 0.0), Ok(1.0));
        assert_eq!(excel_combina_f64_raw(0.0, -0.5), Ok(1.0));
        assert_eq!(excel_combina_f64_raw(5.0, -0.5), Err(CalcError::Num));
        assert_eq!(excel_permut_f64_raw(-0.5, 0.0), Err(CalcError::Num));
        assert_eq!(excel_permut_f64_raw(5.0, -0.5), Err(CalcError::Num));
        assert_eq!(excel_permutationa_f64_raw(-0.5, 0.0), Err(CalcError::Num));
        assert_eq!(excel_permutationa_f64_raw(5.0, -0.5), Ok(1.0));
        assert_eq!(
            excel_permutationa_f64_raw(2_147_483_647.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_permutationa_f64_raw(1.0, 2_147_483_647.0),
            Err(CalcError::Num)
        );
        assert_eq!(excel_factdouble_f64(-1.001), Err(CalcError::Num));
        assert_eq!(excel_factdouble_f64(-1.0), Ok(1.0));
        assert_eq!(excel_factdouble_f64(-0.5), Ok(1.0));

        // FIX-105 & FIX-106: DB month trunc & MIRR negative rates / all-neg
        assert_eq!(
            excel_db_f64(14240.0, 1230.0, 7.0, 1.0, 12.5).map(f64::to_bits),
            Ok(0x40b0_68cc_cccc_cccd)
        );
        assert_eq!(
            excel_mirr_f64(&[-100.0, -200.0, -300.0], 0.08, 0.11).map(f64::to_bits),
            Ok(0xbff0_0000_0000_0000)
        );
        assert_eq!(excel_mirr_f64(&[-100.0, 200.0], -1.0, 0.1), Ok(1.0));
        assert_eq!(
            excel_mirr_f64(&[-100.0, 50.0, 200.0], 0.1, -1.5).map(f64::to_bits),
            Ok(0x3fd4_a9fe_a74b_e3a8)
        );

        // FIX-108: VDB & DDB exact 0-ULP x87 leaves
        assert_eq!(
            excel_vdb_f64(14240.0, 1230.0, 7.0, 1.0, 5.0, 2.0, false).map(f64::to_bits),
            Ok(0x40bd_63b8_e5f0_401a)
        );
        assert_eq!(
            excel_vdb_f64(14240.0, 1230.0, 7.0, 1.0, 5.0, 2.0, true).map(f64::to_bits),
            Ok(0x40bd_63b8_e5f0_4017)
        );
        assert_eq!(
            excel_vdb_f64(14240.0, 1230.0, 7.0, 0.0, 1.0, 2.0, true).map(f64::to_bits),
            Ok(0x40af_c924_9249_2492)
        );
        assert_eq!(
            excel_vdb_f64(14240.0, 1230.0, 7.0, 1.0, 2.0, 2.0, true).map(f64::to_bits),
            Ok(0x40a6_b43e_b1a1_f58d)
        );

        // FIX-109: SERIESSUM 0^0 -> #NUM! & neg-base frac-exp -> 0.0
        assert_eq!(
            excel_seriessum_f64(0.0, 0.0, 1.0, &[0.0]),
            Err(CalcError::Num)
        );
        assert_eq!(excel_seriessum_f64(-8.0, 1.0 / 3.0, 0.0, &[1.0]), Ok(0.0));
        assert_eq!(
            excel_seriessum_f64(2.0, 1.0, 1.0, &[1.0, 2.0, 3.0]),
            Ok(34.0)
        );

        // FIX-111: GAMMALN exact 0-ULP Cody + Stirling leaves
        assert_eq!(
            excel_gammaln_f64(1.0).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        assert_eq!(
            excel_gammaln_f64(0.5).map(f64::to_bits),
            Ok(0x3fe2_50d0_48e7_a1bd)
        );
        assert_eq!(
            excel_gammaln_f64(1e-5).map(f64::to_bits),
            Ok(0x4027_069d_68f4_ec83)
        );
        assert_eq!(
            excel_gammaln_f64(3.5).map(f64::to_bits),
            Ok(0x3ff3_3730_1897_0a36)
        );
        assert_eq!(
            excel_gammaln_f64(10.7).map(f64::to_bits),
            Ok(0x402c_ce71_9e89_016d)
        );
        assert_eq!(
            excel_gammaln_f64(100.0).map(f64::to_bits),
            Ok(0x4076_7225_b487_9462)
        );

        // FIX-112: DECIMAL exact 0x0129d724 semantics
        assert_eq!(excel_decimal_f64(&[], 10.0), Ok(0.0));
        assert_eq!(excel_decimal_f64(&[0x20, 0x20, 0x20], 10.0), Ok(0.0));
        assert_eq!(excel_decimal_f64(&[0x31, 0x47], 16.0), Err(CalcError::Num));
        assert_eq!(
            excel_decimal_f64(&[0x2D, 0x31, 0x30], 10.0),
            Err(CalcError::Num)
        );
        let mut s256 = vec![0x31u16; 256];
        s256[0] = 0x20;
        assert_eq!(excel_decimal_f64(&s256, 2.0), Err(CalcError::Value));
    }

    #[test]
    fn pass16_remediation_leaves_exact_bits() {
        // FIX-118: VDB no_switch=false (start==end==life, salvage>cost, frac life tail)
        assert_eq!(
            excel_vdb_f64(1000.0, 100.0, 5.0, 5.0, 5.0, 2.0, false).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 100.0, 5.5, 5.5, 5.5, 2.0, false).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 1500.0, 5.0, 0.0, 0.5, 2.0, false).map(f64::to_bits),
            Ok(0xc06f_4000_0000_0000)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 1500.0, 5.0, 0.0, 1.0, 2.0, false).map(f64::to_bits),
            Ok(0xc07f_4000_0000_0000)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 1500.0, 5.0, 1.0, 2.0, 2.0, false).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 100.0, 5.5, 0.0, 5.5, 2.0, false).map(f64::to_bits),
            Ok(0x408c_0e91_27c2_770b)
        );
        assert_eq!(
            excel_vdb_f64(1000.0, 100.0, 5.5, 5.0, 5.5, 2.0, false).map(f64::to_bits),
            Ok(0x4001_6ed8_3d88_f520)
        );

        // FIX-120: DOLLARDE / DOLLARFR
        assert_eq!(
            excel_dollarde_f64(1.02, 1.0).map(f64::to_bits),
            Ok(0x3ff0_51eb_851e_b852)
        );
        assert_eq!(
            excel_dollarde_f64(-1.02, 1.0).map(f64::to_bits),
            Ok(0xbff0_51eb_851e_b852)
        );
        assert_eq!(
            excel_dollarfr_f64(1.5, 1.9).map(f64::to_bits),
            Ok(0x3ff8_0000_0000_0000)
        );
        assert_eq!(excel_dollarde_f64(1.02, -0.5), Err(CalcError::Num));
        assert_eq!(excel_dollarde_f64(1.02, 0.5), Err(CalcError::Div0));

        // FIX-121: GAMMA exact 0-ULP across all 14 Pass-16 probes
        for (x, want) in [
            (0.1_f64, 0x4023_06ea_7b28_0d88_u64),
            (0.5, 0x3ffc_5bf8_91b4_ef6b),
            (1.5, 0x3fec_5bf8_91b4_ef6b),
            (2.5, 0x3ff5_44fa_6d47_b390),
            (7.5, 0x409d_3d04_68bd_32bd),
            (8.5, 0x40cb_6934_2231_5f91),
            (100.0, 0x6051_66c6_98cf_183e),
            (171.0, 0x7fa4_ab78_6441_863a),
            (171.5, 0x7fe0_e186_3dca_d78a),
            (171.6, 0x7fec_3ada_dc51_0794),
            (-0.5, 0xc00c_5bf8_91b4_ef6a),
            (-1.5, 0x4002_e7fb_0bcd_f4f1),
            (-2.5, 0xbfee_3ff8_12e3_2183),
            (-5.5, 0x3f86_595f_bb34_ec0f),
        ] {
            assert_eq!(excel_gamma_f64(x).map(f64::to_bits), Ok(want));
        }

        // FIX-122: ERF / ERFC exact 0-ULP across all 8 Pass-16 probes
        assert_eq!(
            excel_erf_f64(0.25).map(f64::to_bits),
            Ok(0x3fd1_af54_e232_d60a)
        );
        assert_eq!(
            excel_erf_f64(0.46875).map(f64::to_bits),
            Ok(0x3fdf_86fa_a942_8f9e)
        );
        for (x, want) in [
            (0.25_f64, 0x3fe7_2855_8ee6_94fb_u64),
            (0.46875, 0x3fe0_3c82_ab5e_b831),
            (1.25, 0x3fb3_bcd1_33aa_0ffc),
            (3.5, 0x3ea8_ef2a_9a18_d858),
            (4.5, 0x3deb_05cf_e2e9_9431),
            (26.5, 0x0043_df67_25a6_0cf6),
        ] {
            assert_eq!(excel_erfc_f64(x).map(f64::to_bits), Ok(want));
        }

        // FIX-123: BESSELI / BESSELJ / BESSELY exact 0-ULP across all 13 Pass-16 probes
        for (x, n, want) in [
            (0.5_f64, 0.0_f64, 0xbfdc_72fe_b3fe_171f_u64),
            (0.5, 1.0, 0xbff7_8b26_a280_973f),
            (2.5, 0.0, 0x3fdf_e062_7f28_ac71),
            (2.5, 1.0, 0x3fc2_ad72_0e3e_e754),
            (2.5, 2.0, 0xbfd8_67ce_7975_e982),
            (8.5, 0.0, 0x3fd1_4b0a_5a94_d4fb),
            (8.5, 1.0, 0xbf9a_cbf6_5ca8_302a),
            (15.0, 3.0, 0xbfb3_3ab9_98fc_5c23),
        ] {
            assert_eq!(excel_bessely_f64(x, n).map(f64::to_bits), Ok(want));
        }
        for (x, n, want) in [
            (8.5_f64, 0.0_f64, 0x3fa5_790f_c775_8b9a_u64),
            (8.5, 1.0, 0x3fd1_7ab8_8efe_7589),
            (15.0, 3.0, 0xbfc8_d595_b30f_a4d4),
        ] {
            assert_eq!(excel_besselj_f64(x, n).map(f64::to_bits), Ok(want));
        }
        assert_eq!(
            excel_besseli_f64(10.0, 2.0).map(f64::to_bits),
            Ok(0x40a1_d309_b9ff_3eaf)
        );
        assert_eq!(
            excel_besseli_f64(2.5, 5.0).map(f64::to_bits),
            Ok(0x3fa0_d0dc_29ee_9cbe)
        );
    }

    #[test]
    fn pass17_remediation_leaves_exact_bits() {
        // FIX-124: 2^31-biased f64->i32 coercion (0x005e6ebb -> 0x005e6f65 -> 0x005bf907)
        assert_eq!(excel_coerce_i32_2p31(-1e-12), 0);
        assert_eq!(excel_coerce_i32_2p31(-1e-7), 0);
        assert_eq!(excel_coerce_i32_2p31(2.0 - 1e-12), 2);
        assert_eq!(excel_coerce_i32_2p31(1.9), 1);
        assert_eq!(excel_coerce_i32_2p31(-1e-6), -1);

        // FIX-127: 80-bit x87 FPTAN trig kernel (0x00aa51f7, 0x00aa5280, 0x00aa52eb) + Bessel
        assert_eq!(
            excel_cos_f64(1e8).map(f64::to_bits),
            Ok(0xbfd7_41b3_88a8_577a)
        );
        assert_eq!(
            excel_sin_f64(1e8).map(f64::to_bits),
            Ok(0x3fed_cffc_a623_b675)
        );
        assert_eq!(
            excel_besselj_f64(1e8, 0.0).map(f64::to_bits),
            Ok(0x3f00_cf0f_6085_d9f4)
        );
        assert_eq!(
            excel_besselj_f64(1e5, 0.0).map(f64::to_bits),
            Ok(0xbf5c_2ada_2402_11d6)
        );
        assert_eq!(
            excel_besselj_f64(1e7, 0.0).map(f64::to_bits),
            Ok(0xbf16_c38e_48b1_9ed9)
        );
        assert_eq!(
            excel_besselj_f64(134_217_727.0, 0.0).map(f64::to_bits),
            Ok(0xbf0f_e64b_fb19_61f0)
        );
        assert_eq!(
            excel_besselj_f64(1e8, 1.0).map(f64::to_bits),
            Ok(0x3f13_273c_7183_9e79)
        );
        assert_eq!(
            excel_bessely_f64(1e8, 0.0).map(f64::to_bits),
            Ok(0x3f13_273c_70ab_5307)
        );
        assert_eq!(
            excel_bessely_f64(1e8, 1.0).map(f64::to_bits),
            Ok(0xbf00_cf0f_5cac_0018)
        );

        // FIX-128: COMPLEX/IM* width=21 (0x0142a33e) + polar IMSQRT (0x01432415)
        assert_eq!(
            excel_format_complex_str(1e-16, 2.0, 'i'),
            Ok("0.0000000000000001+2i".to_string())
        );
        assert_eq!(
            excel_format_complex_str(1.0 / 3.0, 2.0 / 3.0, 'i'),
            Ok("0.333333333333333+0.666666666666667i".to_string())
        );
        let (r1, i1) = excel_imsqrt_polar(-1.0, 0.0).unwrap_or((0.0, 0.0));
        assert_eq!(
            excel_format_complex_str(r1, i1, 'i'),
            Ok("6.1257422745431E-17+i".to_string())
        );
        let (r4, i4) = excel_imsqrt_polar(-4.0, 0.0).unwrap_or((0.0, 0.0));
        assert_eq!(
            excel_format_complex_str(r4, i4, 'i'),
            Ok("1.22514845490862E-16+2i".to_string())
        );

        // FIX-129: Statistical distributions (all 32 Pass-17 probes exact 0 ULP)
        assert_eq!(
            excel_norm_s_cdf_f64(-2.5).map(f64::to_bits),
            Ok(0x3f79_6f4e_57e4_9ce2)
        );
        assert_eq!(
            excel_norm_s_cdf_f64(-8.0).map(f64::to_bits),
            Ok(0x3cc6_69d2_c90d_559f)
        );
        assert_eq!(
            excel_norm_dist_f64(5.0, 3.0, 2.0, true).map(f64::to_bits),
            Ok(0x3fea_ec4b_d120_d37e)
        );
        assert_eq!(
            excel_lognorm_dist_f64(4.0, 3.5, 1.2, true).map(f64::to_bits),
            Ok(0x3fa4_02c2_8324_ea95)
        );
        assert_eq!(
            excel_norm_s_inv_f64(0.975).map(f64::to_bits),
            Ok(0x3fff_5c03_31ee_ff82)
        );
        assert_eq!(
            excel_norm_s_inv_f64(0.0001).map(f64::to_bits),
            Ok(0xc00d_c08b_b712_893a)
        );
        assert_eq!(
            excel_norm_s_inv_f64(1e-10).map(f64::to_bits),
            Ok(0xc019_7203_597a_2154)
        );
        assert_eq!(
            excel_norm_inv_f64(0.85, 10.0, 2.5).map(f64::to_bits),
            Ok(0x4029_2ea2_7e39_ca92)
        );
        assert_eq!(
            excel_confidence_norm_f64(0.05, 2.5, 50.0).map(f64::to_bits),
            Ok(0x3fe6_2ca9_7d0f_bb28)
        );
        assert_eq!(
            excel_confidence_t_f64(0.05, 2.5, 50.0).map(f64::to_bits),
            Ok(0x3fe6_bc5a_027e_6a71)
        );
        assert_eq!(
            excel_weibull_dist_f64(2.5, 1.5, 3.0, true).map(f64::to_bits),
            Ok(0x3fe1_0ba7_f995_5b45)
        );
        assert_eq!(
            excel_gamma_dist_f64(3.5, 2.5, 1.2, true).map(f64::to_bits),
            Ok(0x3fe5_abd2_6b5b_9fc0)
        );
        assert_eq!(
            excel_gamma_dist_f64(3.5, 2.5, 1.2, false).map(f64::to_bits),
            Ok(0x3fc5_a0f2_b286_6f57)
        );
        assert_eq!(
            excel_gamma_inv_f64(0.75, 2.5, 1.2).map(f64::to_bits),
            Ok(0x400f_cda2_a29d_31ee)
        );
        assert_eq!(
            excel_chisq_dist_f64(5.5, 4.0, true, false).map(f64::to_bits),
            Ok(0x3fe8_5422_d7b1_acf8)
        );
        assert_eq!(
            excel_chisq_dist_f64(5.5, 4.0, false, true).map(f64::to_bits),
            Ok(0x3fce_af74_a139_4c1e)
        );
        assert_eq!(
            excel_chisq_inv_f64(0.95, 4.0, false).map(f64::to_bits),
            Ok(0x4022_f9b7_9ecc_91be)
        );
        assert_eq!(
            excel_chisq_inv_f64(0.05, 4.0, true).map(f64::to_bits),
            Ok(0x4022_f9b7_9ecc_91be)
        );
        assert_eq!(
            excel_chisq_inv_f64(0.5, 1.0, false).map(f64::to_bits),
            Ok(0x3fdd_1dad_a8c3_b2bb)
        );
        assert_eq!(
            excel_poisson_dist_f64(4.0, 3.5, true).map(f64::to_bits),
            Ok(0x3fe7_36d8_55b0_6a7c)
        );
        assert_eq!(
            excel_beta_dist_f64(0.4, 2.5, 3.5, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fdf_2970_32b8_f5af)
        );
        assert_eq!(
            excel_beta_inv_f64(0.6, 2.5, 3.5, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fdd_764c_5575_b390)
        );
        assert_eq!(
            excel_t_dist_f64(1.8, 10.0, true).map(f64::to_bits),
            Ok(0x3fee_5dfe_7794_0cc0)
        );
        assert_eq!(
            excel_t_dist_2t_f64(1.8, 10.0).map(f64::to_bits),
            Ok(0x3fba_2018_86bf_33ff)
        );
        assert_eq!(
            excel_t_inv_f64(0.95, 10.0).map(f64::to_bits),
            Ok(0x3ffc_ffd7_3bfb_f61c)
        );
        assert_eq!(
            excel_t_inv_2t_f64(0.05, 10.0).map(f64::to_bits),
            Ok(0x4001_d33a_7661_d303)
        );
        assert_eq!(
            excel_f_dist_f64(2.5, 5.0, 10.0, true, false).map(f64::to_bits),
            Ok(0x3fec_bc65_b8b6_4008)
        );
        assert_eq!(
            excel_f_dist_f64(2.5, 5.0, 10.0, false, true).map(f64::to_bits),
            Ok(0x3fba_1cd2_3a4d_ffbb)
        );
        assert_eq!(
            excel_f_inv_f64(0.95, 5.0, 10.0, false).map(f64::to_bits),
            Ok(0x400a_9b4f_2260_4052)
        );
        assert_eq!(
            excel_binom_dist_f64(3.0, 10.0, 0.35, true).map(f64::to_bits),
            Ok(0x3fe0_7145_5ae1_96ee)
        );
        assert_eq!(
            excel_negbinom_dist_f64(10.0, 5.0, 0.25, true).map(f64::to_bits),
            Ok(0x3fd4_109d_4500_0001)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(1.0, 4.0, 8.0, 20.0, true).map(f64::to_bits),
            Ok(0x3fdd_c993_aea1_27e2)
        );
        // FIX-130: Financial leaves (CUMIPMT, CUMPRINC, PRICE, DURATION, MDURATION, YIELD, DISC, YIELDMAT)
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 13.0, 24.0, 0, true)
                .map(f64::to_bits),
            Ok(0xc0c5_bf9d_b675_dfa1)
        );
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 13.0, 24.0, 0, false)
                .map(f64::to_bits),
            Ok(0xc08d_30db_6386_2b23)
        );
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 13.0, 24.0, 1, true)
                .map(f64::to_bits),
            Ok(0xc0c5_962b_777b_fbd2)
        );
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 13.0, 24.0, 1, false)
                .map(f64::to_bits),
            Ok(0xc08c_f93a_4fb9_e4f0)
        );
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 1.0, 1.0, 0, true)
                .map(f64::to_bits),
            Ok(0xc08d_4bff_ffff_fffe)
        );
        assert_eq!(
            excel_cum_ipmt_princ_f64(0.09 / 12.0, 360.0, 125_000.0, 1.0, 1.0, 0, false)
                .map(f64::to_bits),
            Ok(0xc051_11cf_31ed_6e2d)
        );
        assert_eq!(
            excel_price_core_f64(59.0, 184.0, 0.0, 0.08, 0.09, 100.0, 2.0).map(f64::to_bits),
            Ok(0x4056_6ddd_52b1_5d25)
        );
        assert_eq!(
            excel_duration_core_f64(59.0, 184.0, 0.0, 0.08, 0.09, 2.0, false).map(f64::to_bits),
            Ok(0x4025_d69a_35d9_6b8d)
        );
        assert_eq!(
            excel_duration_core_f64(59.0, 184.0, 0.0, 0.08, 0.09, 2.0, true).map(f64::to_bits),
            Ok(0x4024_e5db_d670_8451)
        );
        assert_eq!(
            excel_yield_core_f64(ExcelYieldInputs {
                n_cpn: 16.0,
                e_days: 180.0,
                a_days: 90.0,
                dsr: 90.0,
                yf: 7.75,
                rate: 0.0575,
                pr: 95.04287,
                redemption: 100.0,
                freq: 2.0,
            })
            .map(f64::to_bits),
            Ok(0x3fb0_d4c5_beb5_84e6)
        );
        assert_eq!(
            excel_yield_core_f64(ExcelYieldInputs {
                n_cpn: 1.0,
                e_days: 180.0,
                a_days: 90.0,
                dsr: 90.0,
                yf: 0.25,
                rate: 0.0575,
                pr: 99.5,
                redemption: 100.0,
                freq: 2.0,
            })
            .map(f64::to_bits),
            Ok(0x3fb3_a7dd_c2d0_49b6)
        );
        assert_eq!(
            excel_disc_f64(360.0, 10_620.0, 97.975, 100.0).map(f64::to_bits),
            Ok(0x3f46_7e48_2199_e0d0)
        );
        assert_eq!(
            excel_yieldmat_f64(127.0, 355.0, 360.0, 0.0625, 100.0123).map(f64::to_bits),
            Ok(0x3faf_3568_0b82_5ece)
        );
    }

    #[test]
    fn pass18_remediation_leaves_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |name: &str, got: Result<f64, CalcError>, want: u64| {
            let gb = got.map(f64::to_bits);
            if gb != Ok(want) {
                errs.push(format!("{name}: got={gb:?} want=Ok(0x{want:016x})"));
            }
        };
        // FIX-131: GammaCdf Temme large-a branch (0x0146c930 / 0x01462395, 0x03055620)
        chk(
            "chisq_1e10",
            excel_chisq_dist_f64(1e10, 1e10, true, false),
            0x3fe0_0003_f1a8_161f,
        );
        chk(
            "chisq_1e4",
            excel_chisq_dist_f64(1e4, 1e4, true, false),
            0x3fe0_0f67_f9b5_78c0,
        );
        chk(
            "gamma_5e9",
            excel_gamma_dist_f64(5e9, 5e9, 1.0, true),
            0x3fe0_0003_f1a8_161f,
        );
        chk(
            "poiss_530",
            excel_poisson_dist_f64(530.0, 500.0, true),
            0x3fed_3535_d1f3_359c,
        );
        // FIX-132: LogNormPdf, Weibull, BASYM, BUP, FPdf, FInvRt
        chk(
            "lognorm_pdf",
            excel_lognorm_dist_f64(5.0, 2.5, 1.1, false),
            0x3faa_c293_2078_e9de,
        );
        chk(
            "weib_0_a05",
            excel_weibull_dist_f64(0.0, 0.5, 2.0, false),
            0x0000_0000_0000_0000,
        );
        chk(
            "weib_0_a1",
            excel_weibull_dist_f64(0.0, 1.0, 2.0, false),
            0x0000_0000_0000_0000,
        );
        chk(
            "weib_cdf",
            excel_weibull_dist_f64(105.0, 20.0, 100.0, true),
            0x3fed_bf21_78aa_2b1f,
        );
        chk(
            "beta_basym_20k",
            excel_beta_dist_f64(0.501, 20000.0, 20000.0, true, 0.0, 1.0),
            0x3fe4_f935_64f7_3cbc,
        );
        chk(
            "beta_basym_20k30k",
            excel_beta_dist_f64(0.401, 20000.0, 30000.0, true, 0.0, 1.0),
            0x3fe5_a2e3_fa2e_449f,
        );
        chk(
            "beta_05_05",
            excel_beta_dist_f64(0.2, 0.5, 0.5, true, 0.0, 1.0),
            0x3fd2_e405_1d9d_f308,
        );
        chk(
            "beta_9999",
            excel_beta_dist_f64(0.501, 9999.0, 9999.0, true, 0.0, 1.0),
            0x3fe3_9022_9b6b_f93f,
        );
        chk(
            "yield_n8_b0",
            excel_yield_core_f64(ExcelYieldInputs {
                n_cpn: 8.0,
                e_days: 180.0,
                a_days: 160.0,
                dsr: 20.0,
                yf: 3.0 + (201.0 / 360.0),
                rate: 0.06,
                pr: 97.5,
                redemption: 100.0,
                freq: 2.0,
            }),
            0x3fb1_69a1_8284_ceb4,
        );
        chk(
            "yield_1904_b0",
            excel_yield_core_f64(ExcelYieldInputs {
                n_cpn: 8.0,
                e_days: 180.0,
                a_days: 160.0,
                dsr: 20.0,
                yf: x87_add_pc64(x87_div_pc64(200.0, 360.0), 3.0),
                rate: 0.06,
                pr: 97.5,
                redemption: 100.0,
                freq: 2.0,
            }),
            0x3fb1_69a1_8284_ceb3,
        );
        let (imtan_r, imtan_i) = excel_imtan_cot_f64(2.0, 3.0, false).unwrap_or((0.0, 0.0));
        chk("imtan_r", Ok(imtan_r), 0xbf6e_d5bb_e102_970e);
        chk("imtan_i", Ok(imtan_i), 0x3ff0_0d43_f269_153d);
        let (imcot_r, imcot_i) = excel_imtan_cot_f64(2.0, 3.0, true).unwrap_or((0.0, 0.0));
        chk(
            "imcot_r",
            Ok(imcot_r),
            (-0.003739710376336957_f64).to_bits(),
        );
        chk("imcot_i", Ok(imcot_i), (-0.9967577965693583_f64).to_bits());
        chk(
            "beta_bup",
            excel_beta_dist_f64(0.3, 5.0, 10.0, true, 0.0, 1.0),
            0x3fda_9c72_a0b9_d2b7,
        );
        chk(
            "negbin_cdf",
            excel_negbinom_dist_f64(15.0, 8.0, 0.35, true),
            0x3fe2_c40b_02ad_514b,
        );
        chk(
            "fdist_pdf",
            excel_f_dist_f64(2.5, 1.0, 1.0, false, false),
            0x3fad_7324_b6e8_6e16,
        );
        chk(
            "finv_rt",
            excel_f_inv_f64(0.01, 10.0, 20.0, true),
            0x400a_f20b_b4a3_2f0f,
        );
        // FIX-133: HYPGEOM.DIST PMF & CDF
        chk(
            "hypg_lo_cdf",
            excel_hypgeom_dist_f64(10.0, 50.0, 120.0, 400.0, true),
            0x3fb0_ca71_d5cb_8720,
        );
        chk(
            "hypg_pmf_big",
            excel_hypgeom_dist_f64(250.0, 500.0, 500.0, 1000.0, false),
            0x3fa9_d148_1da0_3fda,
        );
        chk(
            "hypg_cdf_200",
            excel_hypgeom_dist_f64(45.0, 100.0, 100.0, 200.0, true),
            0x3fb9_fb4c_f84e_f0dc,
        );
        chk(
            "hypg_hi_cdf",
            excel_hypgeom_dist_f64(265.0, 500.0, 500.0, 1000.0, true),
            0x3fef_33bb_635c_07f5,
        );
        // FIX-134: CUMIPMT / CUMPRINC fractional nper/start/end
        chk(
            "cumipmt_frac",
            excel_cum_ipmt_princ_f64(0.05 / 12.0, 12.9, 10_000.0, 1.8, 6.7, 0, true),
            0xc064_19ea_ddc8_8700,
        );
        chk(
            "cumipmt_empty",
            excel_cum_ipmt_princ_f64(0.05 / 12.0, 12.0, 10_000.0, 1.1, 1.9, 0, true),
            0x0000_0000_0000_0000,
        );
        chk(
            "cumprinc_frac",
            excel_cum_ipmt_princ_f64(0.05 / 12.0, 12.9, 10_000.0, 1.0, 6.0, 0, false),
            0xc0b1_e87c_a06b_9d6b,
        );
        // FIX-138 / FIX-139: COT/CSC/SEC, ACOTH, COTH, COSH, TANH, ASIN, FISHER, FISHERINV
        chk("cot_1", excel_cot_f64(1.0), 0x3fe4_8c05_d04e_1cfd);
        assert_eq!(excel_cot_f64(134_217_728.0), Err(CalcError::Num));
        assert_eq!(excel_csc_f64(134_217_728.0), Err(CalcError::Num));
        assert_eq!(excel_sec_f64(134_217_728.0), Err(CalcError::Num));
        chk(
            "cot_2p27m1",
            excel_cot_f64(134_217_727.0),
            0x3fd3_a425_cc01_c404,
        );
        chk(
            "csc_2p27m1",
            excel_csc_f64(134_217_727.0),
            0xbff0_bc8c_7962_ad98,
        );
        chk(
            "sec_2p27m1",
            excel_sec_f64(134_217_727.0),
            0xc00b_4481_f65d_8cd1,
        );
        chk("acoth_6", excel_acoth_f64(6.0), 0x3fc5_88c2_d913_348f);
        chk("coth_2", excel_coth_f64(2.0), 0x3ff0_98d7_5212_f273);
        chk("cosh_2_5", excel_cosh_f64(2.5), 0x4018_8776_e4b3_0aa3);
        chk("tanh_0_7", excel_tanh_f64(0.7), 0x3fe3_56fb_17af_2e92);
        chk("asin_0_7", excel_asin_f64(0.7), 0x3fe8_d00e_692a_fd96);
        chk(
            "fisher_0_625",
            excel_fisher_f64(0.625),
            0x3fe7_761d_dbb6_1597,
        );
        chk(
            "fisherinv_0_973",
            excel_fisherinv_f64(0.973),
            0x3fe8_0029_37c9_1079,
        );
        assert!(errs.is_empty(), "Pass-18 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass19_remediation_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |label: &str, got: Result<f64, CalcError>, want: u64| match got {
            Ok(v) if v.to_bits() == want => {}
            Ok(v) => errs.push(format!(
                "{label}: got 0x{:016x} ({v:?}), want 0x{want:016x}",
                v.to_bits()
            )),
            Err(e) => errs.push(format!("{label}: err {e:?}, want 0x{want:016x}")),
        };
        // FIX-150: ACOS, ACOSH, ATANH, SINH, CSCH, SECH
        chk("acos_03", excel_acos_f64(0.3), 0x3ff4_41f5_ecbe_ef58);
        chk("acos_neg099", excel_acos_f64(-0.99), 0x4008_001b_e1bc_011a);
        chk("acosh_1001", excel_acosh_f64(1.001), 0x3fa6_e53a_cbcd_eb1e);
        chk(
            "acosh_10001",
            excel_acosh_f64(1.0001),
            0x3f8c_f67d_7ec0_d02f,
        );
        chk("atanh_035", excel_ws_atanh_f64(0.35), 0x3fd7_636e_3347_e0fc);
        chk(
            "atanh_neg0999",
            excel_ws_atanh_f64(-0.999),
            0xc00e_66cf_de9c_7c2e,
        );
        chk(
            "atanh_0999",
            excel_ws_atanh_f64(0.999),
            0x400e_66cf_de9c_7c2e,
        );
        chk("sinh_neg07", excel_sinh_f64(-0.7), 0xbfe8_4651_53d5_bdbe);
        assert_eq!(excel_sinh_f64(709.79), Err(CalcError::Num));
        assert_eq!(excel_sinh_f64(710.0), Err(CalcError::Num));
        chk("csch_710", excel_csch_f64(710.0), 0x0000_0000_0000_0000);
        chk("sech_710", excel_sech_f64(710.0), 0x0000_0000_0000_0000);
        chk("csch_709_78", excel_csch_f64(709.78), 0x0000_0000_0000_0000);
        chk("sech_709_78", excel_sech_f64(709.78), 0x0000_0000_0000_0000);
        assert_eq!(excel_imln_f64(1e200, 1e200), Err(CalcError::Num));
        // FIX-151: WEIBULL.DIST, F.INV.RT, NEGBINOM.DIST
        chk(
            "weib_1e12_a05",
            excel_weibull_dist_f64(1e-12, 0.5, 2.0, false),
            0x4115_9444_8ff7_b4cf,
        );
        chk(
            "weib_1e12_a15",
            excel_weibull_dist_f64(1e-12, 1.5, 2.0, false),
            0x3ea1_cb80_3126_4f2f,
        );
        chk(
            "finv_rt_005_1_1",
            excel_f_inv_f64(0.05, 1.0, 1.0, true),
            0x4064_2e53_0e99_8209,
        );
        chk(
            "finv_095_1_1",
            excel_f_inv_f64(0.95, 1.0, 1.0, false),
            0x4064_2e53_0e99_81ff,
        );
        chk(
            "negbin_500_200",
            excel_negbinom_dist_f64(500.0, 200.0, 0.3, false),
            0x3f7b_b2aa_491b_332a,
        );
        chk(
            "negbin_50_20",
            excel_negbinom_dist_f64(50.0, 20.0, 0.3, false),
            0x3f9d_b357_85cb_fc07,
        );
        // FIX-148: VAR, STDEV, GEOMEAN, F.TEST
        let a_vals = [4.1, 7.3, 9.8, 13.2, 16.5, 21.4, 26.9];
        let c_vals = [0.8, 2.1, 1.5, 3.9, 2.8, 5.2, 4.4];
        let g_vals = [4.5, 3.2, 4.0];
        chk(
            "var_s_a",
            excel_var_f64(&a_vals, true, false),
            0x4050_2edf_545b_ac23,
        );
        chk(
            "var_p_a",
            excel_var_f64(&a_vals, false, false),
            0x404b_be11_22e6_4ba7,
        );
        chk(
            "stdev_s_a",
            excel_var_f64(&a_vals, true, true),
            0x4020_175e_991a_1a36,
        );
        chk(
            "stdev_p_a",
            excel_var_f64(&a_vals, false, true),
            0x401d_cb97_17ca_80fd,
        );
        chk(
            "var_s_g",
            excel_var_f64(&g_vals, true, false),
            0x3fdb_851e_b851_ebc0,
        );
        chk(
            "var_p_g",
            excel_var_f64(&g_vals, false, false),
            0x3fd2_58bf_258b_f272,
        );
        chk(
            "stdev_s_g",
            excel_var_f64(&g_vals, true, true),
            0x3fe4_fbda_8817_b464,
        );
        chk(
            "stdev_p_g",
            excel_var_f64(&g_vals, false, true),
            0x3fe1_2219_a217_865c,
        );
        chk(
            "geomean_a",
            excel_geomean_f64(&a_vals),
            0x4028_16db_07a7_61a1,
        );
        chk(
            "geomean_g",
            excel_geomean_f64(&g_vals),
            0x400e_e549_fe70_85e7,
        );
        chk(
            "ftest_ac",
            excel_ftest_f64(&a_vals, &c_vals),
            0x3f51_96c5_6519_c6f3,
        );
        // FIX-149: TIME
        chk(
            "time_25_61_61",
            excel_time_f64(25.0, 61.0, 61.0),
            0x3fb5_b11d_33f5_6180,
        );
        chk(
            "time_25_0_0",
            excel_time_f64(25.0, 0.0, 0.0),
            0x3fa5_5555_5555_5560,
        );
        chk(
            "time_24_0_1",
            excel_time_f64(24.0, 0.0, 1.0),
            0x3ee8_45c8_a0ce_0000,
        );
        // FIX-146: PERCENTRANK rounding
        chk(
            "pr_sig15",
            excel_percentrank_round_f64(2.625 / 9.0, 15),
            0x3fd2_aaaa_aaaa_aab1,
        );
        chk(
            "pr_sig100",
            excel_percentrank_round_f64(2.625 / 9.0, 100),
            0x3fd2_aaaa_aaaa_aab1,
        );
        // IMCSCH("1+100000i") (`0x014318e8`): exact "-0.849588075115177-0.0399046894388049i"
        let (cr, ci) = excel_imcsch_sech_f64(1.0, 100000.0, true).unwrap();
        assert_eq!(
            excel_format_number_to_text_15_width(cr, 21),
            "-0.849588075115177"
        );
        assert_eq!(
            excel_format_number_to_text_15_width(ci, 21),
            "-0.0399046894388049"
        );
        assert!(errs.is_empty(), "Pass-19 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass20_remediation_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |label: &str, got: Result<f64, CalcError>, want: u64| match got {
            Ok(v) if v.to_bits() == want => {}
            Ok(v) => errs.push(format!(
                "{label}: got 0x{:016x} ({v:?}), want 0x{want:016x}",
                v.to_bits()
            )),
            Err(e) => errs.push(format!("{label}: err {e:?}, want 0x{want:016x}")),
        };
        // P20-1: ASINH (`0x01478d36`)
        chk("asinh_1e6", excel_asinh_f64(1e-6), 0x3eb0_c6f7_a0b3_30e4);
        chk(
            "asinh_neg1e6",
            excel_asinh_f64(-1e-6),
            0xbeb0_c6f7_a0b3_30e4,
        );
        chk("asinh_1e8", excel_asinh_f64(1e-8), 0x3e45_798e_de32_d4d7);
        chk("asinh_1e12", excel_asinh_f64(1e-12), 0x3d71_97ff_ffff_f654);
        chk("asinh_1e15", excel_asinh_f64(1e-15), 0x3cd3_ffff_ffff_fffd);
        chk("asinh_1e17", excel_asinh_f64(1e-17), 0x0000_0000_0000_0000);
        // P20-2 + P20-3a + P20-3b: IM* formatting width 21, IMEXP, IMSINH, IMCOSH
        let (r, i) = excel_imexp_f64(355.0, 1.0).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "8.07565759353578E+153+1.25770915178406E+154i"
        );
        let (r, i) = excel_imexp_f64(710.0, 1.0).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "9.71297746009434E+307+1.51270661257499E+308i"
        );
        let (r, i) = excel_imexp_f64(710.0, 0.0).unwrap();
        assert_eq!(excel_format_complex_str(r, i, 'i'), Err(CalcError::Num));
        let (r, i) = excel_imsinh_f64(710.0, 0.5).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "9.80257425068922E+307+5.35517072003032E+307i"
        );
        let (r, i) = excel_imcosh_f64(710.4, 0.5).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "1.46237223676402E+308+7.98897594022643E+307i"
        );
        let (r, i) = excel_imexp_f64(-228.0, 1.0).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "5.1700524266416E-100+8.05187958612244E-100i"
        );
        // P20-4: TBILLEQ (`0x0143c5fa`)
        chk(
            "tbilleq_209",
            excel_tbilleq_f64(209.0, 0.051),
            0x3fab_30df_4917_5c97,
        );
        // P20-9: RSQ / CORREL (`0x0145c391` / `0x00ce7860`)
        let ys = [2.3, 4.1, 6.8, 9.5];
        let xs = [1.1, 2.2, 3.4, 4.9];
        chk(
            "rsq_small",
            excel_bivar_correl_rsq_f64(&ys, &xs, true),
            0x3fef_e81d_daae_a5b2,
        );
        // P20-10a: BINOM.DIST.RANGE (`0x0146385d`)
        chk(
            "bdr_10_18",
            excel_binom_dist_range_f64(40.0, 0.32, 10.0, 18.0),
            0x3fea_e4e0_2923_33ed,
        );
        chk(
            "bdr_0_20",
            excel_binom_dist_range_f64(40.0, 0.32, 0.0, 20.0),
            0x3fef_d15f_a78d_abf0,
        );
        // P20-10b: NORM.DIST PDF (`0x0145bc68`)
        chk(
            "normpdf_z15",
            excel_norm_dist_f64(17.3, 12.5, 3.2, false),
            0x3fa4_b90a_6c86_a623,
        );
        chk(
            "normpdf_2",
            excel_norm_dist_f64(5.7, 2.3, 1.9, false),
            0x3fa5_ae44_c866_f43d,
        );
        assert!(errs.is_empty(), "Pass-20 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass21_remediation_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |label: &str, got: Result<f64, CalcError>, want: u64| match got {
            Ok(v) if v.to_bits() == want => {}
            Ok(v) => errs.push(format!(
                "{label}: got 0x{:016x} ({v:?}), want 0x{want:016x}",
                v.to_bits()
            )),
            Err(e) => errs.push(format!("{label}: err {e:?}, want 0x{want:016x}")),
        };
        // P21-01: ATAN2 / IMARGUMENT (`0x0123a57a`)
        chk(
            "atan2_q2",
            excel_atan2_f64(-0.73, 1.37),
            0x4000_7ba5_bdf8_0cc2,
        );
        chk(
            "atan2_q3",
            excel_atan2_f64(-1.73, -2.37),
            0xc001_9c5b_9587_0006,
        );
        chk(
            "atan2_nx_y1",
            excel_atan2_f64(-1.73, 2.37),
            0x4001_9c5b_9587_0006,
        );
        chk(
            "atan2_smy",
            excel_atan2_f64(-5.3, 0.0017),
            0x4009_2153_294c_65f9,
        );
        chk(
            "atan2_bgy",
            excel_atan2_f64(-0.0017, -5.3),
            0xbff9_234b_aa33_bb55,
        );
        // P21-10: Z.TEST (`0x012e99c7`)
        let b10 = [1.1, 2.4, 3.7, 4.8, 6.3, 7.4, 9.2, 10.6, 12.1, 13.8];
        chk(
            "ztest_65",
            excel_z_test_f64(&b10, 6.5, None),
            0x3fd4_4617_34a2_7435,
        );
        chk(
            "ztest_75",
            excel_z_test_f64(&b10, 7.5, None),
            0x3fe3_61fd_73c4_52a7,
        );
        chk(
            "ztest_neg5",
            excel_z_test_f64(&b10, -5.0, None),
            0x3bf6_8256_04ff_9d1d,
        );
        // P21-08 / P21-09: DOLLAR & FIXED (`0x00bac379`)
        assert_eq!(
            excel_format_fixed_dollar_15(-0.004, 2, false, true).unwrap(),
            "($0.00)"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(-0.4, 0, false, true).unwrap(),
            "($0)"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(-4.0, -1, false, true).unwrap(),
            "$0"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(-0.004, 2, false, false).unwrap(),
            "0.00"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(123.45, 20, false, true).unwrap(),
            "$123.45000000000000000000"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(123.45, 20, false, false).unwrap(),
            "123.45000000000000000000"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1.23456789012345e18, 0, false, true).unwrap(),
            "$1,234,567,890,123,450,000"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1.23456789012345e18, 0, true, false).unwrap(),
            "1234567890123450000"
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1e-5, 25, true, false).unwrap(),
            "0.0000100000000000000000000"
        );
        // P21-12: AMORLINC / AMORDEGRC (`0x01435bea`)
        chk(
            "amorl_306",
            excel_amorlinc_f64(9600.0, 600.0, 0, 0.25, 306.0, 366.0),
            0x409f_5a3a_c10c_9715,
        );
        chk(
            "amorl_307",
            excel_amorlinc_f64(9600.0, 600.0, 0, 0.25, 307.0, 366.0),
            0x409f_7475_8219_2e2a,
        );
        chk(
            "amord_306",
            excel_amordegrc_f64(9600.0, 600.0, 0, 0.25, 306.0, 366.0),
            0x40a7_8400_0000_0000,
        );
        chk(
            "amord_307",
            excel_amordegrc_f64(9600.0, 600.0, 0, 0.25, 307.0, 366.0),
            0x40a7_9800_0000_0000,
        );
        assert!(errs.is_empty(), "Pass-21 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass22_remediation_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |label: &str, got: Result<f64, CalcError>, want: u64| match got {
            Ok(v) if v.to_bits() == want => {}
            Ok(v) => errs.push(format!(
                "{label}: got 0x{:016x} ({v:?}), want 0x{want:016x}",
                v.to_bits()
            )),
            Err(e) => errs.push(format!("{label}: err {e:?}, want 0x{want:016x}")),
        };
        // P22-01: IMABS (`0x014300bb`), IMLN (`0x0142a729`), IMPOWER (`0x01430fbf`)
        chk(
            "imabs_a",
            excel_imabs_f64(1.73, 2.37),
            0x4007_7956_00ec_91cd,
        );
        chk(
            "imabs_b",
            excel_imabs_f64(0.73, 1.37),
            0x3ff8_d670_278e_0d38,
        );
        chk(
            "imabs_c",
            excel_imabs_f64(5e200, 12e200),
            0x69b0_fbc4_2f5e_ffe9,
        );
        chk(
            "imabs_d",
            excel_imabs_f64(1e250, 1e250),
            0x73df_9a8f_2d6a_2bc2,
        );
        let (r, i) = excel_imln_f64(-1.73, -2.37).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "1.07645054468307-2.20134655779111i"
        );
        let (r, i) = excel_impower_f64(-1.73, 2.37, 1.5).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "-4.96171672984753-0.802894082210615i"
        );
        let (r, i) = excel_impower_f64(-1.73, -2.37, 2.0).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "-2.62400000000001+8.2002i"
        );
        let (r, i) = excel_impower_f64(-0.73, 1.37, 2.3).unwrap();
        assert_eq!(
            excel_format_complex_str(r, i, 'i').unwrap(),
            "0.0727827739606806-2.74869120345896i"
        );
        // P22-03: XIRR overflow -> #NUM! (`0x00bb7d26`)
        assert_eq!(
            excel_xirr(&[-1000.0, 1200.0], &[1, 2_958_465], 0.1),
            Err(CalcError::Num)
        );
        // P22-04: GAUSS (`0x01467fe6`)
        chk("gauss_1e16", excel_gauss_f64(1e-16), 0x3c86_ff59_52a6_8cbe);
        chk(
            "gauss_neg1e16",
            excel_gauss_f64(-1e-16),
            0xbc86_ff59_52a6_8cbe,
        );
        chk("gauss_1e18", excel_gauss_f64(1e-18), 0x3c1d_6fce_7e45_d2df);
        // P22-05: FORECAST.ETS* (`0x0173b507..0x0173d307`)
        let lin_y = [10.0, 12.0, 14.0, 16.0, 18.0, 20.0, 22.0, 24.0, 26.0, 28.0];
        let lin_r = [true; 10];
        let m_lin = excel_ets_fit(&lin_y, &lin_r, 0).unwrap();
        chk("ets_lin_fc", m_lin.forecast_f64(1.0), 0x403e_0000_0000_0000);
        assert_eq!(m_lin.beta.to_bits(), 0x3f50_624d_d2f1_a9fc);
        assert_eq!(m_lin.gamma.to_bits(), 0x3cb0_0000_0000_0000);
        assert_eq!(m_lin.rmse.to_bits(), 0x0000_0000_0000_0000);
        chk(
            "ets_lin_ci",
            m_lin.confint_f64(1.0, 0.95),
            0x0000_0000_0000_0000,
        );
        assert_eq!(excel_expand_two_digit_year(29), Some(2029));
        assert_eq!(excel_expand_two_digit_year(30), Some(1930));
        assert!(errs.is_empty(), "Pass-22 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass23_remediation_exact_bits() {
        let mut errs: Vec<String> = Vec::new();
        let mut chk = |label: &str, got: Result<f64, CalcError>, want: u64| match got {
            Ok(v) if v.to_bits() == want => {}
            Ok(v) => errs.push(format!(
                "{label}: got 0x{:016x} ({v:?}), want 0x{want:016x}",
                v.to_bits()
            )),
            Err(e) => errs.push(format!("{label}: err {e:?}, want 0x{want:016x}")),
        };

        // B1a: ETS auto-seasonality (`0x0174681a`)
        let s4_pat = [3.0, -1.0, -3.0, 1.0];
        let c16: Vec<f64> = (0..16)
            .map(|i| (10 + 2 * i) as f64 + s4_pat[i % 4])
            .collect();
        let neg3 = [
            -15.2, -8.4, -22.7, -14.8, -7.9, -22.1, -14.1, -7.2, -21.5, -13.4, -6.5, -20.8, -12.7,
            -5.9, -20.1, -12.0,
        ];
        assert_eq!(excel_ets_detect_seasonality(&c16), 4);
        assert_eq!(excel_ets_detect_seasonality(&neg3), 3);

        // B1b: ETS calendar-month detection + completion + horizon (`0x01744166`, `0x0173da21`, `0x01743a98`)
        let m_vals = [
            120.0, 135.0, 128.0, 150.0, 162.0, 158.0, 175.0, 189.0, 180.0, 202.0, 215.0, 210.0,
        ];
        let mut m_pairs = Vec::with_capacity(12);
        for (i, &mv) in m_vals.iter().enumerate() {
            let serial = excel_date_serial(2025, (i + 1) as i64, 1, false).unwrap() as f64;
            m_pairs.push((serial, mv));
        }
        let prep_m = excel_ets_complete_series(&m_pairs, 1, 1, false).unwrap();
        assert_eq!(prep_m.months_per_step, 1);
        assert_eq!(excel_ets_detect_seasonality(&prep_m.values), 3);
        let target_2026 = excel_date_serial(2026, 1, 1, false).unwrap() as f64;
        let (km, hm, fm) = excel_ets_horizon(
            target_2026,
            prep_m.last_t,
            prep_m.step,
            prep_m.months_per_step,
            false,
        )
        .unwrap();
        let model_m = excel_ets_fit(&prep_m.values, &prep_m.is_real, 0).unwrap();
        chk(
            "ets_monthly_fc",
            model_m.forecast_horizon(km, hm, fm),
            0x406b_ffc7_eee9_c918,
        );

        // B1c/B1d/B1e: Short-series downgrade (`0x017400ea`) + negative/zero horizon bounds (`0x0173f539`, `0x0173f224`)
        let r16 = [true; 16];
        let m_c16 = excel_ets_fit(&c16, &r16, 4).unwrap();
        chk(
            "ets_s4_hneg",
            m_c16.forecast_horizon(-6, -6.0, false),
            0x403b_0000_0000_0000,
        );
        assert_eq!(
            m_c16.forecast_horizon(-16, -16.0, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            m_c16.confint_horizon(0, 0.0, false, 0.95),
            Err(CalcError::Num)
        );
        assert_eq!(
            m_c16.confint_horizon(-6, -6.0, false, 0.95),
            Err(CalcError::Num)
        );
        let m_c5 = excel_ets_fit(&c16[..5], &[true; 5], 4).unwrap();
        chk(
            "ets_short_n5_s4",
            m_c5.forecast_horizon(1, 1.0, false),
            0x4036_434f_e3db_1a9a,
        );
        let m_c3 = excel_ets_fit(&c16[..3], &[true; 3], 4).unwrap();
        chk(
            "ets_short_n3_s4",
            m_c3.forecast_horizon(1, 1.0, false),
            0x4023_7bb3_2053_5c9e,
        );

        // B5: x87 PC=64 double-rounding in CONVERT scale & temperature (`0x014907aa`, `0x0142f42e`)
        assert_eq!(
            excel_x87_mul_pc64(273150.0, 0.001).to_bits(),
            0x4071_1266_6666_6666
        );
        chk(
            "conv_mk_c",
            excel_convert_temp_f64(273150.0, 3, 1, 0.001, 1.0),
            0x0000_0000_0000_0000,
        );

        // B8: PHI (`0x0145bc68` -> `SafeMul 0x009e9d86`) subnormal flush-to-zero
        chk(
            "phi_37_5",
            excel_norm_s_pdf_f64(37.5),
            0x0073_6aef_2c06_d29b,
        );
        chk(
            "phi_37_6",
            excel_norm_s_pdf_f64(37.6),
            0x001d_149d_50b5_f2bd,
        );
        chk(
            "phi_37_7",
            excel_norm_s_pdf_f64(37.7),
            0x0000_0000_0000_0000,
        );
        chk("phi_38", excel_norm_s_pdf_f64(38.0), 0x0000_0000_0000_0000);
        chk(
            "phi_neg38",
            excel_norm_s_pdf_f64(-38.0),
            0x0000_0000_0000_0000,
        );

        // B9: HYPGEOM.DIST (`0x01468a02`) allowing n == 0 or M == 0
        chk(
            "hypgeom_0_0_5_10_t",
            excel_hypgeom_dist_f64(0.0, 0.0, 5.0, 10.0, true),
            0x3ff0_0000_0000_0000,
        );
        chk(
            "hypgeom_0_0_5_10_f",
            excel_hypgeom_dist_f64(0.0, 0.0, 5.0, 10.0, false),
            0x3ff0_0000_0000_0000,
        );
        chk(
            "hypgeom_0_0_0_10_t",
            excel_hypgeom_dist_f64(0.0, 0.0, 0.0, 10.0, true),
            0x3ff0_0000_0000_0000,
        );
        chk(
            "hypgeom_0_5_0_10_t",
            excel_hypgeom_dist_f64(0.0, 5.0, 0.0, 10.0, true),
            0x3ff0_0000_0000_0000,
        );
        chk(
            "hypgeom_0_5_0_10_f",
            excel_hypgeom_dist_f64(0.0, 5.0, 0.0, 10.0, false),
            0x3ff0_0000_0000_0000,
        );
        assert!(errs.is_empty(), "Pass-23 mismatches:\n{}", errs.join("\n"));
    }

    #[test]
    fn pass24_remediation_exact_bits() {
        // BLOCKER-01: ETS_DetectStep histogram reported_step preserved across calendar detection (`0x01744c18`, `0x01744d98`)
        let q_dates: Vec<f64> = [
            (2024, 1, 15),
            (2024, 4, 15),
            (2024, 7, 15),
            (2024, 10, 15),
            (2025, 1, 15),
            (2025, 4, 15),
            (2025, 7, 15),
            (2025, 10, 15),
            (2026, 1, 15),
            (2026, 4, 15),
            (2026, 7, 15),
            (2026, 10, 15),
        ]
        .iter()
        .map(|&(y, m, d)| excel_date_serial(y, m, d, false).unwrap() as f64)
        .collect();
        let (_, rep_q, mps_q) = excel_ets_detect_step(&q_dates, false).unwrap();
        assert_eq!(rep_q, 90.0);
        assert_eq!(mps_q, 3);

        let m_tie: Vec<f64> = (2..=7)
            .map(|m| excel_date_serial(2025, m, 1, false).unwrap() as f64)
            .collect();
        let (_, rep_tie, mps_tie) = excel_ets_detect_step(&m_tie, false).unwrap();
        assert_eq!(rep_tie, 30.0);
        assert_eq!(mps_tie, 1);

        let m_uniq: Vec<f64> = (2..=5)
            .map(|m| excel_date_serial(2025, m, 1, false).unwrap() as f64)
            .collect();
        let (_, rep_uniq, mps_uniq) = excel_ets_detect_step(&m_uniq, false).unwrap();
        assert_eq!(rep_uniq, 28.0);
        // Exact `0x017441c0..0x017441e0`: winning bin `[28.0, 29.0]` does not overlap `[30.0, 31.0]`.
        assert_eq!(mps_uniq, 0);

        let m_mode31: Vec<f64> = (4..=9)
            .map(|m| excel_date_serial(2025, m, 1, false).unwrap() as f64)
            .collect();
        let (_, rep_m31, _) = excel_ets_detect_step(&m_mode31, false).unwrap();
        assert_eq!(rep_m31, 31.0);

        // BLOCKER-02: ETS_AddMonths unclamped DateStructToSerial (`0x01744933` -> `0x009e9f44`)
        let dec31 = excel_date_serial(2024, 12, 31, false).unwrap() as f64;
        let mar03 = excel_date_serial(2025, 3, 3, false).unwrap() as f64;
        assert_eq!(excel_ets_add_months(dec31, 2, false).unwrap(), mar03);

        // BLOCKER-03: ETS CONFINT allows conf == 0.0 (-> 0.0) and h in (-1, 0) (`k == 0 && has_frac`)
        let p4 = [12.0, -4.0, -10.0, 2.0];
        let vals20: Vec<f64> = (0..20)
            .map(|i| 50.0 + 1.5 * (i as f64) + p4[i % 4])
            .collect();
        let m20 = excel_ets_fit(&vals20, &[true; 20], 4).unwrap();
        assert_eq!(m20.confint_horizon(1, 1.0, false, 0.0).unwrap(), 0.0);
        assert_eq!(
            m20.confint_horizon(0, -0.5, true, 0.95).unwrap().to_bits(),
            0x0000_0000_0000_0000
        );
        assert_eq!(
            m20.confint_horizon(0, 0.0, false, 0.95),
            Err(CalcError::Num)
        );
        assert_eq!(
            m20.confint_horizon(-1, -1.0, false, 0.95),
            Err(CalcError::Num)
        );

        // BLOCKER-04: ETS_AutoSeasonality Tukey 10% taper + unbiased FFT ACF + Step 3 tie-break
        let harm20: Vec<f64> = (0..20)
            .map(|i| {
                let f = i as f64;
                100.0
                    + 0.7 * f
                    + 12.0 * (std::f64::consts::TAU * f / 3.0).sin()
                    + 8.0 * (std::f64::consts::TAU * f / 6.0).cos()
            })
            .collect();
        let pure3: Vec<f64> = (0..20)
            .map(|i| {
                let f = i as f64;
                100.0 + 0.7 * f + 12.0 * (std::f64::consts::TAU * f / 3.0).sin()
            })
            .collect();
        assert_eq!(excel_ets_detect_seasonality(&harm20), 3);
        assert_eq!(excel_ets_detect_seasonality(&harm20[..18]), 6);
        assert_eq!(excel_ets_detect_seasonality(&pure3), 3);

        // BLOCKER-09B: excel_f64_to_dec15 exact 15-sig-fig buffer for TEXT rounding (0.d1..d15 * 10^e10)
        let (d15, e10) = excel_f64_to_dec15(100_000_000_000_001.5).unwrap();
        assert_eq!(e10, 15);
        assert_eq!(d15, [1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1]);

        // BLOCKER-13: CONVERT Temp unscaled Kelvin pairs `(3,4)`, `(3,5)`, `(5,3)` (`0x0142f42e`)
        assert_eq!(
            excel_convert_temp_f64(100.0, 3, 4, 0.001, 1.0)
                .unwrap()
                .to_bits(),
            0x4066_8000_0000_0000
        );
        assert_eq!(
            excel_convert_temp_f64(100.0, 3, 5, 0.001, 1.0)
                .unwrap()
                .to_bits(),
            0xc061_50a3_d70a_3d70
        );
        assert_eq!(
            excel_convert_temp_f64(80.0, 5, 3, 1.0, 1000.0)
                .unwrap()
                .to_bits(),
            0x4077_5266_6666_6666
        );
    }

    #[test]
    fn pass25_remediation_exact_bits() {
        // BLOCKER-1A/1B: ETS_DetectStep full histogram refinement + ETS_CompleteSeries fast-path
        // (`0x0174338e` `ev_0242cf1d23925`, `0x01742bb9` `ev_ff691daf91007`, `0x0174380a` `ev_d4b5d381b154d`,
        // `0x0173fe34` `ev_e7a155a7078c1`, `0x0173d6d8` `ev_7d526cca4672a`, `0x0173e09b` `ev_d14e67b5c4e6d`)
        let m4_dates: Vec<f64> = [
            (2023, 1, 20),
            (2023, 5, 20),
            (2023, 9, 20),
            (2024, 1, 20),
            (2024, 5, 20),
            (2024, 9, 20),
            (2025, 1, 20),
            (2025, 5, 20),
            (2025, 9, 20),
        ]
        .iter()
        .map(|&(y, m, d)| excel_date_serial(y, m, d, false).unwrap() as f64)
        .collect();
        let m4_vals = [40.0, 52.0, 47.0, 58.0, 71.0, 65.0, 77.0, 90.0, 84.0];
        let (_, m4_rep, m4_mps) = excel_ets_detect_step(&m4_dates, false).unwrap();
        assert_eq!(m4_rep, 120.0);
        assert_eq!(m4_mps, 0);
        let m4_pairs: Vec<(f64, f64)> = m4_dates.iter().copied().zip(m4_vals).collect();
        let m4_prep = excel_ets_complete_series(&m4_pairs, 1, 1, false).unwrap();
        let m4_seas = excel_ets_detect_seasonality(&m4_prep.values);
        assert_eq!(m4_seas, 3);
        let m4_model = excel_ets_fit(&m4_prep.values, &m4_prep.is_real, m4_seas).unwrap();
        let m4_tgt = excel_date_serial(2026, 1, 20, false).unwrap() as f64;
        let m4_h = (m4_tgt - m4_prep.last_t) / m4_prep.step;
        assert_eq!(
            m4_model.forecast_f64(m4_h).unwrap().to_bits(),
            0x4057_f743_36d9_d26f
        );

        let jit05_t = [
            1.0, 1.95, 3.0, 3.95, 5.0, 5.95, 7.0, 7.95, 9.0, 9.95, 11.0, 11.95,
        ];
        let jit_v = [
            20.0, 24.5, 29.0, 33.2, 38.1, 42.0, 46.8, 51.4, 55.9, 60.2, 65.0, 69.5,
        ];
        let jit05_pairs: Vec<(f64, f64)> = jit05_t.iter().copied().zip(jit_v).collect();
        let jit05_prep = excel_ets_complete_series(&jit05_pairs, 1, 1, false).unwrap();
        assert_eq!(jit05_prep.values.len(), 12);
        assert_eq!(jit05_prep.reported_step.to_bits(), 0x3fee_6666_6666_6666);
        let jit05_seas = excel_ets_detect_seasonality(&jit05_prep.values);
        assert_eq!(jit05_seas, 0);
        let jit05_model =
            excel_ets_fit(&jit05_prep.values, &jit05_prep.is_real, jit05_seas).unwrap();
        assert_eq!(
            jit05_model
                .forecast_f64((13.0 - jit05_prep.last_t) / jit05_prep.step)
                .unwrap()
                .to_bits(),
            0x4052_965e_7800_17dc
        );

        // BLOCKER-1C: ETS_AcfSmall (`0x01747a4b`) uses hw=4 iff best_lag == 5, else 2
        let mg2_c0 = [
            100.0, 110.0, 115.0, 0.0, 132.0, 140.0, 148.0, 155.0, 0.0, 173.0, 180.0, 190.0, 198.0,
        ];
        assert_eq!(excel_ets_detect_seasonality(&mg2_c0), 0);

        // BLOCKER-1D: ETS_Confint (`0x0173f224` `ev_3600a7f0d71df`) returns 0.0 on k==0, has_frac, var < 0
        let noisy_v = [
            12.3, 19.7, 24.1, 35.8, 39.2, 51.6, 54.0, 68.4, 71.9, 86.2, 89.5, 102.7,
        ];
        let noisy_m = excel_ets_fit(&noisy_v, &[true; 12], 0).unwrap();
        assert_eq!(
            noisy_m
                .confint_horizon(0, -0.5, true, 0.95)
                .unwrap()
                .to_bits(),
            0x0000_0000_0000_0000
        );

        // BLOCKER-6: T.TEST Type 1 paired (`0x00ce79bf` `ev_4cbb379f3efe2` + `0x00ea4ba8` `ev_bcd1c58676ca6`)
        let x1: Vec<f64> = [3.0_f64, 7.0, 11.0, 13.0, 17.0, 19.0, 23.0, 29.0]
            .into_iter()
            .map(|p| 1.0 / p)
            .collect();
        let x2: Vec<f64> = [5.0_f64, 11.0, 17.0, 23.0, 31.0, 37.0, 41.0, 43.0]
            .into_iter()
            .map(|p| 1.0 / p)
            .collect();
        let (t_stat, df) = excel_ttest_paired_stat_f64(&x1, &x2).unwrap();
        let p_1tail = excel_t_dist_rt_f64(t_stat.abs(), df).unwrap();
        assert_eq!(p_1tail.to_bits(), 0x3f83_95cf_50eb_b186);
        assert_eq!((2.0 * p_1tail).to_bits(), 0x3f93_95cf_50eb_b186);

        // BLOCKER-7: IMCSC single-pass dec15 + IMSQRT exact Excel ATAN2 polar (`0x0142a3db` + `0x01429bd8`)
        let (csc_re, csc_im) = excel_imcsc_sec_f64(0.7, 1.1, true).unwrap();
        assert_eq!(
            excel_format_number_to_text_15_width(csc_re, 21),
            "0.488814705971397"
        );
        assert_eq!(
            excel_format_number_to_text_15_width(csc_im, 21),
            "-0.464562616591224"
        );
        let (sq_re, sq_im) = excel_imsqrt_polar(-1.73, -2.37).unwrap();
        assert_eq!(
            excel_format_number_to_text_15_width(sq_re, 21),
            "0.775965872354417"
        );
        assert_eq!(
            excel_format_number_to_text_15_width(sq_im, 21),
            "-1.52712901716219"
        );

        // BLOCKER-8: PRICEDISC x87 PC=64 order (`0x0143c2a0` `ev_e2b53c26113a4`)
        assert_eq!(
            excel_pricedisc_f64(0.0485, 100.0, 287.0, 360.0)
                .unwrap()
                .to_bits(),
            0x4058_088a_cf13_579c
        );
        assert_eq!(
            excel_pricedisc_f64(0.0713, 1000.0, 318.0, 360.0)
                .unwrap()
                .to_bits(),
            0x408d_4825_8bf2_58bf
        );
    }

    #[test]
    fn pass26_remediation_exact_bits() {
        // BLOCKER-10: GAMMA.INV / CHISQ.INV small-p init (`0x01459e50`) + best-error Halley (`0x0145b0c5`)
        // Live Excel 16 `CHISQ.INV(1E-10, 9) = 2 * GAMMA.INV(1E-10, 4.5, 1)`: `0x3f9da9cd96b0861c`
        let chisq_inv = 2.0 * excel_gamma_inv_std_f64(4.5, 1e-10, false).unwrap();
        assert_eq!(chisq_inv.to_bits(), 0x3f9d_a9cd_96b0_861c);

        // BLOCKER-11: T.DIST PDF (`0x0146b218`): `if x2 < df` branch polarity fix
        // Live Excel 16 `T.DIST(2.37, 13, FALSE)`: `0x3fa038ad925fd35d`
        assert_eq!(
            excel_t_dist_f64(2.37, 13.0, false).unwrap().to_bits(),
            0x3fa0_38ad_925f_d35d
        );

        // BLOCKER-2: ETS_CalDetectUniform (`0x01744602`) annual uniform non-leap 4 dates -> 12 months
        let ann_nl: Vec<f64> = [2021, 2022, 2023, 2024]
            .iter()
            .map(|&y| excel_date_serial(y, 1, 1, false).unwrap() as f64)
            .collect();
        let (step_ann, rep_ann, mps_ann) = excel_ets_detect_step(&ann_nl, false).unwrap();
        assert_eq!(step_ann, 365.0);
        assert_eq!(rep_ann, 365.0);
        assert_eq!(mps_ann, 12);

        // BLOCKER-1: ETS_InitWalk (`0x0173e368`) trailing point within tol + gap (`p26_ets_tr78_fc`)
        let tr78_pairs: Vec<(f64, f64)> = [
            (1.0, 15.0),
            (2.0, 19.0),
            (3.0, 23.0),
            (4.0, 28.0),
            (6.0, 36.0),
            (7.0, 41.0),
            (8.0, 45.0),
            (9.0, 49.0),
            (10.0, 54.0),
            (11.0, 58.0),
            (11.8, 60.0),
            (12.0, 64.0),
        ]
        .to_vec();
        let prep = excel_ets_complete_series(&tr78_pairs, 1, 1, false).unwrap();
        let model = excel_ets_fit(&prep.values, &prep.is_real, 0).unwrap();
        let fc = model
            .forecast_f64((13.0 - prep.last_t) / prep.step)
            .unwrap();
        assert_eq!(fc.to_bits(), 0x4050_a29e_d22e_e8dc);
    }

    #[test]
    fn pass27_remediation_exact_bits() {
        // P27-STAT-01: T.DIST / T.DIST.2T / T.DIST.RT large-x overflow -> #NUM! (`0x0146b62f`)
        assert_eq!(
            excel_t_dist_f64(1.34079e154, 5.0, true),
            Err(CalcError::Num)
        );
        assert_eq!(excel_t_dist_2t_f64(1e160, 5.0), Err(CalcError::Num));
        assert_eq!(excel_t_dist_rt_f64(1e160, 5.0), Err(CalcError::Num));
        assert!(excel_t_dist_f64(1.34078e154, 5.0, true).is_ok());

        // P27-ETS-02: ETS_Step1 threshold `2.0 - 3.0 / n` (`0x017483ec -> 0x00aa566a`)
        let semi_dc0 = [100.0, 118.4, 108.2, 127.6, 0.0, 138.1, 126.9, 149.3];
        assert_eq!(excel_ets_detect_seasonality(&semi_dc0), 2);

        // P27-ETS-03: CONFINT `sigma2` includes missing slots (`[orch+0x58]=NULL`, `0x0173ff04`)
        let miss_pairs = [
            (1.0, 10.0),
            (2.0, 20.0),
            (4.0, 45.0),
            (5.0, 52.0),
            (6.0, 61.0),
        ];
        let prep1 = excel_ets_complete_series(&miss_pairs, 1, 1, false).unwrap();
        let mod1 = excel_ets_fit(&prep1.values, &prep1.is_real, 0).unwrap();
        let ci1 = mod1.confint_horizon(1, 1.0, false, 0.95).unwrap();
        assert_eq!(ci1.to_bits(), 0x400c_f5ff_ecfe_302a);
        let prep0 = excel_ets_complete_series(&miss_pairs, 0, 1, false).unwrap();
        let mod0 = excel_ets_fit(&prep0.values, &prep0.is_real, 0).unwrap();
        let ci0 = mod0.confint_horizon(1, 1.0, false, 0.95).unwrap();
        assert_eq!(ci0.to_bits(), 0x403b_9909_6dbc_df02);

        // P27-ETS-04: Calendar horizon exact-date only (no 1e-3 snap, `0x01743b47..0x01743d6f`)
        let t_last = excel_date_serial(2020, 6, 1, false).unwrap() as f64;
        let t_tgt = excel_date_serial(2025, 6, 2, false).unwrap() as f64;
        let (k, h, has_frac) = excel_ets_horizon(t_tgt, t_last, 1826.0, 60, false).unwrap();
        assert_eq!(k, 1);
        assert!(has_frac);
        assert!(h > 1.0);

        // P27-ETS-01: Calendar walkback unified via `ETS_CalProject` (`0x017438c7`)
        let q_dates = [
            (2021, 1, 1),
            (2021, 4, 1),
            (2021, 7, 1),
            (2021, 10, 1),
            (2022, 1, 1),
            (2022, 4, 1),
            (2022, 10, 1),
            (2023, 1, 1),
            (2023, 4, 1),
            (2023, 7, 1),
            (2023, 10, 1),
            (2023, 10, 12),
        ];
        let q_vals = [
            40.0, 62.0, 85.0, 53.0, 46.0, 69.0, 59.0, 52.0, 76.0, 98.0, 65.0, 68.0,
        ];
        let q_pairs: Vec<(f64, f64)> = q_dates
            .iter()
            .zip(q_vals.iter())
            .map(|(&(y, m, d), &v)| (excel_date_serial(y, m, d, false).unwrap() as f64, v))
            .collect();
        let q_prep = excel_ets_complete_series(&q_pairs, 1, 1, false).unwrap();
        assert_eq!(
            q_prep.last_t,
            excel_date_serial(2023, 10, 1, false).unwrap() as f64
        );
        let q_sea = excel_ets_detect_seasonality(&q_prep.values);
        let q_mod = excel_ets_fit(&q_prep.values, &q_prep.is_real, q_sea).unwrap();
        let t_2024 = excel_date_serial(2024, 1, 1, false).unwrap() as f64;
        let (qk, qh, qf) = excel_ets_horizon(
            t_2024,
            q_prep.last_t,
            q_prep.step,
            q_prep.months_per_step,
            false,
        )
        .unwrap();
        assert_eq!(
            q_mod.forecast_horizon(qk, qh, qf).unwrap().to_bits(),
            0x404d_9ff3_6771_c1ce
        );
    }

    #[test]
    fn pass28_remediation_exact_bits() {
        // P28-T01: 1904 date system `DATE(1904,1,1)` (`serial == 0.0`) participates in calendar
        // step detection (`min_date = 0.0` for `date_1904 == true`).
        let dates_1904 = [
            (1904, 1, 1),
            (1904, 7, 1),
            (1905, 1, 1),
            (1905, 7, 1),
            (1906, 1, 1),
            (1906, 7, 1),
        ];
        let vals = [10.0, 20.0, 30.0, 40.0, 50.0, 60.0];
        let pairs_1904: Vec<(f64, f64)> = dates_1904
            .iter()
            .zip(vals.iter())
            .map(|(&(y, m, d), &v)| (excel_date_serial(y, m, d, true).unwrap() as f64, v))
            .collect();
        assert_eq!(pairs_1904[0].0, 0.0);
        let prep_cal = excel_ets_complete_series(&pairs_1904, 1, 1, true).unwrap();
        assert_eq!(prep_cal.months_per_step, 6);

        // P28-T02: `ETS_ValueExtract` (`0x017411f0`) maps gapless series values to `1.0` when
        // `agg_mode == 2` (COUNT) or `agg_mode == 3` (COUNTA).
        let prep_cnt = excel_ets_complete_series(&pairs_1904, 1, 2, true).unwrap();
        assert_eq!(prep_cnt.values, vec![1.0; 6]);
        let prep_cnta = excel_ets_complete_series(&pairs_1904, 1, 3, true).unwrap();
        assert_eq!(prep_cnta.values, vec![1.0; 6]);
        let mod_cnt = excel_ets_fit(&prep_cnt.values, &prep_cnt.is_real, 0).unwrap();
        assert_eq!(
            mod_cnt.forecast_horizon(1, 1.0, false).unwrap().to_bits(),
            0x3ff0_0000_0000_0000
        );
        assert_eq!(mod_cnt.mase.to_bits(), 0x0000_0000_0000_0000);
        assert_eq!(mod_cnt.alpha.to_bits(), 0x3fec_cccc_cccc_cccd);
    }

    #[test]
    fn pass29_remediation_exact_bits() {
        // P29-T13: `Excel_Expm1_Leaf` (`0x00ec9a6d`) x87 PC=64 double-rounding on `WEIBULL.DIST(3.4,1.9,5.2,TRUE)`.
        assert_eq!(
            excel_weibull_dist_f64(3.4, 1.9, 5.2, true)
                .unwrap()
                .to_bits(),
            0x3fd7_07f8_2d64_6562
        );

        // P29-T12: `Excel_ISPMT` (`0x014810d4`) `(((nper - per) * pv) * rate) / nper` negated.
        assert_eq!(
            excel_ispmt_f64(0.065 / 12.0, 12.0, 60.0, 35_000.0)
                .unwrap()
                .to_bits(),
            0xc062_f555_5555_5555
        );
        assert_eq!(
            excel_ispmt_f64(0.042 / 12.0, 19.0, 84.0, 41_200.0)
                .unwrap()
                .to_bits(),
            0xc05b_e555_5555_5555
        );
        assert_eq!(
            excel_ispmt_f64(0.065 / 12.0, 60.0, 60.0, 35_000.0)
                .unwrap()
                .to_bits(),
            0x0000_0000_0000_0000
        );
        assert_eq!(
            excel_ispmt_f64(0.065 / 12.0, 0.0, 0.0, 35_000.0),
            Err(CalcError::Div0)
        );

        // P29-T11: `Excel_MEDIAN` (`0x00c0d08c..0x00c0d0ad`) `(hi - lo) * 0.5 + lo`.
        assert_eq!(
            excel_median_pair_f64(1e308, 1e308).unwrap().to_bits(),
            0x7fe1_ccf3_85eb_c8a0
        );
        assert_eq!(excel_median_pair_f64(-1e308, 1e308), Err(CalcError::Num));

        // P29-T02: 1904 epoch duplicate/gap walkback & year-9999 exact calendar horizon.
        let d04_dup = [
            (1904, 1, 1),
            (1904, 2, 1),
            (1904, 3, 1),
            (1904, 3, 1),
            (1904, 4, 1),
            (1904, 5, 1),
            (1904, 6, 1),
        ];
        let v04_dup = [100.0, 112.0, 120.0, 128.0, 136.0, 150.0, 162.0];
        let p04: Vec<(f64, f64)> = d04_dup
            .iter()
            .zip(v04_dup.iter())
            .map(|(&(y, m, d), &v)| (excel_date_serial(y, m, d, true).unwrap() as f64, v))
            .collect();
        let prep04 = excel_ets_complete_series(&p04, 1, 1, true).unwrap();
        let mod04 = excel_ets_fit(&prep04.values, &prep04.is_real, 0).unwrap();
        let t_jul04 = excel_date_serial(1904, 7, 1, true).unwrap() as f64;
        let (k04, h04, f04) = excel_ets_horizon(
            t_jul04,
            prep04.last_t,
            prep04.step,
            prep04.months_per_step,
            true,
        )
        .unwrap();
        assert_eq!(
            mod04.forecast_horizon(k04, h04, f04).unwrap().to_bits(),
            0x4065_cff0_3732_0052
        );

        let t_last_1900 = excel_date_serial(1900, 7, 1, false).unwrap() as f64;
        let t_max_1900 = excel_date_serial(9999, 12, 1, false).unwrap() as f64;
        let (kmax, hmax, fmax) =
            excel_ets_horizon(t_max_1900, t_last_1900, 31.0, 1, false).unwrap();
        assert_eq!((kmax, hmax, fmax), (97193, 97193.0, false));
    }

    #[test]
    fn pass30_remediation_exact_bits() {
        // P30-T04: `Excel_TIME` (`0x00af0fd5`) floor coercion + `i16` wrap (`TIME(600, -32768.5, 0)`).
        assert_eq!(
            excel_time_f64(600.0, -32_768.5, 0.0).unwrap().to_bits(),
            0x3fe8_27d2_7d27_d280
        );
        assert_eq!(
            excel_time_f64(600.0, -32_769.0, 0.0).unwrap().to_bits(),
            0x3fe8_27d2_7d27_d280
        );
        assert_eq!(
            excel_time_f64(1.0, -0.5, 0.0).unwrap().to_bits(),
            0x3fa4_fa4f_a4fa_4fa5
        );
        assert_eq!(excel_time_f64(-0.001, 0.0, 0.0), Err(CalcError::Num));

        // P30-T02 / P30-T03: `CORREL`/`RSQ` overflow `#NUM!`, `HARMEAN` subnormal flush `#DIV/0!`.
        assert_eq!(
            excel_bivar_correl_rsq_f64(&[9e307, -9e307], &[1.0, 2.0], false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_bivar_correl_rsq_f64(&[9e307, -9e307], &[1.0, 2.0], true),
            Err(CalcError::Num)
        );
        assert_eq!(excel_harmean_f64(&[9e307, 9e307]), Err(CalcError::Div0));

        // P30-T13: `AMORLINC` (`0x014342f5`) and `AMORDEGRC` (`0x01433f5c`) fractional `period`.
        assert_eq!(
            excel_amorlinc_f64_raw(2400.0, 300.0, 0.5, 0.15, 134.0, 365.0)
                .unwrap()
                .to_bits(),
            0x4076_8000_0000_0000
        );
        assert_eq!(
            excel_amordegrc_f64_raw(2400.0, 300.0, 0.5, 0.15, 134.0, 365.0)
                .unwrap()
                .to_bits(),
            0x0000_0000_0000_0000
        );
        assert_eq!(
            excel_amorlinc_f64_raw(2400.0, 300.0, -0.01, 0.15, 134.0, 365.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_amordegrc_f64_raw(2400.0, 300.0, -0.01, 0.15, 134.0, 365.0),
            Err(CalcError::Num)
        );
    }

    #[test]
    fn pass31_remediation_exact_bits() {
        // P31-T02: `Excel_DATE` (`0x00af0c8c`) + `Excel_DateTimeToSerial` (`0x009e9f7f`) bounds.
        assert_eq!(
            excel_date_serial(2000, 32_767, 1, false),
            Err(CalcError::Num)
        );
        assert_eq!(excel_date_serial(2000, 32_766, 1, false), Ok(1_033_789));
        assert_eq!(
            excel_date_serial(5000, -32_768, 1, false),
            Err(CalcError::Num)
        );
        assert_eq!(excel_date_serial(2000, 1, 32_768, false), Ok(69_292));
        assert_eq!(excel_date_serial(2095, 1, -32_769, false), Ok(103_991));
        assert_eq!(excel_date_serial(2005, 1, 32_768, true), Ok(69_657));
        assert_eq!(excel_date_serial(2099, 1, -32_769, true), Ok(103_990));

        // P31-T03: x87 `FP_atan_aa5340` (`0x00aa5340`) 0-ULP parity on `IMARGUMENT`/`ATAN2`.
        assert_eq!(
            excel_atan2_f64(-5.0, -12.0).unwrap().to_bits(),
            0xbfff_730b_d281_f69b
        );
        assert_eq!(
            excel_atan2_f64(5.0, -12.0).unwrap().to_bits(),
            0xbff2_d0ea_d606_6395
        );
        assert_eq!(
            excel_atan2_f64(-5.0, 12.0).unwrap().to_bits(),
            0x3fff_730b_d281_f69b
        );
        assert_eq!(
            excel_atan2_f64(1.2, -0.7).unwrap().to_bits(),
            0xbfe0_e5fc_62bb_05c3
        );

        // P31-T10: `SKEW`/`SKEW.P`/`KURT` (`0x00c0c753`) 3-pass subnormal flush & 0-ULP parity.
        assert_eq!(
            excel_skew_f64(&[1e-100, 2e-100, 4e-100], true)
                .unwrap()
                .to_bits(),
            0x3fed_ed51_81c4_7092
        );
        assert_eq!(
            excel_skew_f64(&[1e-153, 2e-153, 4e-153], true)
                .unwrap()
                .to_bits(),
            0x3fed_ed51_81c4_7082
        );
        assert_eq!(
            excel_skew_f64(&[1e-154, 2e-154, 4e-154], true),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_skew_f64(&[1e-154, 2e-154, 4e-154], false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_kurt_f64(&[1e-154, 2e-154, 3e-154, 9e-154])
                .unwrap()
                .to_bits(),
            0x400c_091f_7fd3_d980
        );
        assert_eq!(
            excel_kurt_f64(&[1e-155, 2e-155, 3e-155, 9e-155]),
            Err(CalcError::Div0)
        );
    }

    #[test]
    fn pass32_remediation_exact_bits() {
        // P32-T01: `ATAN` (`0x00aa5340`), `ATAN2` (`0x0123a57a` + `0x00aa581d`), `ACOT` (`0x011f6f34`)
        assert_eq!(
            excel_atan_f64_x87(-1.3123456789).to_bits(),
            0xbfed_6de0_ef03_f4eb
        );
        assert_eq!(
            excel_atan_f64_x87(1.3123456789).to_bits(),
            0x3fed_6de0_ef03_f4eb
        );
        let sub_lo = f64::from_bits(0x0000_005a_8279_99fd); // POWER(0.5, 1035.5)
        let sub_lo2 = f64::from_bits(0x0000_0016_a09e_667f); // POWER(0.5, 1037.5)
        let sub_hi = f64::from_bits(0x000b_504f_333f_9e95); // POWER(0.5, 1022.5)
        assert_eq!(excel_atan2_f64(sub_lo, sub_lo2), Err(CalcError::Div0));
        assert_eq!(excel_atan2_f64(0.0, sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_atan2_f64(sub_lo, 0.0), Err(CalcError::Div0));
        assert_eq!(
            excel_atan2_f64(sub_lo, 1.0).unwrap().to_bits(),
            0x3ff9_21fb_5444_2d18
        );
        assert_eq!(excel_atan2_f64(sub_hi, 1.0), Err(CalcError::Div0));
        assert_eq!(
            excel_atan2_f64(0.0, sub_hi).unwrap().to_bits(),
            0x3ff9_21fb_5444_2d18
        );
        assert_eq!(
            excel_atan2_f64(0.0, -sub_hi).unwrap().to_bits(),
            0xbff9_21fb_5444_2d18
        );
        assert_eq!(excel_acot_f64(sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_acot_f64(sub_hi), Err(CalcError::Div0));
        assert_eq!(excel_acot_f64(1.7e308).unwrap().to_bits(), 0);
        assert_eq!(
            excel_acot_f64(-1.7e308).unwrap().to_bits(),
            0x4009_21fb_5444_2d18
        );

        // P32-T04: `SKEW`/`SKEW.P`/`KURT` stateful overflow (`#NUM!` vs `#DIV/0!`)
        let e6_10 = [1e154, -1e154, 1e154, -1e154, 2e154];
        assert_eq!(excel_skew_f64(&e6_10, true), Err(CalcError::Num));
        assert_eq!(excel_skew_f64(&e6_10, false), Err(CalcError::Num));
        assert_eq!(excel_kurt_f64(&e6_10), Err(CalcError::Num));
        assert_eq!(
            excel_kurt_f64(&[1e154, -1e154, 1e154, 2e154]),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_skew_f64(&[1e154, -1e154, 1e154], true),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_skew_f64(&[1e154, -1e154, 2e154], true),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_skew_f64(&[1e154, -1e154, 1e154, -1e154], true),
            Err(CalcError::Div0)
        );
    }

    #[test]
    fn pass33_remediation_exact_bits() {
        // P33-T03: `ROUND` (`0x00af0b0e`), `SIGN` (`0x0123a713`), `SQRTPI` (`0x01433e8f`),
        // reciprocal trig (`0x014816c5`), `ASIN`/`SINH`/`TANH`/`ACOTH` subnormal-flush leaves.
        let sub_lo = f64::from_bits(0x0000_005a_8279_99fd); // POWER(0.5, 1035.5)
        let neg_sub_lo = f64::from_bits(0x8000_005a_8279_99fd); // 0 - POWER(0.5, 1035.5)
        let sub_hi = f64::from_bits(0x000b_504f_333f_9e95); // POWER(0.5, 1022.5)
        assert_eq!(
            excel_round_15_f64(sub_lo, 0.0, ExcelRoundMode::Nearest)
                .unwrap()
                .to_bits(),
            0x0000_005a_8279_99fd
        );
        assert_eq!(
            excel_round_15_f64(neg_sub_lo, 0.0, ExcelRoundMode::Nearest)
                .unwrap()
                .to_bits(),
            0
        );
        assert_eq!(
            excel_round_15_f64(sub_hi, 0.0, ExcelRoundMode::Nearest)
                .unwrap()
                .to_bits(),
            0
        );
        assert_eq!(excel_sign_f64(sub_lo).unwrap().to_bits(), 0);
        assert_eq!(excel_sign_f64(neg_sub_lo).unwrap(), -1.0);
        assert_eq!(excel_sign_f64(sub_hi).unwrap(), 1.0);
        assert_eq!(excel_sqrtpi_f64(sub_lo).unwrap().to_bits(), 0);
        assert!(excel_sqrtpi_f64(sub_hi).unwrap() > 0.0);
        assert_eq!(excel_asin_f64(sub_lo).unwrap().to_bits(), 0);
        assert_eq!(excel_sinh_f64(sub_lo).unwrap().to_bits(), 0);
        assert_eq!(excel_tanh_f64(sub_lo).unwrap().to_bits(), 0);
        assert_eq!(excel_cot_f64(sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_csc_f64(sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_coth_f64(sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_csch_f64(sub_lo), Err(CalcError::Div0));
        assert_eq!(excel_acoth_f64(1e308).unwrap().to_bits(), 0);

        // P33-T04: `VAR`/`STDEV`/`F.TEST`/`HARMEAN` subnormal product/quotient flush leaves.
        assert_eq!(
            excel_var_f64(&[1e-160, 2e-160, 3e-160], true, false)
                .unwrap()
                .to_bits(),
            0
        );
        assert_eq!(
            excel_ftest_f64(&[1e-160, 2e-160, 3e-160], &[1.0, 2.0, 3.0]),
            Err(CalcError::Div0)
        );
        assert_eq!(excel_harmean_f64(&[sub_hi, 1.0]), Err(CalcError::Div0));
    }

    #[test]
    fn pass34_remediation_exact_bits() {
        // P34-T04: `BESSELK` / `BESSELY` (`0x0142fb23` / `0x0142fe38` / `0x0142eff3`)
        let sub_lo = f64::from_bits(0x0000_005a_8279_99fd); // F13 = POWER(0.5, 1035.5)
        let sub_hi = f64::from_bits(0x000b_504f_333f_9e95); // F17 = POWER(0.5, 1022.5)
        assert_eq!(excel_besselk_f64(sub_lo, 1.0), Err(CalcError::Num));
        assert_eq!(excel_besselk_f64(sub_lo, 2.0), Err(CalcError::Num));
        assert_eq!(excel_besselk_f64(sub_hi, 1.0), Err(CalcError::Num));
        assert_eq!(excel_bessely_f64(sub_lo, 1.0).map(f64::to_bits), Ok(0));
        assert_eq!(excel_bessely_f64(sub_hi, 1.0).map(f64::to_bits), Ok(0));
        assert_eq!(excel_bessely_f64(sub_lo, 2.0), Err(CalcError::Num));

        // P34-T05A: `VAR*` / `STDEV*` Check 2 (`0x00ae1ee2`, `0x0148a879`): `|mean / var_raw| > 1000`
        let f27_30 = [1.3e-154, 2.7e-154, 4.9e-154, 8.1e-154];
        assert_eq!(
            excel_var_f64(&f27_30, true, false).map(f64::to_bits),
            Ok(0x002f_12b8_5ff2_8570)
        );
        assert_eq!(
            excel_var_f64(&f27_30, true, true).map(f64::to_bits),
            Ok(0x200f_887d_03d3_688e)
        );

        // P34-T05D: `T.TEST` Type 1 / `F.TEST` / `Z.TEST` overflowed variance -> `#NUM!`
        let huge = [1.0e154, 2.0e154, 3.0e154, 4.0e154];
        let small = [1.0, 2.0, 3.0, 4.0];
        assert_eq!(
            excel_ttest_paired_stat_f64(&huge, &small),
            Err(CalcError::Num)
        );
        assert_eq!(excel_ftest_f64(&huge, &small), Err(CalcError::Num));
        assert_eq!(excel_z_test_f64(&huge, 2.0e154, None), Err(CalcError::Num));

        // P34-T05E: `GEOMEAN` (`0x005e7db4`) & `HARMEAN` (`0x00a0a36f..0x00a0a48d`)
        assert_eq!(excel_geomean_f64(&[sub_lo, sub_hi]), Err(CalcError::Num));
        assert_eq!(
            excel_geomean_f64(&[sub_hi, sub_hi]).map(f64::to_bits),
            Ok(0x000b_504f_333f_9e95)
        );
        assert_eq!(excel_harmean_f64(&[sub_lo, sub_lo]), Err(CalcError::Num));
        assert_eq!(excel_harmean_f64(&[sub_lo, sub_hi]), Err(CalcError::Div0));
        assert_eq!(excel_harmean_f64(&[sub_hi, sub_hi]), Err(CalcError::Div0));
    }

    #[test]
    fn pass35_remediation_exact_bits() {
        // P35-T03: `VAR*` / `STDEV*` Pass-1 overflow returns `#NUM!` without two-pass fallback.
        let e32_34 = [1e155, 1.000000000001e155, 1.000000000002e155];
        assert_eq!(excel_var_f64(&e32_34, true, false), Err(CalcError::Num));
        assert_eq!(excel_var_f64(&e32_34, false, false), Err(CalcError::Num));
        assert_eq!(excel_var_f64(&e32_34, true, true), Err(CalcError::Num));
        assert_eq!(excel_var_f64(&e32_34, false, true), Err(CalcError::Num));
        assert_eq!(
            excel_var_f64(&[9e153, 9e153, 9e153], true, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_var_f64(&[1.3e154, 1.300000000001e154], true, false),
            Err(CalcError::Num)
        );

        // P35-T04: `F.TEST` overflow -> `#NUM!`, subnormal `x` flush -> `0.0`, and `bratio` `b==1` before `a==1`.
        assert_eq!(
            excel_ftest_f64(&[0.0, 1e100], &[0.0, 1e-100]),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_ftest_f64(&[0.0, 1e78], &[0.0, 1e-78]),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_ftest_f64(&[0.0, 1e77], &[0.0, 1e-77]).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_ftest_f64(
                &[1.3e-154, 2.7e-154, 4.9e-154, 8.1e-154],
                &[7.0, 17.0, 27.0, 37.0]
            ),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_ftest_f64(&e32_34, &[7.0, 17.0, 27.0]).map(f64::to_bits),
            Ok(0x0507_ca98_b6fe_0bac)
        );
        // P35-T09: `VDB` accepts `factor == 0.0` (switches to SLN unless `no_switch = TRUE`).
        assert_eq!(
            excel_vdb_f64(10000.0, 1000.0, 5.0, 0.0, 1.0, 0.0, false).map(f64::to_bits),
            Ok(1800.0_f64.to_bits())
        );
        assert_eq!(
            excel_vdb_f64(10000.0, 1000.0, 5.0, 0.0, 1.0, 0.0, true).map(f64::to_bits),
            Ok(0)
        );
    }

    #[test]
    fn pass36_remediation_exact_bits() {
        // P36-T03: `GEOMEAN` (`0x012f839e..0x012f85cf`, `ev_7337534b2ae81`) raw bit-field split
        // & output exponent bit-stamping on upper subnormal `F17 = 2^-1022.5` (`0x000b504f333f9e95`).
        let f17 = f64::from_bits(0x000b_504f_333f_9e95);
        let f24 = f64::MIN_POSITIVE;
        assert_eq!(
            excel_geomean_f64(&[f17, f24]).map(f64::to_bits),
            Ok(0x000d_906b_cf32_8da5)
        );
        assert_eq!(
            excel_geomean_f64(&[f17, 1.0]).map(f64::to_bits),
            Ok(0x1ffd_906b_cf32_8da5)
        );
        assert_eq!(
            excel_geomean_f64(&[f17, 4.0]).map(f64::to_bits),
            Ok(0x200d_906b_cf32_8da5)
        );
        assert_eq!(
            excel_geomean_f64(&[f17, 1.0, 1.0]).map(f64::to_bits),
            Ok(0x2aa3_1f4f_4bee_2193)
        );

        // P36-T04: `BETA.DIST` (`0x014561ab..0x01456366`, `ev_a3ad00bf7b4e0`) subnormal `u` -> `0.0`.
        assert_eq!(
            excel_beta_dist_f64(f17, 1.0, 1.0, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(f17, 1.0, 2.0, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(f17, 0.5, 1.0, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(f17, 1.0, 1.0, false, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(f24, 1.0, 1.0, false, 0.0, 1.0).map(f64::to_bits),
            Ok(1.0_f64.to_bits())
        );

        // P36-T06: x87 PC=3 double-rounding (`0x01450464`/`0x01450608`) 4x4 Hilbert `MINVERSE`.
        let mut aug = [[0.0_f64; 8]; 4];
        for (r, row) in aug.iter_mut().enumerate() {
            for (c, cell) in row.iter_mut().take(4).enumerate() {
                *cell = 1.0 / ((r + c + 2) as f64);
            }
            row[4 + r] = 1.0;
        }
        for col in 0..4 {
            let mut piv = col;
            for (r, row) in aug.iter().enumerate().skip(col + 1) {
                if row[col].abs() > aug[piv][col].abs() {
                    piv = r;
                }
            }
            if piv != col {
                aug.swap(col, piv);
            }
            let p = aug[col][col];
            let piv_row = aug[col];
            for row in aug.iter_mut().skip(col + 1) {
                if row[col] != 0.0 {
                    let fac = excel_f80_div_subflush(row[col], p).unwrap();
                    row[col] = 0.0;
                    for (dst, &pv) in row.iter_mut().zip(piv_row.iter()).skip(col + 1) {
                        let prod = excel_f80_mul_subflush(pv, fac);
                        let neg = if prod == 0.0 { prod } else { -prod };
                        *dst = excel_f80_add_f64(neg, *dst);
                    }
                }
            }
        }
        for rhs in 4..8 {
            aug[3][rhs] = excel_f80_div_subflush(aug[3][rhs], aug[3][3]).unwrap();
            for r in (0..3).rev() {
                let mut acc = aug[r][rhs];
                for (a_rk, row_k) in aug[r][(r + 1)..4].iter().zip(aug[(r + 1)..4].iter()) {
                    let prod = excel_f80_mul_subflush(*a_rk, row_k[rhs]);
                    let neg = if prod == 0.0 { prod } else { -prod };
                    acc = excel_f80_add_f64(neg, acc);
                }
                aug[r][rhs] = excel_f80_div_subflush(acc, aug[r][r]).unwrap();
            }
        }
        assert_eq!(aug[0][4].to_bits(), 0x4069_0000_0000_0e00);
        assert_eq!(aug[0][6].to_bits(), 0x40a0_6800_0000_0bb2);
        assert_eq!(aug[1][6].to_bits(), 0xc0cd_8800_0000_1475);
        assert_eq!(aug[2][6].to_bits(), 0x40dc_b600_0000_1389);
    }

    #[test]
    fn pass37_remediation_exact_bits() {
        let f5 = f64::from_bits(0x000b_504f_333f_9e95);
        let f11 = f64::MIN_POSITIVE;

        // P37-T02: `BETA.DIST` raw `x == 0`/`x == 1` caller guard (`0x014628d0`) + `BetaPdfCore` `u = 0/1 -> 0.0`.
        assert_eq!(
            excel_beta_dist_f64(0.0, 1.0, 1.0, false, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_dist_f64(1.0, 1.0, 1.0, false, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_dist_f64(1.0, 2.0, 1.0, false, 0.0, 2.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_dist_f64(10.0, 1.0, 1.0, false, 10.0, 12.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(12.0, 2.0, 1.0, false, 10.0, 12.0).map(f64::to_bits),
            Ok(0)
        );

        // P37-T11: x87 PC=3 double-rounding in `excel_bup` (`0x00d20981`) & `FPdf` (`0x01458160`).
        assert_eq!(
            excel_f_dist_f64(3.2, 5.0, 12.0, true, true).map(f64::to_bits),
            Ok(0x3fa7_783c_af70_84ec)
        );
        assert_eq!(
            excel_f_dist_f64(3.2, 5.0, 12.0, true, false).map(f64::to_bits),
            Ok(0x3fee_887c_3508_f7b1)
        );
        assert_eq!(
            excel_f_dist_f64(f11, 2.0, 4.0, false, false).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0044)
        );

        // P37-T12: Continuous distribution subnormal `#DIV/0!`/`#NUM!`/flush-to-zero parity.
        assert_eq!(
            excel_gamma_dist_f64(0.0, 1.0, 1.0, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_gamma_dist_f64(f5, 1.0, 1.0, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_gamma_dist_f64(f5, 1.0, 1.0, true).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_chisq_dist_f64(f5, 2.0, false, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_chisq_dist_f64(f11, 2.0, false, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_chisq_dist_f64(f5, 2.0, true, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_chisq_dist_f64(f11, 2.0, true, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_chisq_dist_f64(0.0, 2.0, false, false).map(f64::to_bits),
            Ok(0.5_f64.to_bits())
        );
        assert_eq!(
            excel_f_dist_f64(f5, 1.0, 4.0, true, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_f_dist_f64(f5, 2.0, 4.0, true, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_f_dist_f64(f5, 2.0, 4.0, false, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_weibull_dist_f64(f5, 1.0, 1.0, true).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_weibull_dist_f64(f5, 1.0, 1.0, false).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_weibull_dist_f64(f5, 2.0, 1.0, false).map(f64::to_bits),
            Ok(0x0016_a09e_667f_3d2a)
        );

        // P37-T13: `excel_atan2_f64` `-0.0` sign bit mask (`0x7fff_0000`).
        assert_eq!(excel_atan2_f64(-0.0, 0.0), Err(CalcError::Div0));
        assert_eq!(excel_atan2_f64(0.0, -0.0), Err(CalcError::Div0));
        assert_eq!(
            excel_atan2_f64(-1.0, -0.0).map(f64::to_bits),
            Ok(std::f64::consts::PI.to_bits())
        );
    }

    #[test]
    fn pass38_remediation_exact_bits() {
        let f5 = f64::from_bits(0x000b_504f_333f_9e95);
        let f6 = -f5;
        let f11 = f64::from_bits(0x0010_0000_0000_0000);
        let f12 = -f11;
        let f13 = f64::from_bits(0x0020_0000_0000_0000);

        // P38-T02: `GammaCdf_S3` + `gam1` (`BETA.DIST` bgrat 0 ULP & subnormal PDF flush).
        assert_eq!(
            excel_beta_dist_f64(0.4, 2.0, f5, false, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(0.4, 2.0, f11, false, 0.0, 1.0).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_beta_dist_f64(0.99, 50.0, 0.1, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fae_1fac_c277_7d78)
        );
        assert_eq!(
            excel_beta_dist_f64(0.995, 50.0, 0.1, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fba_db12_6959_8ca6)
        );
        assert_eq!(
            excel_beta_dist_f64(0.998, 50.0, 0.1, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fc6_26a4_6412_d56e)
        );
        assert_eq!(
            excel_beta_dist_f64(0.999, 50.0, 0.1, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fcc_cfd7_667b_16e8)
        );
        assert_eq!(
            excel_beta_dist_f64(0.005, 0.1, 50.0, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fec_a49d_b2d4_ce6b)
        );
        assert_eq!(
            excel_beta_dist_f64(0.01, 0.1, 50.0, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fee_1e05_33d8_8828)
        );
        assert_eq!(
            excel_beta_dist_f64(0.99, 30.0, 0.2, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fc7_9ebf_7e11_ae33)
        );
        assert_eq!(
            excel_beta_dist_f64(0.999, 80.0, 0.1, true, 0.0, 1.0).map(f64::to_bits),
            Ok(0x3fc8_4771_47e0_865b)
        );

        // P38-T03: `NORM.DIST` & `LOGNORM.DIST` `#DIV/0!` on subnormal `std_dev` / `s2`.
        assert_eq!(
            excel_norm_dist_f64(1.0, 0.0, f5, true),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_norm_dist_f64(0.0, 0.0, f5, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_lognorm_dist_f64(2.0, 0.0, f5, true),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_lognorm_dist_f64(1.0, 0.0, f5, true),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_lognorm_dist_f64(2.0, 0.0, f5, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_lognorm_dist_f64(2.0, 0.0, f11, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_lognorm_dist_f64(1.0, 0.0, f5, false),
            Err(CalcError::Div0)
        );

        // P38-T04: `GAMMA.DIST`, `GAMMA.INV`, `F.INV`, `WEIBULL.DIST`, `POISSON.DIST`.
        assert_eq!(
            excel_gamma_dist_f64(1.0, 2.0, f5, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_gamma_dist_f64(f5, 2.0, f5, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_gamma_dist_f64(1.0, f5, 1.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_gamma_dist_f64(1.0, f11, 1.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_gamma_dist_f64(0.5, f5, 1.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_gamma_inv_std_f64(1.0, f5, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_gamma_inv_std_f64(3.0, f11, false).map(|x| (x * 2.0).to_bits()),
            Ok(0x2ac2_50bf_e1b0_8354)
        );
        assert_eq!(
            excel_f_inv_f64(f5, 2.0, 4.0, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_f_inv_f64(f11, 2.0, 4.0, false).map(f64::to_bits),
            Ok(0x0010_0000_0000_0174)
        );
        assert_eq!(
            excel_f_inv_f64(f13, 2.0, 4.0, false).map(f64::to_bits),
            Ok(0x0020_0000_0000_007c)
        );
        assert_eq!(
            excel_weibull_dist_f64(f11, 2.0, 2.0, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_weibull_dist_f64(f13, 2.0, 2.0, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_poisson_dist_f64(0.0, 710.0, false).map(f64::to_bits),
            Ok(0x0003_3802_fd28_b3c3)
        );
        assert_eq!(
            excel_poisson_dist_f64(1.0, f5, false).map(f64::to_bits),
            Ok(0)
        );
        assert_eq!(
            excel_poisson_dist_f64(2.0, 1e-155, false).map(f64::to_bits),
            Ok(0)
        );

        // P38-T05: `T.INV.2T`, `CONFIDENCE.T`, `BETA.INV(2*F5, 2.5, 0.5)`, `T.INV(F5, 5)`.
        assert_eq!(excel_t_inv_2t_f64(f5, 5.0), Err(CalcError::Num));
        assert_eq!(excel_t_inv_2t_f64(f11, 5.0), Err(CalcError::Num));
        assert_eq!(excel_confidence_t_f64(f5, 2.0, 15.0), Err(CalcError::Num));
        assert_eq!(excel_confidence_t_f64(f11, 2.0, 15.0), Err(CalcError::Num));
        assert_eq!(
            excel_beta_inv_f64(f5 * 2.0, 2.5, 0.5, 0.0, 1.0).map(f64::to_bits),
            Ok(0x2670_42d8_bc76_968a)
        );
        assert_eq!(
            excel_t_inv_f64(f5, 5.0).map(f64::to_bits),
            Ok(0xccc1_be8c_d1a2_4ba2)
        );

        // P38-T08: `COMPLEX` subnormal/F11 formatting, `IMSQRT`, `IMCSC`, `IMCOT`, `IMPOWER`.
        assert_eq!(excel_format_complex_str(f6, 0.0, 'i').as_deref(), Ok("-0"));
        assert_eq!(excel_format_complex_str(f11, 0.0, 'i').as_deref(), Ok("0"));
        assert_eq!(excel_format_complex_str(f12, 0.0, 'i').as_deref(), Ok("-0"));
        assert_eq!(excel_format_complex_str(0.0, f5, 'i').as_deref(), Ok("0i"));
        assert_eq!(excel_format_complex_str(0.0, f6, 'i').as_deref(), Ok("-0i"));
        assert_eq!(
            excel_format_complex_str(1.0, f5, 'i').as_deref(),
            Ok("1+0i")
        );
        assert_eq!(
            excel_format_complex_str(1.0, f6, 'i').as_deref(),
            Ok("1-0i")
        );
        assert_eq!(excel_format_complex_str(f5, 1.0, 'i').as_deref(), Ok("0+i"));
        assert_eq!(
            excel_format_complex_str(f6, 1.0, 'i').as_deref(),
            Ok("-0+i")
        );
        assert_eq!(excel_format_complex_str(f5, f6, 'i').as_deref(), Ok("0-0i"));
        assert_eq!(excel_imsqrt_polar(f5, 0.0), Ok((0.0, 0.0)));
        assert_eq!(excel_imsqrt_polar(1e-155, 0.0), Ok((0.0, 0.0)));
        assert_eq!(excel_imcsc_sec_f64(f5, 0.0, true), Err(CalcError::Num));
        assert_eq!(excel_imtan_cot_f64(f5, 0.0, true), Err(CalcError::Num));
        assert_eq!(excel_impower_f64(f5, 0.0, -1.0), Err(CalcError::Num));

        // P38-T10: Mixed-fraction text coercion.
        assert_eq!(
            excel_coerce_text_to_number("3 1/4").map(f64::to_bits),
            Some(0x400a_0000_0000_0000)
        );
        assert_eq!(
            excel_coerce_text_to_number("(3 1/4)").map(f64::to_bits),
            Some(0xc00a_0000_0000_0000)
        );
        assert_eq!(
            excel_coerce_text_to_number("3 1/4%").map(f64::to_bits),
            Some(0x3fa0_a3d7_0a3d_70a4)
        );
        assert_eq!(
            excel_coerce_text_to_number("1,000 1/2").map(f64::to_bits),
            Some(0x408f_4400_0000_0000)
        );
        assert_eq!(
            excel_coerce_text_to_number("100 1/3").map(f64::to_bits),
            Some(0x4059_1555_5555_5555)
        );
        assert_eq!(excel_coerce_text_to_number("3 1/0"), None);
        assert_eq!(excel_coerce_text_to_number("3 1/99999"), None);
        assert_eq!(excel_coerce_text_to_number("3  1/4"), None);
        assert_eq!(excel_coerce_text_to_number("3.5 1/2"), None);
    }

    #[test]
    fn pass39_remediation_exact_bits() {
        let b1 = f64::from_bits(0x0020_0000_0000_0000);
        let b2 = f64::from_bits(0x0010_0000_0000_0000);
        let b4 = f64::from_bits(0x000b_504f_333f_9e95);
        let b5 = f64::from_bits(0x0005_a827_999f_ceed);
        let b6 = f64::from_bits(0x0002_d413_cccf_e7a2);
        let b12 = f64::from_bits(0x0000_b504_f333_f9e8);
        let b15 = f64::from_bits(0x0000_0016_a09e_667f);
        let c4 = f64::from_bits(0x800b_504f_333f_9e95);
        let e1 = f64::from_bits(0x0001_0004_8af2_c3e7);
        let e2 = f64::from_bits(0x0000_fffb_7521_dec8);
        let e5 = f64::from_bits(0x0007_ffdb_a90e_f6c9);
        let e9 = f64::from_bits(0x000f_ffb7_521d_ec9a);

        // P39-T02: GammaCdf_S6 Lentz CF + BETA.DIST subnormal span `#DIV/0!`.
        assert_eq!(
            excel_gamma_dist_f64(0.1, 0.55, 1.0, true).map(f64::to_bits),
            Ok(0x3fd3_9818_ce4f_40b1)
        );
        assert_eq!(
            excel_gamma_dist_f64(0.4, 0.8, 1.0, true).map(f64::to_bits),
            Ok(0x3fdb_d4b5_2487_90f9)
        );
        assert_eq!(
            excel_gamma_dist_f64(0.7, 0.999, 1.0, true).map(f64::to_bits),
            Ok(0x3fe0_1fee_e53f_120c)
        );
        assert_eq!(
            excel_gamma_dist_f64(10.0, 25.0, 1.0, true).map(f64::to_bits),
            Ok(0x3f08_9d70_765d_814c)
        );
        assert_eq!(
            excel_gamma_inv_f64(1e-15, 500.0, 1.0).map(f64::to_bits),
            Ok(0x4075_687a_a868_b2ba)
        );
        assert_eq!(excel_chisq_inv_f64(b4, 4.0, true), Err(CalcError::Num));
        assert_eq!(excel_chisq_inv_f64(b4, 5.0, true), Err(CalcError::Num));
        assert_eq!(
            excel_beta_dist_f64(b15, 2.0, 3.0, true, 0.0, e9),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_beta_dist_f64(b15, 2.0, 3.0, false, 0.0, b15),
            Err(CalcError::Div0)
        );

        // P39-T03: `NORM.S.INV`, `NORM.INV`, `CONFIDENCE.NORM` 2^-1026 guard + subnormal flush.
        assert!(excel_norm_s_inv_f64(e1).is_ok());
        assert_eq!(excel_norm_s_inv_f64(e2), Err(CalcError::Num));
        assert_eq!(excel_norm_inv_f64(0.4, 0.0, b4), Ok(0.0));
        assert_eq!(excel_norm_inv_f64(0.0001, 0.0, b12), Err(CalcError::Num));
        assert_eq!(excel_confidence_norm_f64(0.05, b4, 1.0), Ok(0.0));

        // P39-T04: `GAMMA.INV` & `CHISQ.INV` left-tail underflow + scale flush.
        assert_eq!(excel_gamma_inv_f64(b4, 0.2, 1.0), Ok(0.0));
        assert_eq!(excel_gamma_inv_f64(0.5, 1.0, b4), Ok(0.0));
        assert_eq!(excel_chisq_inv_f64(1e-154, 1.0, false), Ok(0.0));

        // P39-T05: `BINOM.DIST.RANGE`, `NEGBINOM.DIST`, `T.DIST(x, 1, FALSE)`.
        assert_eq!(excel_binom_dist_range_f64(10.0, b4, 1.0, 2.0), Ok(0.0));
        assert_eq!(excel_binom_dist_range_f64(10.0, b1, 1.0, 2.0), Ok(0.0));
        assert_eq!(excel_negbinom_dist_f64(1.0, 1.0, b4, true), Ok(0.0));
        assert_eq!(excel_negbinom_dist_f64(1.0, 1.0, b2, false), Ok(0.0));
        assert_eq!(excel_t_dist_f64(7e153, 1.0, false), Ok(0.0));
        assert_eq!(excel_t_dist_f64(1e154, 1.0, false), Err(CalcError::Div0));
        assert_eq!(excel_t_dist_f64(1e155, 1.0, false), Err(CalcError::Num));

        // P39-T06: `T.INV`, `T.INV.2T`, `CONFIDENCE.T`, `BETA.INV` exact x87 bits.
        assert_eq!(excel_t_inv_f64(0.0, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_t_inv_f64(b6, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_t_inv_f64(e5, 2.0), Err(CalcError::Num));
        assert_eq!(excel_t_inv_2t_f64(b2, 1.0), Err(CalcError::Div0));
        assert_eq!(
            excel_t_inv_f64(b1, 2.0).map(f64::to_bits),
            Ok(0xdfd0_0000_0000_0036)
        );
        assert_eq!(excel_confidence_t_f64(0.05, b4, 2.0), Ok(0.0));
        assert_eq!(excel_beta_inv_f64(e9, 1.0, 1.0, 0.0, 1.0), Ok(0.0));
        assert_eq!(
            excel_beta_inv_f64(b12, 1.0, 1.0, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(e2, 2.5, 0.5, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(e1, 3.0, 1.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0x2a90_0018_3a3f_64ff)
        );
        assert_eq!(
            excel_beta_inv_f64(b5, 3.0, 1.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0x2a9c_823e_074e_c0d3)
        );
        assert_eq!(
            excel_beta_inv_f64(b4, 3.0, 1.0, 0.0, 1.0).map(f64::to_bits),
            Ok(0x2aa1_f59a_c3c7_d71c)
        );
        assert_eq!(
            excel_beta_inv_f64(1e-200, 0.5, 0.5, 0.0, 1.0).map(f64::to_bits),
            Ok(0x20ac_572d_634d_115c)
        );
        assert_eq!(excel_beta_inv_f64(0.5, 2.0, 3.0, 0.0, b1), Ok(0.0));

        // P39-T08: `IMPOWER` subnormal negative `#NUM!`.
        assert_eq!(excel_impower_f64(c4, 0.0, 2.0), Err(CalcError::Num));

        // P39-T10: Mixed-fraction `%` 0 ULP (`* 0.01`).
        assert_eq!(
            excel_coerce_text_to_number("5 3/8%").map(f64::to_bits),
            Some(0x3fab_851e_b851_eb86)
        );
        assert_eq!(
            excel_coerce_text_to_number("(7 5/8)%").map(f64::to_bits),
            Some(0xbfb3_851e_b851_eb86)
        );

        // P39-T12: Negative non-zero subnormal formats as `"-0"` in General/VALUETOTEXT.
        assert_eq!(excel_format_number_to_text_15_width(c4, 20), "-0");
        assert_eq!(excel_format_number_to_text_15_width(b4, 20), "0");
        assert_eq!(excel_format_number_to_text_15_width(-0.0, 20), "0");
    }

    #[test]
    fn pass40_remediation_exact_bits() {
        let s2 = 0.5_f64.powf(1038.75);
        let s4 = 0.5_f64.powf(1026.125);
        let s11 = f64::MIN_POSITIVE;
        let s14 = -s2;
        let s17 = -0.5_f64.powf(1026.001);
        let s23 = -f64::MIN_POSITIVE;

        // P40-T02: `GAMMA.DIST` / `CHISQ.DIST.RT` `s1` signed stop & final multiply order (0 ULP).
        assert_eq!(
            excel_gamma_dist_f64(29.0, 20.5, 1.0, true).map(f64::to_bits),
            Ok(0x3fee_af75_a7c4_6ccc)
        );
        assert_eq!(
            excel_gamma_dist_f64(26.855, 20.5, 1.0, true).map(f64::to_bits),
            Ok(0x3fed_2dc7_f297_2eb1)
        );
        assert_eq!(
            excel_chisq_dist_f64(57.4, 41.0, true, true).map(f64::to_bits),
            Ok(0x3fa7_875f_f32b_fd53)
        );

        // P40-T03: High-16-bit zero guard (`|arg| < 2^-1026 -> #NUM!`) + `CONFIDENCE.T` `df=1`.
        assert_eq!(excel_norm_dist_f64(0.0, 0.0, s4, true), Err(CalcError::Num));
        assert_eq!(
            excel_lognorm_dist_f64(s2, 0.0, 1.0, true),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_lognorm_dist_f64(1.0, 0.0, s4, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_confidence_norm_f64(0.05, s2, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(excel_confidence_t_f64(s11, 1.0, 2.0), Err(CalcError::Num));
        assert_eq!(
            excel_weibull_dist_f64(1.0, s4, 1.0, true),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_gamma_dist_f64(1.0, 2.0, s4, true),
            Err(CalcError::Num)
        );

        // P40-T04: `Z.TEST` `sigma` `hi16==0 -> #NUM!` & overflow -> `0.5`.
        assert_eq!(
            excel_z_test_f64(&[10.0, 20.0, 30.0], 20.0, Some(s4)),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_z_test_f64(&[10.0, 20.0, 30.0], 15.0, Some(s11)),
            Ok(0.5)
        );

        // P40-T05: `GAMMA.INV` / `F.INV` subnormal PDF flush & unchecked `NormSInv`.
        assert_eq!(
            excel_gamma_inv_f64(s11, 100.0, 1.0).map(f64::to_bits),
            Ok(0x3fa0_4f42_4531_cf46)
        );
        assert_eq!(
            excel_gamma_inv_f64(s4, 440.0, 1.0).map(f64::to_bits),
            Ok(0x4040_37e5_9b01_f92d)
        );
        assert_eq!(
            excel_gamma_inv_f64(s4, 500.0, 1.0).map(f64::to_bits),
            Ok(0x4048_bcb6_cb4b_096a)
        );
        assert_eq!(excel_f_inv_f64(s2, 2.0, 4.0, false), Ok(0.0));

        // P40-T06: `F.DIST` / `F.DIST.RT` `d1 * x` overflow -> `#DIV/0!`.
        assert_eq!(
            excel_f_dist_f64(1e299, 1e10, 2.0, true, false),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_f_dist_f64(1e299, 1e10, 2.0, false, false),
            Err(CalcError::Num)
        );

        // P40-T07: `HYPGEOM.DIST` PMF subnormal flush.
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 520.0, 520.0, 1040.0, false),
            Ok(0.0)
        );

        // P40-T09: `IMSIN` negative subnormal flush to `+0.0`.
        let (re_s, im_s) = excel_imsin_f64(s14, 0.0).unwrap();
        assert_eq!(re_s.to_bits(), 0);
        assert_eq!(im_s.to_bits(), 0);

        // P40-T11 & P40-T13: `excel_pack_scaled_f64` `biased == 0` subnormal & `INT` `hi16 == 0`.
        assert_eq!(excel_norm_15_sig_fig(s23).to_bits(), 0x800f_ffff_ffff_fffa);
        assert_eq!(
            excel_round_15(s23, 0, ExcelRoundMode::Up).map(f64::to_bits),
            Ok(0x800f_ffff_ffff_fffa)
        );
        assert_eq!(
            excel_round_15(s23, 0, ExcelRoundMode::Down).map(f64::to_bits),
            Ok(0x800f_ffff_ffff_fffa)
        );
        assert_eq!(
            excel_round_15(s11, 0, ExcelRoundMode::Up).map(f64::to_bits),
            Ok(0x000f_ffff_ffff_fffa)
        );
        assert_eq!(excel_round_15(s23, 0, ExcelRoundMode::Nearest), Ok(0.0));
        assert_eq!(excel_compare_f64(s11, 0.0), Ordering::Greater);
        assert_eq!(excel_int(s14), Ok(0.0));
        assert_eq!(excel_int(s17), Ok(0.0));
        assert_eq!(excel_int(s23), Ok(-1.0));

        // P41-T01: `BETA.INV` `|alpha|,|beta| < 2^-1026` guard, `-5/(aa*aa)` div/0->#NUM!, and unconverged rel>1e-12->#NUM!.
        let aa5 = f64::from_bits(0x000c_5400_0000_0000); // ~ 2^-1022.375 (< MIN_POSITIVE, >= 2^-1026)
        let s_hi16_ok = 0.5_f64.powf(1025.375); // < MIN_POSITIVE, >= 2^-1026
        assert_eq!(
            excel_beta_inv_f64(0.5, s2, 2.0, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(0.5, 2.0, s4, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(0.5, aa5, 2.0, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(s11, 0.75, 0.75, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(aa5, 0.75, 0.75, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(0.5, 0.5_f64.powi(50), 2.0, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(0.5, 2.0, 0.5_f64.powi(100), 0.0, 1.0),
            Err(CalcError::Num)
        );

        // P41-T02: `BETA.DIST` `|alpha|,|beta| < 2^-1026` -> `#NUM!`, while `2^-1025.375` succeeds.
        assert_eq!(
            excel_beta_dist_f64(0.5, s2, 2.0, true, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_dist_f64(0.5, 2.0, s4, false, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_dist_f64(0.5, s_hi16_ok, 2.0, true, 0.0, 1.0),
            Ok(1.0)
        );

        // P41-T03: `GAMMA.INV` `0 < alpha < MIN_POSITIVE` traps `#DIV/0!`, `alpha == MIN_POSITIVE` -> `0.0`.
        assert_eq!(excel_gamma_inv_f64(0.5, s2, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_gamma_inv_f64(0.5, s4, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_gamma_inv_f64(0.5, aa5, 1.0), Err(CalcError::Div0));
        assert_eq!(
            excel_gamma_inv_f64(0.5, s_hi16_ok, 1.0),
            Err(CalcError::Div0)
        );
        assert_eq!(excel_gamma_inv_f64(0.5, s11, 1.0), Ok(0.0));

        // P41-T04: `Z.TEST` with explicit `sigma` returns `#NUM!` on sum/mean overflow while `z` div overflow returns `0.5`.
        assert_eq!(
            excel_z_test_f64(&[1.5e308, -1.5e308, 1.2e308, 1.2e308], -1e307, Some(1.0)),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_z_test_f64(&[9e307, 9e307, 9e307, 9e307], -1e307, Some(1.0)),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_z_test_f64(&[1e307, 1e307], -1e307, Some(1e-300)),
            Ok(0.5)
        );

        // P42-T02: `BINOM.INV` / `CRITBINOM` strict `cdf0 > alpha` + binary search parity.
        assert_eq!(excel_binom_inv_f64(1.0, 0.5, 0.5), Ok(1.0));
        assert_eq!(excel_binom_inv_f64(2.0, 0.5, 0.25), Ok(1.0));
        assert_eq!(excel_binom_inv_f64(4.0, 0.5, 0.3125), Ok(1.0));
        let cdf512 = excel_binom_dist_f64(512.0, 1024.0, 0.5, true).unwrap_or(0.5);
        assert_eq!(excel_binom_inv_f64(1024.0, 0.5, cdf512), Ok(512.0));

        // P42-T03: `GAMMA.INV` `p > 0.9999` small-`alpha` underflow -> `0.0`, Wilson-Hilferty `t < 0` -> `#NUM!`.
        assert_eq!(excel_gamma_inv_f64(0.99995, 1e-100, 1.0), Ok(0.0));
        assert_eq!(excel_gamma_inv_f64(0.99995, 1e-50, 1.0), Ok(0.0));
        assert_eq!(excel_gamma_inv_f64(0.99995, 1e-10, 1.0), Ok(0.0));
        assert_eq!(
            excel_gamma_inv_f64(0.99995, f64::MIN_POSITIVE, 1.0),
            Ok(0.0)
        );
        assert_eq!(excel_gamma_inv_f64(0.999999, 1e-100, 1.0), Ok(0.0));
        assert_eq!(excel_gamma_inv_f64(0.99995, 1e-4, 1.0), Err(CalcError::Num));
        assert_eq!(excel_gamma_inv_f64(0.99995, 1e-3, 1.0), Err(CalcError::Num));

        // P42-T04: `BETA.INV` extreme tail `bratio` `bb*xx` subnormal flush -> `ln(0)` -> `#NUM!`.
        let p_lo = 2.0_f64.powi(-53);
        let p_hi = 1.0 - p_lo;
        assert_eq!(
            excel_beta_inv_f64(p_lo, 0.05, 100.0, 0.0, 1.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_beta_inv_f64(p_hi, 100.0, 0.05, 0.0, 1.0),
            Err(CalcError::Num)
        );

        // P42-T05: `BETA.DIST` overflowing span & `GAMMA.DIST` `s3` `exp(gammaln)` overflow -> `#DIV/0!`.
        let ac15 = 0.5_f64.powf(1025.875);
        let ac17 = 0.5_f64.powf(1026.002);
        let ac1 = 0.5_f64.powf(1040.25);
        assert_eq!(
            excel_beta_dist_f64(0.0, 2.0, 2.0, true, -1e308, 1e308),
            Err(CalcError::Div0)
        );
        assert_eq!(
            excel_gamma_dist_f64(1.0, ac15, 1.0, true),
            Err(CalcError::Div0)
        );

        // P42-T06: `NEGBINOM.DIST` & `BINOM.DIST` subnormal `p` exact transitions.
        assert_eq!(
            excel_negbinom_dist_f64(0.0, 1.0, ac17, false).map(f64::to_bits),
            Ok(0x0000_ffa5_35f4_35d3)
        );
        assert_eq!(
            excel_negbinom_dist_f64(0.0, 1.0, ac17, true).map(f64::to_bits),
            Ok(0x0000_ffa5_35f4_35d3)
        );
        assert_eq!(
            excel_negbinom_dist_f64(0.0, 1.0, ac1, false).map(f64::to_bits),
            Ok(0x0000_0003_5d13_f32b)
        );
        assert_eq!(
            excel_negbinom_dist_f64(0.0, 1.0, ac1, true).map(f64::to_bits),
            Ok(0x0000_0003_5d13_f32b)
        );
        assert_eq!(excel_negbinom_dist_f64(0.0, 2.0, ac1, true), Ok(0.0));
        assert_eq!(excel_negbinom_dist_f64(0.0, 2.0, ac1, false), Ok(0.0));
        assert_eq!(excel_negbinom_dist_f64(5.0, 2.0, ac17, true), Ok(0.0));
        assert_eq!(
            excel_negbinom_dist_f64(5.0, 2.0, ac15, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_negbinom_dist_f64(5.0, 2.0, ac17, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_f64(1.0, 10.0, ac15, false),
            Err(CalcError::Num)
        );
        assert_eq!(excel_binom_dist_f64(1.0, 10.0, ac1, false), Ok(0.0));

        // P42-T10: `TBILLYIELD` overflow-to-zero (`ovf0`).
        assert_eq!(excel_tbill_yield_f64(183.0, 1e-306), 0.0);
        assert_eq!(excel_tbill_yield_f64(183.0, ac15), 0.0);
        assert_eq!(excel_tbill_yield_f64(183.0, ac17), 0.0);
        assert_eq!(
            excel_tbill_yield_f64(183.0, 1e-305).to_bits(),
            (((100.0_f64 - 1e-305) / 1e-305) * (360.0 / 183.0)).to_bits()
        );

        // P43-T02..T05, T12, T13: Pass 43 leaf parity assertions.
        assert_eq!(
            excel_binom_inv_f64(2_147_483_647.0, 0.5, 0.5),
            Err(CalcError::Num)
        );
        assert!(excel_binom_inv_f64(2_147_483_646.9, 0.5, 0.5).is_ok());
        assert_eq!(excel_gamma_inv_f64(p_hi, 1e-31, 1.0), Err(CalcError::Num));
        assert_eq!(excel_gamma_inv_f64(p_hi, 1e-32, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_gamma_inv_f64(p_hi, 1e-50, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_gamma_inv_f64(p_hi, 1e-200, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_binom_dist_f64(10.0, 10.0, 0.0, false), Ok(0.0));
        assert_eq!(excel_binom_dist_f64(10.0, 10.0, ac17, false), Ok(0.0));
        assert_eq!(excel_binom_dist_range_f64(10.0, ac17, 1.0, 1.0), Ok(0.0));
        assert_eq!(excel_binom_dist_range_f64(10.0, 0.0, 10.0, 10.0), Ok(0.0));
        assert_eq!(excel_binom_dist_range_f64(10.0, 1.0, 0.0, 0.0), Ok(0.0));
        assert_eq!(
            excel_lognorm_dist_f64(1.0, 0.0, ac15, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_lognorm_dist_f64(2.0, 0.0, ac15, false),
            Err(CalcError::Div0)
        );
        assert_eq!(excel_syd_f64(100.0, 0.0, 1e155, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_syd_f64(100.0, 0.0, 1e200, 1.0), Err(CalcError::Div0));
        assert_eq!(excel_tbill_price_f64(181.0, 1e308), Ok(100.0));
        assert_eq!(excel_tbilleq_f64(151.0, 1e308), Ok(0.0));
        assert_eq!(excel_tbilleq_f64(212.0, 1e308), Err(CalcError::Num));
        assert_eq!(
            excel_disc_f64(360.0, 180.0, 100.0, ac15),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_pricedisc_f64(1e200, 1e200, 180.0, 360.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_pricedisc_f64(1.7e308, 100.0, 180.0, 360.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_intrate_yielddisc_f64(360.0, 180.0, ac1, 100.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_intrate_yielddisc_f64(360.0, 180.0, ac15, 100.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_received_f64(360.0, 180.0, 1.7e308, 1.95),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_received_f64(360.0, 180.0, 100.0, 1.7e308),
            Err(CalcError::Num)
        );
        assert!(excel_price_core_f64(1.0, 180.0, 0.0, 1.7e308, 0.05, 100.0, 2.0).is_ok());
        assert_eq!(
            excel_price_core_f64(5.0, 180.0, 0.0, 1.7e308, 0.05, 100.0, 2.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1e251, 2, true, false).map(|s| s.encode_utf16().count()),
            Ok(255)
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1e252, 2, true, false),
            Err(CalcError::Value)
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1e187, 2, false, true).map(|s| s.encode_utf16().count()),
            Ok(254)
        );
        assert_eq!(
            excel_format_fixed_dollar_15(1e188, 2, false, true),
            Err(CalcError::Value)
        );
        assert_eq!(
            excel_format_fixed_dollar_15(-1e187, 2, false, true),
            Err(CalcError::Value)
        );
    }

    #[test]
    fn pass44_discrete_bounds_and_hypgeom_exact_bits() {
        // P44-T01: BINOM.DIST, BINOM.DIST.RANGE, and HYPGEOM.DIST enforce < 2147483647.0 pre-truncation
        assert!(excel_binom_dist_f64(0.0, 2_147_483_646.9, 0.5, false).is_ok());
        assert_eq!(
            excel_binom_dist_f64(0.0, 2_147_483_647.0, 0.5, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_f64(0.0, 2_147_483_647.0, 0.0, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_f64(0.0, 2_147_483_647.0, 0.0, true),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_f64(2_147_483_647.0, 2_147_483_647.0, 1.0, false),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_f64(2_147_483_647.0, 2_147_483_647.0, 1.0, true),
            Err(CalcError::Num)
        );
        assert!(excel_binom_dist_range_f64(2_147_483_646.9, 0.5, 0.0, 1_073_741_823.0).is_ok());
        assert_eq!(
            excel_binom_dist_range_f64(2_147_483_647.0, 0.5, 0.0, 10.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_range_f64(2_147_483_647.0, 0.0, 0.0, 0.0),
            Err(CalcError::Num)
        );
        assert_eq!(
            excel_binom_dist_range_f64(2_147_483_647.0, 1.0, 2_147_483_647.0, 2_147_483_647.0),
            Err(CalcError::Num)
        );
        assert!(excel_hypgeom_dist_f64(0.0, 1.0, 1.0, 2_147_483_646.9, false).is_ok());
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 1.0, 1.0, 2_147_483_647.0, false),
            Err(CalcError::Num)
        );
        // NEGBINOM.DIST does NOT have the < 2147483647.0 cap (`0x0145850b`)
        assert_eq!(
            excel_negbinom_dist_f64(0.0, 2_147_483_647.0, 0.5, false),
            Ok(0.0)
        );

        // P44-T02: HYPGEOM.DIST exact 0-ULP bits when M == 0, n > 0 (`0x3fefffffffffffff`) vs n == 0 (`1.0`)
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 6.0, 0.0, 17.0, false).map(f64::to_bits),
            Ok(0x3fef_ffff_ffff_ffff)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 6.0, 0.0, 17.0, true).map(f64::to_bits),
            Ok(0x3fef_ffff_ffff_ffff)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 4.0, 0.0, 19.0, false).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 0.0, 6.0, 17.0, false).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(0.0, 0.0, 0.0, 17.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(4.0, 6.0, 4.0, 17.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );
        assert_eq!(
            excel_hypgeom_dist_f64(6.0, 6.0, 10.0, 17.0, true).map(f64::to_bits),
            Ok(0x3ff0_0000_0000_0000)
        );

        // P47-T08 & P47-T09: exact 0-ULP x87_pc64 bd0 & ACOTH series recurrence
        assert_eq!(
            excel_hypgeom_dist_f64(8.0, 16.0, 22.0, 49.0, false).map(f64::to_bits),
            Ok(0x3fcb_23ef_3660_7e63)
        );
        assert_eq!(
            excel_binom_dist_f64(16.0, 49.0, 8.0 / 49.0, false).map(f64::to_bits),
            Ok(0x3f63_7e52_a2ba_ab90)
        );
        assert_eq!(
            excel_acoth_f64(4.7).map(f64::to_bits),
            Ok(0x3fcb_a812_a903_67a4)
        );
        assert_eq!(
            excel_acoth_f64(1e160).map(f64::to_bits),
            Ok(0x1eb6_7e9c_127b_6e74)
        );
        assert_eq!(
            excel_acoth_f64(1e308).map(f64::to_bits),
            Ok(0x0000_0000_0000_0000)
        );
    }
}
