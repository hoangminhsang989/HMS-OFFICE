use std::time::{SystemTime, UNIX_EPOCH};

use crate::grid::{CellValue, ExcelError};

use super::parser::{
    CalendarPrefix, Condition, ConditionOp, FormatSection, FormatToken, ParsedFormat, SectionKind,
    SystemDateTimeKind,
};
use super::{FormatError, FormattedDisplay};

pub const MAX_SERIAL_DATE: i64 = 2_958_465; // 9999-12-31 in 1900 epoch
pub const DATE_1904_OFFSET: i64 = 1_462; // 1904-01-01 in 1900 epoch
pub const UNIX_EPOCH_EXCEL_SERIAL: i64 = 25_569; // 1970-01-01 in 1900 epoch

const MONTH_ABBR: [&str; 12] = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];
const MONTH_FULL: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];
const WEEKDAY_ABBR: [&str; 7] = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const WEEKDAY_FULL: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];

// P37-T07: Arabic Kuwaiti Hijri (`B2` / `CAL_HIJRI = 6`, locale `0x0401`) month & weekday tables
// matching `EXCEL.EXE` `0x007a9b60..0x007aaa03` (`ev_474080b496c88a8a1d53dea6eb4d22a511958d7a7181f8d4c0b54e1208ff20e9`,
// `ev_e8ce9f2bd6948b94aa84d093b025833739753ecaedb4dd7a9687307d03d0d428`) and `.rdata` `0x0303c3a4`
// (`ev_d890e8516bf6624eba2ed1fec475e918234bc1a0e6256e560c97a4bbf9c0a960`) via Windows `GetCalendarInfoW(0x0401, 6, ...)`.
const HIJRI_MONTHS_AR: [&str; 12] = [
    "\u{0645}\u{062D}\u{0631}\u{0645}",
    "\u{0635}\u{0641}\u{0631}",
    "\u{0631}\u{0628}\u{064A}\u{0639}\u{00A0}\u{0627}\u{0644}\u{0623}\u{0648}\u{0644}",
    "\u{0631}\u{0628}\u{064A}\u{0639}\u{00A0}\u{0627}\u{0644}\u{062B}\u{0627}\u{0646}\u{064A}",
    "\u{062C}\u{0645}\u{0627}\u{062F}\u{0649}\u{00A0}\u{0627}\u{0644}\u{0623}\u{0648}\u{0644}\u{0649}",
    "\u{062C}\u{0645}\u{0627}\u{062F}\u{0649}\u{00A0}\u{0627}\u{0644}\u{062B}\u{0627}\u{0646}\u{064A}\u{0629}",
    "\u{0631}\u{062C}\u{0628}",
    "\u{0634}\u{0639}\u{0628}\u{0627}\u{0646}",
    "\u{0631}\u{0645}\u{0636}\u{0627}\u{0646}",
    "\u{0634}\u{0648}\u{0627}\u{0644}",
    "\u{0630}\u{0648}\u{00A0}\u{0627}\u{0644}\u{0642}\u{0639}\u{062F}\u{0629}",
    "\u{0630}\u{0648}\u{00A0}\u{0627}\u{0644}\u{062D}\u{062C}\u{0629}",
];
const HIJRI_WEEKDAYS_AR: [&str; 7] = [
    "\u{0627}\u{0644}\u{0623}\u{062D}\u{062F}",
    "\u{0627}\u{0644}\u{0625}\u{062B}\u{0646}\u{064A}\u{0646}",
    "\u{0627}\u{0644}\u{062B}\u{0644}\u{0627}\u{062B}\u{0627}\u{0621}",
    "\u{0627}\u{0644}\u{0623}\u{0631}\u{0628}\u{0639}\u{0627}\u{0621}",
    "\u{0627}\u{0644}\u{062E}\u{0645}\u{064A}\u{0633}",
    "\u{0627}\u{0644}\u{062C}\u{0645}\u{0639}\u{0629}",
    "\u{0627}\u{0644}\u{0633}\u{0628}\u{062A}",
];

// P53-T07 (`EXCEL.EXE 20468` `0x007a53bc -> 0x00b9c5cf -> 0x00c5c8d4 / 0x00d5e8c2 -> 0x00bf2b28`,
// `ev_f4770d8fbd9f1d6ab44a3e58b3c77c3561014a7864cb85e71ff892b4c644b6be`,
// `ev_9a38cfd1405d3d5b87f12878338dfdb387522a62a4282674e40c82362ff5407d`,
// `ev_3ca9664be822a77225df6f215965b2ff175b6bcb02bad603985bd3e9906f164f`,
// `ev_8b1812da18cee89084ac7a17b3e46a6c771e254b9df76c486aedea27adb268ee`):
// Excel 16 Hijri (`B2[$-LCID]`) transliterated English/default & French month/weekday tables.
const HIJRI_MONTHS_EN: [&str; 12] = [
    "Muharram",
    "Safar",
    "Rabi' Awwal",
    "Rabi' Thani",
    "Jamada El Oula",
    "Jamada El Thaniah",
    "Rajab",
    "Sha'ban",
    "Ramadan",
    "Shawwal",
    "Thoul Ki'dah",
    "Thoul Hijjah",
];
const HIJRI_MONTHS_FR: [&str; 12] = [
    "Mouharam",
    "Safar",
    "Rabi' Aoual",
    "Rabi' Thani",
    "Jamada El Oula",
    "Jamada El Thaniah",
    "Rajab",
    "Chaaban",
    "Ramadan",
    "Chaoual",
    "Zoul Ki'dah",
    "Zoul Hijjah",
];
const HIJRI_WEEKDAYS_EN: [&str; 7] = [
    "AlAhad",
    "AlEthnien",
    "AthThulatha",
    "AlArbia'a",
    "AlKhamis",
    "AlJumaa",
    "AsSabt",
];

// P64-T01: ECMA-376 `cal_hi == 0x0A` (`CAL_GREGORIAN_ARABIC` Levantine) and `0x0B`/`0x0C`
// (`CAL_GREGORIAN_XLIT_ENGLISH` / `CAL_GREGORIAN_XLIT_FRENCH`) Gregorian Arabic month tables.
const GREGORIAN_MONTHS_LEVANT_AR: [&str; 12] = [
    "\u{0643}\u{0627}\u{0646}\u{0648}\u{0646}\u{00A0}\u{0627}\u{0644}\u{062B}\u{0627}\u{0646}\u{064A}",
    "\u{0634}\u{0628}\u{0627}\u{0637}",
    "\u{0622}\u{0630}\u{0627}\u{0631}",
    "\u{0646}\u{064A}\u{0633}\u{0627}\u{0646}",
    "\u{0623}\u{064A}\u{0627}\u{0631}",
    "\u{062D}\u{0632}\u{064A}\u{0631}\u{0627}\u{0646}",
    "\u{062A}\u{0645}\u{0648}\u{0632}",
    "\u{0622}\u{0628}",
    "\u{0623}\u{064A}\u{0644}\u{0648}\u{0644}",
    "\u{062A}\u{0634}\u{0631}\u{064A}\u{0646}\u{00A0}\u{0627}\u{0644}\u{0623}\u{0648}\u{0644}",
    "\u{062A}\u{0634}\u{0631}\u{064A}\u{0646}\u{00A0}\u{0627}\u{0644}\u{062B}\u{0627}\u{0646}\u{064A}",
    "\u{0643}\u{0627}\u{0646}\u{0648}\u{0646}\u{00A0}\u{0627}\u{0644}\u{0623}\u{0648}\u{0644}",
];
const GREGORIAN_MONTHS_AR: [&str; 12] = [
    "\u{064A}\u{0646}\u{0627}\u{064A}\u{0631}",
    "\u{0641}\u{0628}\u{0631}\u{0627}\u{064A}\u{0631}",
    "\u{0645}\u{0627}\u{0631}\u{0633}",
    "\u{0623}\u{0628}\u{0631}\u{064A}\u{0644}",
    "\u{0645}\u{0627}\u{064A}\u{0648}",
    "\u{064A}\u{0648}\u{0646}\u{064A}\u{0648}",
    "\u{064A}\u{0648}\u{0644}\u{064A}\u{0648}",
    "\u{0623}\u{063A}\u{0633}\u{0637}\u{0633}",
    "\u{0633}\u{0628}\u{062A}\u{0645}\u{0628}\u{0631}",
    "\u{0623}\u{0643}\u{062A}\u{0648}\u{0628}\u{0631}",
    "\u{0646}\u{0648}\u{0641}\u{0645}\u{0628}\u{0631}",
    "\u{062F}\u{064A}\u{0633}\u{0645}\u{0628}\u{0631}",
];

fn is_umalqura_arabic_lcid(lang_id: u32) -> bool {
    let primary = lang_id & 0x03FF;
    is_b2_bare_hijri_lcid(lang_id)
        || matches!(primary, 0x01 | 0x62 | 0x63 | 0x65 | 0x6A | 0x73 | 0x8C)
        || matches!(
            lang_id,
            0x0014
                | 0x0046
                | 0x045F
                | 0x0846
                | 0x0859
                | 0x0867
                | 0x09FF
                | 0x105F
                | 0x180C
                | 0x1C0C
                | 0x200C
                | 0x280C
                | 0x340C
                | 0x380C
        )
}

fn is_b2_bare_hijri_lcid(lang_id: u32) -> bool {
    // P55-T07, P63-T01, P64-T02 & P65-T03: Unmapped / neutral / zero / pseudo-locale LCIDs that
    // enter bare `B2` stale-table and 1900-epoch `0..=59` weekday mode under `B2[$-LLLL]`, fall
    // back to Arabic under `[$-6LLLL]`/`[$-17LLLL]`, and fall back to English under `[$-4LLLL]`/
    // `[$-8LLLL]`/`[$-16LLLL]`. Verified across all 437 Windows/neutral LCIDs plus `0x0000`.
    matches!(
        lang_id,
        0x0000
            | 0x0001
            | 0x0002
            | 0x007B
            | 0x007D
            | 0x0089..=0x0090
            | 0x0093..=0x009F
            | 0x043C
            | 0x047F
            | 0x0901
            | 0x1000
    )
}

fn is_unmapped_cal_lcid(lang_id: u32) -> bool {
    is_b2_bare_hijri_lcid(lang_id) || lang_id == 0x0014
}

fn is_east_asian_unmapped_lcid(lang_id: u32) -> bool {
    // P65-T01: Exact unmapped LCID bucket for `cal_hi` `0x0E..=0x14` (`INTLDATE.DLL`) verified
    // across all 422 Windows LCIDs + `0x0000` (falling back to US English names).
    is_unmapped_cal_lcid(lang_id)
        || matches!(
            lang_id,
            0x00A0..=0x00AF
                | 0x047B
                | 0x047D
                | 0x0489..=0x048B
                | 0x048D..=0x0490
                | 0x0493..=0x04AF
        )
}

fn is_saka_devanagari_lcid(lang_id: u32) -> bool {
    // P65-T01: Exact 28 Devanagari LCIDs for `CAL_SAKA` (`cal_hi == 0x10`) verified across all
    // 422 Windows LCIDs.
    matches!(
        lang_id,
        0x0039
            | 0x0061
            | 0x0062
            | 0x0401
            | 0x0439
            | 0x0462
            | 0x0801
            | 0x0861
            | 0x09FF
            | 0x0C01
            | 0x1001
            | 0x1401
            | 0x1801
            | 0x180C
            | 0x1C01
            | 0x1C0C
            | 0x2001
            | 0x200C
            | 0x2401
            | 0x2801
            | 0x280C
            | 0x2C01
            | 0x3001
            | 0x3401
            | 0x340C
            | 0x3801
            | 0x3C01
            | 0x4001
    )
}

// P65-T01: `INTLDATE.DLL` `RT_STRING` `[42001..42045]` (`CAL_SAKA`) and `[52500..52523]`,
// `[52700..52723]` (East-Asian Lunar / Korean traditional month names).
const SAKA_MONTHS_LATIN: [&str; 12] = [
    "Chaitra",
    "Vaisakha",
    "Jyaistha",
    "Asadha",
    "Sravana",
    "Bhadra",
    "Asvina",
    "Karthika",
    "Agrahayana",
    "Pausa",
    "Magha",
    "Phalguna",
];
const SAKA_MONTHS_DEVA: [&str; 12] = [
    "\u{091A}\u{0948}\u{0924}\u{094D}\u{0930}",
    "\u{0935}\u{0948}\u{0936}\u{093E}\u{0916}",
    "\u{091C}\u{094D}\u{092F}\u{0947}\u{0937}\u{094D}\u{091F}",
    "\u{0906}\u{0937}\u{093E}\u{095D}",
    "\u{0936}\u{094D}\u{0930}\u{093E}\u{0935}\u{0923}",
    "\u{092D}\u{093E}\u{0926}\u{094D}\u{0930}",
    "\u{0906}\u{0936}\u{094D}\u{0935}\u{0940}\u{0928}",
    "\u{0958}\u{093E}\u{0930}\u{094D}\u{0924}\u{0940}\u{0915}",
    "\u{0905}\u{0917}\u{094D}\u{0930}\u{0939}\u{093E}\u{092F}\u{0928}",
    "\u{092A}\u{094C}\u{0938}\u{093E}",
    "\u{092E}\u{093E}\u{0918}",
    "\u{092B}\u{0932}\u{094D}\u{0917}\u{0941}\u{0923}",
];
const SAKA_WEEKDAYS_LATIN_ABBR: [&str; 7] =
    ["Ravi", "Som", "Mangal", "Budh", "Guru", "Sukra", "Sani"];
const SAKA_WEEKDAYS_LATIN_FULL: [&str; 7] = [
    "Ravivara",
    "Somavara",
    "Mangalvara",
    "Budhavara",
    "Guruvara",
    "Sukravara",
    "Sanivara",
];
const SAKA_WEEKDAYS_DEVA: [&str; 7] = [
    "\u{0930}\u{0935}\u{093F}\u{0935}\u{093E}\u{0930}",
    "\u{0938}\u{094B}\u{092E}\u{0935}\u{093E}\u{0930}",
    "\u{092E}\u{0902}\u{0917}\u{0932}\u{0935}\u{093E}\u{0930}",
    "\u{092C}\u{0941}\u{0927}\u{0935}\u{093E}\u{0930}",
    "\u{0917}\u{0941}\u{0930}\u{0941}\u{0935}\u{093E}\u{0930}",
    "\u{0936}\u{0941}\u{0915}\u{094D}\u{0930}\u{0935}\u{093E}\u{0930}",
    "\u{0936}\u{0928}\u{093F}\u{0935}\u{093E}\u{0930}",
];
const LUNAR_MONTHS_JA: [&str; 12] = [
    "\u{6B63}\u{6708}",
    "\u{4E8C}\u{6708}",
    "\u{4E09}\u{6708}",
    "\u{56DB}\u{6708}",
    "\u{4E94}\u{6708}",
    "\u{516D}\u{6708}",
    "\u{4E03}\u{6708}",
    "\u{516B}\u{6708}",
    "\u{4E5D}\u{6708}",
    "\u{5341}\u{6708}",
    "\u{5341}\u{4E00}\u{6708}",
    "\u{5341}\u{4E8C}\u{6708}",
];
const LUNAR_MONTHS_KO: [&str; 12] = [
    "\u{C815}\u{C6D4}",
    "\u{C774}\u{C6D4}",
    "\u{C0BC}\u{C6D4}",
    "\u{C0AC}\u{C6D4}",
    "\u{C624}\u{C6D4}",
    "\u{C720}\u{C6D4}",
    "\u{CE60}\u{C6D4}",
    "\u{D314}\u{C6D4}",
    "\u{AD6C}\u{C6D4}",
    "\u{C2DC}\u{C6D4}",
    "\u{B3D9}\u{C9D3}\u{B2EC}",
    "\u{C123}\u{B2EC}",
];
const LUNAR_MONTHS_ZH_TW: [&str; 12] = [
    "\u{4E00}\u{6708}",
    "\u{4E8C}\u{6708}",
    "\u{4E09}\u{6708}",
    "\u{56DB}\u{6708}",
    "\u{4E94}\u{6708}",
    "\u{516D}\u{6708}",
    "\u{4E03}\u{6708}",
    "\u{516B}\u{6708}",
    "\u{4E5D}\u{6708}",
    "\u{5341}\u{6708}",
    "\u{5341}\u{4E00}\u{6708}",
    "\u{5341}\u{4E8C}\u{6708}",
];
const LUNAR_MONTHS_ZH_CN: [&str; 12] = [
    "\u{6B63}\u{6708}",
    "\u{4E8C}\u{6708}",
    "\u{4E09}\u{6708}",
    "\u{56DB}\u{6708}",
    "\u{4E94}\u{6708}",
    "\u{516D}\u{6708}",
    "\u{4E03}\u{6708}",
    "\u{516B}\u{6708}",
    "\u{4E5D}\u{6708}",
    "\u{5341}\u{6708}",
    "\u{5341}\u{4E00}\u{6708}",
    "\u{5341}\u{4E8C}\u{6708}",
];

// P65-T01: Exact 91-year cyclic East-Asian Lunar tables from `INTLDATE.DLL` (`0x10011380` for
// `cal_hi` `0x0E`/`0x12`/`0x13` and `0x100110a0` for `0x0F`/`0x11`, anchored at 1960, `0x10001941`).
const INTLDATE_LUNAR_TBL_0E: [u32; 91] = [
    0xad50_1c16,
    0xab50_0f20,
    0x4b60_0520,
    0xa570_1914,
    0xa570_0d20,
    0x5270_0220,
    0x6931_1613,
    0xd950_0920,
    0x6aa8_1e17,
    0x56a0_1120,
    0x9ad0_0620,
    0x4ae8_1b15,
    0x4ae0_0f20,
    0xa4e0_0320,
    0xd268_1714,
    0xd250_0b20,
    0xd548_1f18,
    0xb540_1220,
    0xd6a0_0720,
    0x96d0_1c16,
    0x95b0_1020,
    0x49b0_0520,
    0xa4d8_1914,
    0xa4b0_0d20,
    0xb258_022a,
    0x6a50_1420,
    0x6d40_0920,
    0xb5a8_1d16,
    0x2b61_1220,
    0x95b0_0620,
    0x49b8_1b15,
    0x4970_0f20,
    0x64b0_0420,
    0x6a50_1713,
    0xea50_0a20,
    0x6d48_1f18,
    0x5ad0_1320,
    0x2b61_0820,
    0x9370_1c15,
    0x92e0_1020,
    0xc960_0520,
    0xe4a8_1814,
    0xd4a0_0c20,
    0xda50_0120,
    0x5aa8_1612,
    0x56c0_0920,
    0xaad8_1d17,
    0x25d0_1220,
    0x92d0_0720,
    0xc958_1a15,
    0xa950_0e20,
    0xb4a0_0320,
    0xba50_1713,
    0xb550_0a20,
    0x55a8_1f19,
    0x4ba0_1320,
    0xa5b0_0820,
    0x52b8_1c15,
    0x52b0_1020,
    0xa950_0520,
    0xb4a8_1914,
    0x6aa0_0c20,
    0xad50_0120,
    0x55a8_1612,
    0x4b60_0a20,
    0xa570_1d16,
    0xa570_1120,
    0x5271_0720,
    0x6931_1b15,
    0xd930_0d20,
    0x5aa0_0320,
    0xab50_1713,
    0x96d0_0b20,
    0x4ae8_1f1b,
    0x4ae0_1320,
    0xa4d0_0820,
    0xd268_1c16,
    0xd250_0f20,
    0xd520_0420,
    0xdaa0_1815,
    0xb6a0_0c20,
    0x96d0_0120,
    0x4ad8_1612,
    0x49b0_0a20,
    0xa4b8_1e17,
    0xa4b0_1120,
    0xb250_0620,
    0xb528_1a15,
    0x6d40_0e20,
    0xada0_0220,
    0x95b0_1713,
];
const INTLDATE_LUNAR_TBL_0F_11: [u32; 91] = [
    0xad50_1c16,
    0xab50_0f20,
    0x4b60_0520,
    0xa570_1914,
    0xa570_0d20,
    0x5260_0220,
    0xe930_1613,
    0xd950_0920,
    0x5aa8_1e17,
    0x56a0_1120,
    0x96d0_0620,
    0x4ae8_1b15,
    0x4ad0_0f20,
    0xa4d0_0320,
    0xd268_1714,
    0xd250_0b20,
    0xd528_1f18,
    0xb540_1220,
    0xb6a0_0720,
    0x96d0_1c16,
    0x95b0_1020,
    0x49b0_0520,
    0xa4b8_1914,
    0xa4b0_0d20,
    0xb258_022a,
    0x6a50_1420,
    0x6d40_0920,
    0xada0_1d16,
    0xab60_1220,
    0x9370_0620,
    0x4978_1b15,
    0x4970_0f20,
    0x64b0_0420,
    0x6a50_1713,
    0xea50_0a20,
    0x6b28_1f18,
    0x5ac0_1320,
    0xab60_0820,
    0x9368_1c15,
    0x92e0_1020,
    0xc960_0520,
    0xd4a8_1814,
    0xd4a0_0c20,
    0xda50_0120,
    0x5aa8_1612,
    0x56a0_0920,
    0xaad8_1d17,
    0x25d0_1220,
    0x92d0_0720,
    0xc958_1a15,
    0xa950_0e20,
    0xb4a0_0320,
    0xb551_1713,
    0xad50_0a20,
    0x55a8_1f19,
    0x4ba0_1320,
    0xa5b0_0820,
    0x52b9_1c15,
    0x52b0_1020,
    0xa930_0520,
    0x74a8_1914,
    0x6aa0_0c20,
    0xad50_0120,
    0x4da8_1612,
    0x4b60_0a20,
    0xa570_1d16,
    0xa4e0_1120,
    0xd260_0720,
    0xe930_1b15,
    0xd530_0d20,
    0x5aa0_0320,
    0x6b50_1713,
    0x96d0_0b20,
    0x4ae8_1f1b,
    0x4ad0_1320,
    0xa4d0_0820,
    0xd258_1c16,
    0xd250_0f20,
    0xd520_0420,
    0xdaa0_1815,
    0xb5a0_0c20,
    0x56d0_0120,
    0x4ad8_1612,
    0x49b0_0a20,
    0xa4b8_1e17,
    0xa4b0_1120,
    0xaa50_0620,
    0xb528_1a15,
    0x6d20_0e20,
    0xada0_0220,
    0x55b0_1713,
];

fn is_gregorian_leap(y: i32) -> bool {
    (y % 4 == 0 && y % 100 != 0) || (y % 400 == 0)
}

fn serial_to_saka(day_i64: i64, date_1904: bool) -> Result<(i32, u32, u32), FormatError> {
    // P65-T01: Exact port of `INTLDATE.DLL` `0x10008a71..0x10008b3f` (`CAL_SAKA = 0x10`).
    let (gy, gm, gd) =
        serial_to_date(day_i64, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    if gm == 2 && gd == 29 && !is_gregorian_leap(gy) {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, gd) = if gd == 0 { (1900, 1, 1) } else { (gy, gm, gd) };
    const CUM_NONLEAP: [i32; 12] = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    const CUM_LEAP: [i32; 12] = [0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335];
    let doy0 = if is_gregorian_leap(gy) {
        CUM_LEAP[(gm.saturating_sub(1) as usize).min(11)] + (gd as i32) - 1
    } else {
        CUM_NONLEAP[(gm.saturating_sub(1) as usize).min(11)] + (gd as i32) - 1
    };
    let eff_gy = if doy0 < 80 { gy - 1 } else { gy };
    let saka_y = eff_gy - 78;
    let chaitra_len = if is_gregorian_leap(eff_gy) { 31 } else { 30 };
    let mut rem = if doy0 < 80 {
        chaitra_len + 255 + doy0
    } else {
        doy0 - 80
    };
    let (saka_m, saka_d) = if rem < chaitra_len {
        (1u32, (rem + 1) as u32)
    } else {
        rem -= chaitra_len;
        if rem < 155 {
            ((rem / 31 + 2) as u32, (rem % 31 + 1) as u32)
        } else {
            let r2 = rem - 155;
            ((r2 / 30 + 7) as u32, (r2 % 30 + 1) as u32)
        }
    };
    Ok((saka_y, saka_m, saka_d))
}

fn serial_to_east_asian_lunar(
    cal_hi: u32,
    day_i64: i64,
    date_1904: bool,
) -> Result<(i32, u32, u32), FormatError> {
    // P65-T01: Exact port of `INTLDATE.DLL` `0x10001941..0x10001cae` (`cal_hi` `0x0E`, `0x0F`,
    // `0x11`, `0x12`, `0x13`).
    let (gy, gm, gd) =
        serial_to_date(day_i64, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    if gm == 2 && gd == 29 && !is_gregorian_leap(gy) {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, gd) = if gd == 0 { (1900, 1, 1) } else { (gy, gm, gd) };
    const CUM: [i32; 25] = [
        0, 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 0, 31, 60, 91, 121, 152, 182,
        213, 244, 274, 305, 335,
    ];
    let is_cn = matches!(cal_hi, 0x0F | 0x11);
    let tbl = if is_cn {
        &INTLDATE_LUNAR_TBL_0F_11
    } else {
        &INTLDATE_LUNAR_TBL_0E
    };
    let leap = usize::from(is_gregorian_leap(gy));
    let doy = CUM[leap * 12 + (gm as usize)] + (gd as i32);
    let mut idx = if gy < 1960 {
        let q = (1960 - gy) / 91;
        ((q * 91) + gy - 1869) as usize
    } else {
        ((gy - 1960) % 91) as usize
    };
    if idx >= 91 {
        return Err(FormatError::OutOfRangeDate);
    }
    let mut entry = tbl[idx];
    let mut ny_m = (entry >> 4) & 0xF;
    let mut ny_d = (entry >> 8) & 0xFF;
    if is_cn && (INTLDATE_LUNAR_TBL_0E[idx] & 0x1_0000) != 0 {
        ny_d = ny_d.saturating_sub(1);
    }
    let mut out_y = gy;
    let doy_adj = if gm < ny_m || (gm == ny_m && gd < ny_d) {
        if idx == 0 {
            // Exact `0x10001a55`: wraps table index to 90 WITHOUT decrementing `out_y`.
            idx = 90;
            entry = tbl[idx];
            ny_m = (entry >> 4) & 0xF;
            ny_d = (entry >> 8) & 0xFF;
            doy + 365
        } else {
            idx -= 1;
            out_y = gy - 1;
            let prev_leap = i32::from(is_gregorian_leap(out_y));
            entry = tbl[idx];
            ny_m = (entry >> 4) & 0xF;
            ny_d = (entry >> 8) & 0xFF;
            if is_cn && (INTLDATE_LUNAR_TBL_0E[idx] & 0x1_0000) != 0 {
                ny_d = ny_d.saturating_sub(1);
            }
            doy + 365 + prev_leap
        }
    } else {
        doy
    };
    if !(1..=12).contains(&ny_m) {
        return Err(FormatError::OutOfRangeDate);
    }
    let mut rem = doy_adj - CUM[ny_m as usize] - (ny_d as i32) + 1;
    if rem < 0 {
        rem = 1;
    }
    let bits = ((entry >> 16) & 0xFFFF) as u16;
    let mut mask: u16 = 0x8000;
    let mut lunar_m = 1u32;
    let mut mlen = if (bits & mask) != 0 { 30 } else { 29 };
    while rem > mlen {
        rem -= mlen;
        mask >>= 1;
        lunar_m += 1;
        mlen = if (bits & mask) != 0 { 30 } else { 29 };
    }
    Ok((out_y, lunar_m, rem.max(0) as u32))
}

fn is_hebrew_script_lcid(lang_id: u32) -> bool {
    matches!(lang_id & 0x03FF, 0x000D | 0x0001 | 0x0062)
        || matches!(
            lang_id,
            0x043D | 0x105F | 0x180C | 0x1C0C | 0x200C | 0x280C | 0x340C
        )
}

fn is_hijri_arabic_fallback_lcid(lang_id: u32) -> bool {
    is_b2_bare_hijri_lcid(lang_id) || matches!(lang_id, 0x0014 | 0x0473)
}

fn resolve_hijri_month_for_lcid(
    raw_lcid: u32,
    m_idx: usize,
    abbr: bool,
    is_umalqura: bool,
) -> String {
    let lang_id = raw_lcid & 0xFFFF;
    let primary = lang_id & 0x03FF;
    if is_umalqura {
        // P54-T06, P55-T07, P59-T04C & P61-T03: `CAL_UMALQURA` (`[$-17LLLL]`) dispatches strictly
        // to French (`0x000C`/`0x040C` only; Belgian/Canadian/Swiss French `0x080C`/`0x0C0C`/
        // `0x100C` fall back to English), Arabic `HIJRI_MONTHS_AR` (Arabic, Persian `0x29`,
        // Central Kurdish `0x92`, Pashto `0x63`, Dari `0x8C`, Divehi `0x65`, etc.), or English.
        if matches!(lang_id, 0x000C | 0x040C) {
            return HIJRI_MONTHS_FR[m_idx].to_string();
        }
        if matches!(primary, 0x29 | 0x92) || is_umalqura_arabic_lcid(lang_id) {
            return HIJRI_MONTHS_AR[m_idx].to_string();
        }
        return HIJRI_MONTHS_EN[m_idx].to_string();
    }
    if primary == 0x01 {
        // `CAL_HIJRI` (`[$-6LLLL]` / `B2[$-LLLL]`) queries Win32 `CAL_HIJRI` (ASCII space &
        // `الآخرة`) for `ar-EG` (`0x0C01`), `ar-LY` (`0x1001`), and `ar-DZ` (`0x1401`), while
        // all other `ar-*` LCIDs use `HIJRI_MONTHS_AR`.
        if matches!(lang_id, 0x0C01 | 0x1001 | 0x1401) {
            if let Some(s) = crate::win_locale::query_windows_hijri_month(lang_id, m_idx, abbr) {
                return s;
            }
        }
        HIJRI_MONTHS_AR[m_idx].to_string()
    } else if is_hijri_arabic_fallback_lcid(lang_id) {
        HIJRI_MONTHS_AR[m_idx].to_string()
    } else if let Some(s) = crate::win_locale::query_windows_hijri_month(lang_id, m_idx, abbr) {
        s
    } else if primary == 0x0C {
        HIJRI_MONTHS_FR[m_idx].to_string()
    } else {
        HIJRI_MONTHS_EN[m_idx].to_string()
    }
}

const HEBREW_MONTHS_COMMON: [&str; 12] = [
    "תשרי", "חשון", "כסלו", "טבת", "שבט", "אדר", "ניסן", "אייר", "סיון", "תמוז", "אב", "אלול",
];

const HEBREW_MONTHS_LEAP: [&str; 13] = [
    "תשרי",
    "חשון",
    "כסלו",
    "טבת",
    "שבט",
    "אדר א",
    "אדר ב",
    "ניסן",
    "אייר",
    "סיון",
    "תמוז",
    "אב",
    "אלול",
];

// P56-T07: Non-Hebrew LCID (`[$-80409]`, `[$-8040C]`, etc.) Hebrew calendar transliterated months
// and weekdays, plus Hebrew (`[$-8040D]`) 1-letter `ddd` and NBSP full `dddd` tables verified
// against Excel 16 (`EXCEL.EXE 20468`).
const HEBREW_MONTHS_COMMON_EN: [&str; 12] = [
    "Tishrei", "Cheshvan", "Kislev", "Tevet", "Shvat", "Adar", "Nisan", "Iyar", "Sivan", "Tamuz",
    "Av", "Elul",
];
const HEBREW_MONTHS_LEAP_EN: [&str; 13] = [
    "Tishrei", "Cheshvan", "Kislev", "Tevet", "Shvat", "AdarI", "AdarII", "Nisan", "Iyar", "Sivan",
    "Tamuz", "Av", "Elul",
];
const HEBREW_WEEKDAYS_HE_ABBR: [&str; 7] = ["א", "ב", "ג", "ד", "ה", "ו", "ש"];
const HEBREW_WEEKDAYS_HE_FULL: [&str; 7] = [
    "יום\u{00A0}ראשון",
    "יום\u{00A0}שני",
    "יום\u{00A0}שלישי",
    "יום\u{00A0}רביעי",
    "יום\u{00A0}חמישי",
    "יום\u{00A0}שישי",
    "שבת",
];
const HEBREW_WEEKDAYS_EN: [&str; 7] = [
    "Yom Rishon",
    "Yom Sheni",
    "Yom Shlishi",
    "Yom Revi'i",
    "Yom Chamishi",
    "Yom Shishi",
    "Shabat",
];

const PERSIAN_MONTHS: [&str; 12] = [
    "فروردین",
    "اردیبهشت",
    "خرداد",
    "تیر",
    "مرداد",
    "شهریور",
    "مهر",
    "آبان",
    "آذر",
    "دی",
    "بهمن",
    "اسفند",
];
const PERSIAN_MONTHS_EN: [&str; 12] = [
    "Farvardin",
    "Ordibehesht",
    "Khord\u{0101}d",
    "Tir",
    "Mord\u{0101}d",
    "Shahrivar",
    "Mehr",
    "\u{1FB9}ban",
    "\u{1FB9}zar",
    "Day",
    "Bahm\u{0101}n",
    "Esfand",
];
const PERSIAN_MONTHS_FR: [&str; 12] = [
    "F\u{00E0}rv\u{00E0}rdine",
    "ordib\u{00E9}h\u{00E9}cht",
    "khordad",
    "tir",
    "mord\u{00E0}d",
    "sh\u{00E0}h\u{0155}iv\u{00E0}r",
    "m\u{00E9}hr",
    "aban",
    "az\u{00E0}r",
    "d\u{00E9}y",
    "b\u{00E0}hm\u{00E0}n",
    "\u{00E9}sf\u{00E0}nd",
];
// P58-T06A: Excel 16 built-in Persian (`0x16`) weekday table for all non-`0x0429` non-EN/FR/0001
// LCIDs (uses Persian `یکشنبه` U+06CC and ASCII space `سه شنبه`, whereas `[$-160429]` queries
// Win32 `0x0429` producing Arabic Yeh `يكشنبه` U+064A and NBSP `سه\u{00A0}شنبه`).
const PERSIAN_WEEKDAYS_FA: [&str; 7] = [
    "\u{06CC}\u{06A9}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{062F}\u{0648}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{0633}\u{0647} \u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{0686}\u{0647}\u{0627}\u{0631}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{067E}\u{0646}\u{062C}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{062C}\u{0645}\u{0639}\u{0647}",
    "\u{0634}\u{0646}\u{0628}\u{0647}",
];
const PERSIAN_WEEKDAYS_EN: [&str; 7] = [
    "Yekshanbeh",
    "Doshanbeh",
    "Seshanbeh",
    "Chah\u{0101}rshanbeh",
    "Panjshanbeh",
    "Jom'eh",
    "shanbeh",
];
const PERSIAN_WEEKDAYS_FR: [&str; 7] = [
    "Y\u{00E9}kchanb\u{00E9}",
    "Doch\u{00E0}nb\u{00E9}",
    "S\u{00E9}ch\u{00E0}nbe",
    "Chaharchanb\u{00E9}",
    "P\u{00E0}njch\u{00E0}nb\u{00E9}",
    "Jom\u{00E9}",
    "Ch\u{00E0}nbe",
];
const UMALQURA_WEEKDAYS_FR: [&str; 7] = [
    "Dimanche", "Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi",
];
// P60-T03: Under `CAL_UMALQURA` (`[$-170429]` / `[$-170029]`), Excel 16 emits its built-in
// 7-weekday Persian table for BOTH `ddd` and `dddd` (Arabic Yeh `يكشنبه` U+064A and ASCII spaces
// `سه شنبه` / `چهار شنبه`, NOT Win32 `0x0429`).
const UMALQURA_WEEKDAYS_FA: [&str; 7] = [
    "\u{064A}\u{06A9}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{062F}\u{0648}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{0633}\u{0647} \u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{0686}\u{0647}\u{0627}\u{0631} \u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{067E}\u{0646}\u{062C}\u{0634}\u{0646}\u{0628}\u{0647}",
    "\u{062C}\u{0645}\u{0639}\u{0647}",
    "\u{0634}\u{0646}\u{0628}\u{0647}",
];

fn apply_native_digit_substitution(text: &str, locale_id: Option<u32>) -> String {
    // P55-T08 & P65-T02: High 7-bit numeral-system selector `[$-NNCCLLLL]` (`(id >> 24) & 0x7F`)
    // substitutes ASCII `0..9` for `0x02..=0x13` (`0x02` Arabic-Indic .. `0x09` Tamil keeping `'0'`,
    // `0x0F` Tibetan, `0x10` Myanmar, `0x11` Ethiopic keeping `'0'`, `0x12` Khmer, `0x13` Mongolian),
    // while `0x00..=0x01`, `0x14..=0x1A`, and `0x28..=0x7F` pass through ASCII digits (`0x1B..=0x27`
    // dispatch via `resolve_effective_dbnum`).
    let nn7 = locale_id.map(|id| (id >> 24) & 0x7F).unwrap_or(0);
    if !(0x02..=0x13).contains(&nn7) {
        return text.to_string();
    }
    let zero_cp: u32 = match nn7 {
        0x02 => 0x0660,
        0x03 => 0x06F0,
        0x04 => 0x0966,
        0x05 => 0x09E6,
        0x06 => 0x0A66,
        0x07 => 0x0AE6,
        0x08 => 0x0B66,
        0x09 => 0x0BE6,
        0x0A => 0x0C66,
        0x0B => 0x0CE6,
        0x0C => 0x0D66,
        0x0D => 0x0E50,
        0x0E => 0x0ED0,
        0x0F => 0x0F20,
        0x10 => 0x1040,
        0x11 => 0x1368,
        0x12 => 0x17E0,
        0x13 => 0x1810,
        _ => return text.to_string(),
    };
    let mut out = String::with_capacity(text.len() * 3);
    for ch in text.chars() {
        if ch.is_ascii_digit() {
            let d = (ch as u32) - ('0' as u32);
            if matches!(nn7, 0x09 | 0x11) && d == 0 {
                out.push('0');
            } else if let Some(rep) = char::from_u32(zero_cp + d) {
                out.push(rep);
            } else {
                out.push(ch);
            }
        } else {
            out.push(ch);
        }
    }
    out
}

fn japanese_era_from_gregorian(
    gy: i32,
    gm: u32,
    gd: u32,
) -> (&'static str, &'static str, &'static str, i32) {
    let key = (gy, gm, gd);
    if key >= (2019, 5, 1) {
        ("令和", "令", "R", gy - 2018)
    } else if key >= (1989, 1, 8) {
        ("平成", "平", "H", gy - 1988)
    } else if key >= (1926, 12, 25) {
        ("昭和", "昭", "S", gy - 1925)
    } else if key >= (1912, 7, 30) {
        ("大正", "大", "T", gy - 1911)
    } else {
        ("明治", "明", "M", gy - 1867)
    }
}

// P59-T03 (`INTLDATE.DLL` `0x1000e680` 654-year lookup table & `0x1000eba0` 7 month-length
// profiles, `0x100036d6..0x1000387d`): Excel 16's `CAL_HEBREW` (`0x08`) converts Gregorian
// `(gy, gm, gd)` via `(gy - 1585).rem_euclid(654)` and wraps `(gy - 1584).rem_euclid(654)` on
// year rollover (matching Excel's exact year >= 5999 drift through serial 2958465 = 22 04 13760).
const INTLDATE_HEBREW_TABLE_654: [[u8; 2]; 654] = [
    [0, 4],
    [11, 2],
    [21, 6],
    [1, 3],
    [13, 2],
    [25, 4],
    [5, 3],
    [16, 2],
    [27, 6],
    [9, 1],
    [20, 2],
    [0, 6],
    [11, 3],
    [23, 4],
    [4, 2],
    [14, 3],
    [27, 4],
    [8, 2],
    [18, 3],
    [28, 6],
    [11, 1],
    [22, 5],
    [2, 3],
    [12, 3],
    [25, 4],
    [6, 2],
    [16, 3],
    [26, 6],
    [8, 2],
    [20, 1],
    [0, 6],
    [11, 2],
    [24, 4],
    [4, 3],
    [15, 2],
    [25, 6],
    [8, 1],
    [19, 2],
    [29, 6],
    [9, 3],
    [22, 4],
    [3, 2],
    [13, 3],
    [25, 4],
    [6, 3],
    [17, 2],
    [27, 6],
    [7, 3],
    [19, 2],
    [31, 4],
    [11, 3],
    [23, 4],
    [5, 2],
    [15, 3],
    [25, 6],
    [6, 2],
    [19, 1],
    [29, 6],
    [10, 2],
    [22, 4],
    [3, 3],
    [14, 2],
    [24, 6],
    [6, 1],
    [17, 3],
    [28, 5],
    [8, 3],
    [20, 1],
    [32, 5],
    [12, 3],
    [22, 6],
    [4, 1],
    [16, 2],
    [26, 6],
    [6, 3],
    [17, 2],
    [0, 4],
    [10, 3],
    [22, 4],
    [3, 2],
    [14, 3],
    [24, 6],
    [5, 2],
    [17, 1],
    [28, 6],
    [9, 2],
    [19, 3],
    [31, 4],
    [13, 2],
    [23, 6],
    [3, 3],
    [15, 1],
    [27, 5],
    [7, 3],
    [17, 3],
    [29, 4],
    [11, 2],
    [21, 6],
    [3, 1],
    [14, 2],
    [25, 6],
    [5, 3],
    [16, 2],
    [28, 4],
    [9, 3],
    [20, 2],
    [0, 6],
    [12, 1],
    [23, 6],
    [4, 2],
    [14, 3],
    [26, 4],
    [8, 2],
    [18, 3],
    [0, 4],
    [10, 3],
    [21, 5],
    [1, 3],
    [13, 1],
    [24, 5],
    [5, 3],
    [15, 3],
    [27, 4],
    [8, 2],
    [19, 3],
    [29, 6],
    [10, 2],
    [22, 4],
    [3, 3],
    [14, 2],
    [26, 4],
    [6, 3],
    [18, 2],
    [28, 6],
    [10, 1],
    [20, 6],
    [2, 2],
    [12, 3],
    [24, 4],
    [5, 2],
    [16, 3],
    [28, 4],
    [8, 3],
    [19, 2],
    [0, 6],
    [12, 1],
    [23, 5],
    [3, 3],
    [14, 3],
    [26, 4],
    [7, 2],
    [17, 3],
    [28, 6],
    [9, 2],
    [21, 4],
    [1, 3],
    [13, 2],
    [25, 4],
    [5, 3],
    [16, 2],
    [27, 6],
    [9, 1],
    [19, 3],
    [0, 5],
    [11, 3],
    [23, 4],
    [4, 2],
    [14, 3],
    [25, 6],
    [7, 1],
    [18, 2],
    [28, 6],
    [9, 3],
    [21, 4],
    [2, 2],
    [12, 3],
    [25, 4],
    [6, 2],
    [16, 3],
    [26, 6],
    [8, 2],
    [20, 1],
    [0, 6],
    [11, 2],
    [22, 6],
    [4, 1],
    [15, 2],
    [25, 6],
    [6, 3],
    [18, 1],
    [29, 5],
    [9, 3],
    [22, 4],
    [2, 3],
    [13, 2],
    [23, 6],
    [4, 3],
    [15, 2],
    [27, 4],
    [7, 3],
    [19, 2],
    [31, 4],
    [11, 3],
    [21, 6],
    [3, 2],
    [15, 1],
    [25, 6],
    [6, 2],
    [17, 3],
    [29, 4],
    [10, 2],
    [20, 6],
    [3, 1],
    [13, 3],
    [24, 5],
    [4, 3],
    [16, 1],
    [27, 5],
    [7, 3],
    [17, 3],
    [0, 4],
    [11, 2],
    [21, 6],
    [1, 3],
    [13, 2],
    [25, 4],
    [5, 3],
    [16, 2],
    [29, 4],
    [9, 3],
    [19, 6],
    [30, 2],
    [13, 1],
    [23, 6],
    [4, 2],
    [14, 3],
    [27, 4],
    [8, 2],
    [18, 3],
    [0, 4],
    [11, 3],
    [22, 5],
    [2, 3],
    [14, 1],
    [26, 5],
    [6, 3],
    [16, 3],
    [28, 4],
    [10, 2],
    [20, 6],
    [30, 3],
    [11, 2],
    [24, 4],
    [4, 3],
    [15, 2],
    [25, 6],
    [8, 1],
    [19, 2],
    [29, 6],
    [9, 3],
    [22, 4],
    [3, 2],
    [13, 3],
    [25, 4],
    [7, 2],
    [17, 3],
    [27, 6],
    [9, 1],
    [21, 5],
    [1, 3],
    [11, 3],
    [23, 4],
    [5, 2],
    [15, 3],
    [25, 6],
    [6, 2],
    [19, 1],
    [29, 6],
    [10, 2],
    [22, 4],
    [3, 3],
    [14, 2],
    [24, 6],
    [6, 1],
    [18, 2],
    [28, 6],
    [8, 3],
    [20, 4],
    [2, 2],
    [12, 3],
    [24, 4],
    [4, 3],
    [16, 2],
    [26, 6],
    [6, 3],
    [17, 2],
    [0, 4],
    [10, 3],
    [22, 4],
    [3, 2],
    [14, 3],
    [24, 6],
    [5, 2],
    [17, 1],
    [28, 6],
    [9, 2],
    [21, 4],
    [1, 3],
    [13, 2],
    [23, 6],
    [5, 1],
    [15, 3],
    [27, 5],
    [7, 3],
    [19, 1],
    [0, 5],
    [10, 3],
    [22, 4],
    [2, 3],
    [13, 2],
    [24, 6],
    [4, 3],
    [15, 2],
    [27, 4],
    [8, 3],
    [20, 4],
    [1, 2],
    [11, 3],
    [22, 6],
    [3, 2],
    [15, 1],
    [25, 6],
    [7, 2],
    [17, 3],
    [29, 4],
    [10, 2],
    [21, 6],
    [1, 3],
    [13, 1],
    [24, 5],
    [5, 3],
    [15, 3],
    [27, 4],
    [8, 2],
    [19, 6],
    [1, 1],
    [12, 2],
    [22, 6],
    [3, 3],
    [14, 2],
    [26, 4],
    [6, 3],
    [18, 2],
    [28, 6],
    [10, 1],
    [20, 6],
    [2, 2],
    [12, 3],
    [24, 4],
    [5, 2],
    [16, 3],
    [28, 4],
    [9, 2],
    [19, 6],
    [30, 3],
    [12, 1],
    [23, 5],
    [3, 3],
    [14, 3],
    [26, 4],
    [7, 2],
    [17, 3],
    [28, 6],
    [9, 2],
    [21, 4],
    [1, 3],
    [13, 2],
    [25, 4],
    [5, 3],
    [16, 2],
    [27, 6],
    [9, 1],
    [19, 6],
    [30, 2],
    [11, 3],
    [23, 4],
    [4, 2],
    [14, 3],
    [27, 4],
    [7, 3],
    [18, 2],
    [28, 6],
    [11, 1],
    [22, 5],
    [2, 3],
    [12, 3],
    [25, 4],
    [6, 2],
    [16, 3],
    [26, 6],
    [8, 2],
    [20, 4],
    [30, 3],
    [11, 2],
    [24, 4],
    [4, 3],
    [15, 2],
    [25, 6],
    [8, 1],
    [18, 3],
    [29, 5],
    [9, 3],
    [22, 4],
    [3, 2],
    [13, 3],
    [23, 6],
    [6, 1],
    [17, 2],
    [27, 6],
    [7, 3],
    [20, 4],
    [1, 2],
    [11, 3],
    [23, 4],
    [5, 2],
    [15, 3],
    [25, 6],
    [6, 2],
    [19, 1],
    [29, 6],
    [10, 2],
    [20, 6],
    [3, 1],
    [14, 2],
    [24, 6],
    [4, 3],
    [17, 1],
    [28, 5],
    [8, 3],
    [20, 4],
    [1, 3],
    [12, 2],
    [22, 6],
    [2, 3],
    [14, 2],
    [26, 4],
    [6, 3],
    [17, 2],
    [0, 4],
    [10, 3],
    [20, 6],
    [1, 2],
    [14, 1],
    [24, 6],
    [5, 2],
    [15, 3],
    [28, 4],
    [9, 2],
    [19, 6],
    [1, 1],
    [12, 3],
    [23, 5],
    [3, 3],
    [15, 1],
    [27, 5],
    [7, 3],
    [17, 3],
    [29, 4],
    [11, 2],
    [21, 6],
    [1, 3],
    [12, 2],
    [25, 4],
    [5, 3],
    [16, 2],
    [28, 4],
    [9, 3],
    [19, 6],
    [30, 2],
    [12, 1],
    [23, 6],
    [4, 2],
    [14, 3],
    [26, 4],
    [8, 2],
    [18, 3],
    [0, 4],
    [10, 3],
    [22, 5],
    [2, 3],
    [14, 1],
    [25, 5],
    [6, 3],
    [16, 3],
    [28, 4],
    [9, 2],
    [20, 6],
    [30, 3],
    [11, 2],
    [23, 4],
    [4, 3],
    [15, 2],
    [27, 4],
    [7, 3],
    [19, 2],
    [29, 6],
    [11, 1],
    [21, 6],
    [3, 2],
    [13, 3],
    [25, 4],
    [6, 2],
    [17, 3],
    [27, 6],
    [9, 1],
    [20, 5],
    [30, 3],
    [10, 3],
    [22, 4],
    [3, 2],
    [14, 3],
    [24, 6],
    [5, 2],
    [17, 1],
    [28, 6],
    [9, 2],
    [21, 4],
    [1, 3],
    [13, 2],
    [23, 6],
    [5, 1],
    [16, 2],
    [27, 6],
    [7, 3],
    [19, 4],
    [30, 2],
    [11, 3],
    [23, 4],
    [3, 3],
    [14, 2],
    [25, 6],
    [5, 3],
    [16, 2],
    [28, 4],
    [9, 3],
    [21, 4],
    [2, 2],
    [12, 3],
    [23, 6],
    [4, 2],
    [16, 1],
    [26, 6],
    [8, 2],
    [20, 4],
    [30, 3],
    [11, 2],
    [22, 6],
    [4, 1],
    [14, 3],
    [25, 5],
    [6, 3],
    [18, 1],
    [29, 5],
    [9, 3],
    [22, 4],
    [2, 3],
    [13, 2],
    [23, 6],
    [4, 3],
    [15, 2],
    [27, 4],
    [7, 3],
    [20, 4],
    [1, 2],
    [11, 3],
    [21, 6],
    [3, 2],
    [15, 1],
    [25, 6],
    [6, 2],
    [17, 3],
    [29, 4],
    [10, 2],
    [20, 6],
    [3, 1],
    [13, 3],
    [24, 5],
    [4, 3],
    [17, 1],
    [28, 5],
    [8, 3],
    [18, 6],
    [1, 1],
    [12, 2],
    [22, 6],
    [2, 3],
    [14, 2],
    [26, 4],
    [6, 3],
    [17, 2],
    [28, 6],
    [10, 1],
    [20, 6],
    [1, 2],
    [12, 3],
    [24, 4],
    [5, 2],
    [15, 3],
    [28, 4],
    [9, 2],
    [19, 6],
    [33, 3],
    [12, 1],
    [23, 5],
    [3, 3],
    [13, 3],
    [25, 4],
    [6, 2],
    [16, 3],
    [26, 6],
    [8, 2],
    [20, 4],
    [30, 3],
    [11, 2],
    [24, 4],
    [4, 3],
    [15, 2],
    [25, 6],
    [8, 1],
    [18, 6],
    [33, 2],
    [9, 3],
    [22, 4],
    [3, 2],
    [13, 3],
    [25, 4],
    [6, 3],
    [17, 2],
    [27, 6],
    [9, 1],
    [21, 5],
    [1, 3],
    [11, 3],
    [23, 4],
    [5, 2],
    [15, 3],
    [25, 6],
    [6, 2],
    [19, 4],
    [33, 3],
    [10, 2],
    [22, 4],
    [3, 3],
    [14, 2],
];

const INTLDATE_HEBREW_MONTH_PROFILES: [[u32; 14]; 7] = [
    [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    [0, 30, 29, 29, 29, 30, 29, 30, 29, 30, 29, 30, 29, 0],
    [0, 30, 29, 30, 29, 30, 29, 30, 29, 30, 29, 30, 29, 0],
    [0, 30, 30, 30, 29, 30, 29, 30, 29, 30, 29, 30, 29, 0],
    [0, 30, 29, 29, 29, 30, 30, 29, 30, 29, 30, 29, 30, 29],
    [0, 30, 29, 30, 29, 30, 30, 29, 30, 29, 30, 29, 30, 29],
    [0, 30, 30, 30, 29, 30, 30, 29, 30, 29, 30, 29, 30, 29],
];

fn serial_to_hebrew(day_int: i64, date_1904: bool) -> Result<(i32, u32, u32, bool), FormatError> {
    if !date_1904 && day_int == 60 {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, raw_gd) =
        serial_to_date(day_int, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    let gd = if !date_1904 && day_int == 0 {
        1
    } else {
        raw_gd
    };
    let idx = (gy - 1585).rem_euclid(654) as usize;
    let [b0, b1] = INTLDATE_HEBREW_TABLE_654[idx];
    if b1 > 6 {
        return Err(FormatError::OutOfRangeDate);
    }
    let mut prof = INTLDATE_HEBREW_MONTH_PROFILES[b1 as usize];
    let (mut hm, mut hd): (usize, u32) = match b0 {
        0 => (5, 1),
        30 => (3, 30),
        31 => (5, 2),
        32 => (5, 3),
        33 => (3, 29),
        other => (4, u32::from(other)),
    };
    let mut hy = gy + 3760;
    let mut cur_b1 = b1;
    let is_g_leap = (gy % 4 == 0 && gy % 100 != 0) || (gy % 400 == 0);
    let g_mlens: [u32; 12] = [
        31,
        if is_g_leap { 29 } else { 28 },
        31,
        30,
        31,
        30,
        31,
        31,
        30,
        31,
        30,
        31,
    ];
    let mut doy: u32 = gd.saturating_sub(1);
    for &ml in g_mlens.iter().take((gm.saturating_sub(1) as usize).min(12)) {
        doy = doy.saturating_add(ml);
    }
    if doy == 0 {
        return Ok((hy, hm as u32, hd, cur_b1 >= 4));
    }
    if hd.saturating_add(doy) <= prof[hm] {
        return Ok((hy, hm as u32, hd + doy, cur_b1 >= 4));
    }
    let mut rem = doy + hd - prof[hm];
    hm += 1;
    hd = 1;
    while rem > 0 {
        if hm <= 13 && rem <= prof[hm] {
            hd += rem - 1;
            break;
        }
        if hm <= 13 {
            rem -= prof[hm];
        }
        hm += 1;
        if hm > 13 {
            hy += 1;
            let idx2 = (gy - 1584).rem_euclid(654) as usize;
            cur_b1 = INTLDATE_HEBREW_TABLE_654[idx2][1];
            if cur_b1 > 6 {
                return Err(FormatError::OutOfRangeDate);
            }
            prof = INTLDATE_HEBREW_MONTH_PROFILES[cur_b1 as usize];
            hm = 1;
        }
    }
    Ok((hy, hm as u32, hd, cur_b1 >= 4))
}

fn serial_to_persian(day_int: i64, date_1904: bool) -> Result<(i32, u32, u32), FormatError> {
    if !date_1904 && day_int == 60 {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, raw_gd) =
        serial_to_date(day_int, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    let gd = if !date_1904 && day_int == 0 {
        1
    } else {
        raw_gd
    };
    let sun0 = weekday_sun0(day_int, date_1904).unwrap_or(0) as u16;
    if let Some(ymd) = crate::win_locale::query_windows_alt_calendar_ymd(0x0429, gy, gm, gd, sun0) {
        return Ok(ymd);
    }
    // Pure-Rust Borkowski/Jalali fallback for non-Windows targets.
    let g_d_no = {
        let y = i64::from(gy) - 1600;
        let m = i64::from(gm) - 1;
        let d = i64::from(gd) - 1;
        const G_MDAYS: [i64; 12] = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
        let mut gdn = 365 * y + (y + 3) / 4 - (y + 99) / 100 + (y + 399) / 400;
        for &md in &G_MDAYS[..(m as usize)] {
            gdn += md;
        }
        if m > 1 && ((y % 4 == 0 && y % 100 != 0) || (y % 400 == 0)) {
            gdn += 1;
        }
        gdn + d
    };
    let mut j_d_no = g_d_no - 79;
    let j_np = j_d_no.div_euclid(12_053);
    j_d_no = j_d_no.rem_euclid(12_053);
    let mut jy = 979 + 33 * j_np + 4 * (j_d_no / 1461);
    j_d_no %= 1461;
    if j_d_no >= 366 {
        jy += (j_d_no - 1) / 365;
        j_d_no = (j_d_no - 1) % 365;
    }
    const J_MDAYS: [i64; 12] = [31, 31, 31, 31, 31, 31, 30, 30, 30, 30, 30, 29];
    let mut jm = 1u32;
    for &md in &J_MDAYS {
        if j_d_no < md {
            break;
        }
        j_d_no -= md;
        jm += 1;
    }
    Ok((jy as i32, jm, (j_d_no + 1) as u32))
}

fn serial_to_umalqura(day_int: i64, date_1904: bool) -> Result<(i32, u32, u32), FormatError> {
    if !date_1904 && day_int == 60 {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, raw_gd) =
        serial_to_date(day_int, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    let gd = if !date_1904 && day_int == 0 {
        1
    } else {
        raw_gd
    };
    let sun0 = weekday_sun0(day_int, date_1904).unwrap_or(0) as u16;
    // P56-T08: Excel's built-in UmAlQura (`0x17`) lookup table terminates at `2077-11-15` (serial
    // `64969`, `1500-12-29`), whereas Win32 `GetDateFormatW` extends one day further to
    // `2077-11-16` (`1500-12-30`). Fall back to Kuwaiti Hijri for dates `>= 2077-11-16` so
    // `64970` yields `01 محرم 1501` matching Excel 16.
    if (gy, gm, gd) <= (2077, 11, 15) {
        if let Some(ymd) =
            crate::win_locale::query_windows_alt_calendar_ymd(0x0401, gy, gm, gd, sun0)
        {
            return Ok(ymd);
        }
    }
    serial_to_hijri_kuwaiti(day_int, date_1904)
}

fn resolve_gregorian_weekday_for_lcid(raw_lcid: Option<u32>, sun0: usize, abbr: bool) -> String {
    if let Some(raw) = raw_lcid {
        let lang_id = raw & 0xFFFF;
        if !matches!(lang_id, 0 | 0x0001 | 0x0400 | 0x0409 | 0xF400 | 0xF800) {
            if let Some(s) = crate::win_locale::query_windows_locale_weekday(lang_id, sun0, abbr) {
                return s;
            }
        }
    }
    if abbr {
        WEEKDAY_ABBR[sun0].to_string()
    } else {
        WEEKDAY_FULL[sun0].to_string()
    }
}

fn resolve_gregorian_month_for_lcid(raw_lcid: Option<u32>, m_idx: usize, count: usize) -> String {
    if let Some(raw) = raw_lcid {
        let lang_id = raw & 0xFFFF;
        if !matches!(lang_id, 0 | 0x0001 | 0x0400 | 0x0409 | 0xF400 | 0xF800) {
            let abbr = count == 3;
            if let Some(s) = crate::win_locale::query_windows_locale_month(lang_id, m_idx, abbr) {
                if count == 5 {
                    return s.chars().next().map(|c| c.to_string()).unwrap_or_default();
                }
                return s;
            }
        }
    }
    if count == 3 {
        MONTH_ABBR[m_idx].to_string()
    } else if count == 5 {
        MONTH_ABBR[m_idx][..1].to_string()
    } else {
        MONTH_FULL[m_idx].to_string()
    }
}

fn resolve_hijri_weekday_for_lcid(
    raw_lcid: u32,
    sun0: usize,
    abbr: bool,
    is_umalqura: bool,
) -> String {
    let lang_id = raw_lcid & 0xFFFF;
    let primary = lang_id & 0x03FF;
    if is_umalqura {
        // P56-T08, P59-T04C, P60-T03 & P61-T03 (`EXCEL.EXE 20468` `0x00bf2b28`, `0x004584b1`,
        // `0x00458448`, `ev_8b1812da18cee89084ac7a17b3e46a6c771e254b9df76c486aedea27adb268ee`,
        // `ev_51fb3de31d6f32092c1aad851a5a4c0848b1e6c3fc4dc8b6ddcd9453b34f3960`,
        // `ev_c7134d93fa1cdee513b6b0d8acc852bd58b0f59ce0abf84b3bb47ce501f2eb25`):
        // `CAL_UMALQURA` emits French ONLY for `0x000C`/`0x040C`, Persian for `0x29`/`0x92`,
        // Arabic for `is_umalqura_arabic_lcid` (`ar-*`, Pashto `0x63`, Dari `0x8C`, etc.),
        // and English transliteration for all other LCIDs (including `0x080C`/`0x0C0C`/`0x100C`).
        if matches!(lang_id, 0x000C | 0x040C) {
            return UMALQURA_WEEKDAYS_FR[sun0].to_string();
        }
        if matches!(primary, 0x29 | 0x92) {
            return UMALQURA_WEEKDAYS_FA[sun0].to_string();
        }
        if is_umalqura_arabic_lcid(lang_id) {
            return HIJRI_WEEKDAYS_AR[sun0].to_string();
        }
        return HIJRI_WEEKDAYS_EN[sun0].to_string();
    }
    if primary == 0x01 || is_hijri_arabic_fallback_lcid(lang_id) {
        HIJRI_WEEKDAYS_AR[sun0].to_string()
    } else if let Some(s) = crate::win_locale::query_windows_hijri_weekday(lang_id, sun0, abbr) {
        // P61-T03: Query Win32 `CAL_HIJRI` `CAL_SDAYNAME1..7` / `CAL_SABBREVDAYNAME1..7` first
        // (with MSO overrides for `id-ID` `Mgg`/`Minggu` and `yo-NG` full weekdays), naturally
        // matching `ps-AF`, `prs-AF`, `ku-Arab-IQ`, `ms-MY`, `fr-MA` (`0x380C`), etc.
        s
    } else if primary == 0x0C {
        crate::win_locale::query_windows_locale_weekday(lang_id, sun0, abbr)
            .unwrap_or_else(|| HIJRI_WEEKDAYS_EN[sun0].to_string())
    } else {
        HIJRI_WEEKDAYS_EN[sun0].to_string()
    }
}

#[inline]
fn hijri_kuwaiti_is_leap(year: i64) -> bool {
    ((11 * year + 15).rem_euclid(30)) < 11
}

/// Converts an Excel integer date serial to Kuwaiti Hijri `(year, month, day)`.
/// Mirrors `EXCEL.EXE 0x00dd859b` (`ev_b04bb569733a264cfa923441e79271d1412f4fd660e5fd559a0b37e414a107e8`):
/// - Rejects fictional 1900 leap day (`serial == 60` in 1900 epoch -> `#VALUE!`).
/// - Clamps 1900 serial `0` (`1900-01-00`) to `1900-01-01` (`1317-08-29`).
/// - Uses epoch JDN `1_948_439`, 30-year cycle = `10_631` days, leap years `((11*y + 15) % 30) < 11`.
fn serial_to_hijri_kuwaiti(day_int: i64, date_1904: bool) -> Result<(i32, u32, u32), FormatError> {
    if !date_1904 && day_int == 60 {
        return Err(FormatError::OutOfRangeDate);
    }
    let (gy, gm, raw_gd) =
        serial_to_date(day_int, date_1904).map_err(|_| FormatError::OutOfRangeDate)?;
    let gd = if !date_1904 && day_int == 0 {
        1
    } else {
        raw_gd
    };
    let unix_days =
        days_from_civil_checked(i64::from(gy), gm, gd).map_err(|_| FormatError::OutOfRangeDate)?;
    let jdn = unix_days + 2_440_588;
    const HIJRI_EPOCH_JDN: i64 = 1_948_439;
    let n = jdn - HIJRI_EPOCH_JDN;
    if n < 0 {
        return Err(FormatError::OutOfRangeDate);
    }
    let cycles = n / 10_631;
    let mut rem = n % 10_631;
    let mut hy = cycles * 30 + 1;
    loop {
        let yd = if hijri_kuwaiti_is_leap(hy) { 355 } else { 354 };
        if rem < yd {
            break;
        }
        rem -= yd;
        hy += 1;
    }
    let is_leap = hijri_kuwaiti_is_leap(hy);
    let mut hm: u32 = 1;
    while hm <= 12 {
        let md: i64 = if hm % 2 == 1 || (hm == 12 && is_leap) {
            30
        } else {
            29
        };
        if rem < md {
            break;
        }
        rem -= md;
        hm += 1;
    }
    Ok((hy as i32, hm, (rem + 1) as u32))
}

// ============================================================================
// Pure Integer 1900 / 1904 Calendar Math
// ============================================================================

#[inline]
pub fn max_serial_for_epoch(date_1904: bool) -> i64 {
    if date_1904 {
        MAX_SERIAL_DATE - DATE_1904_OFFSET
    } else {
        MAX_SERIAL_DATE
    }
}

/// Converts a Gregorian `(year, month, day)` to days since `1970-01-01` (Hinnant).
fn days_from_civil_checked(y: i64, m: u32, d: u32) -> Result<i64, ExcelError> {
    let y = y
        .checked_sub(if m <= 2 { 1 } else { 0 })
        .ok_or(ExcelError::Num)?;
    let era = if y >= 0 {
        y
    } else {
        y.checked_sub(399).ok_or(ExcelError::Num)?
    } / 400;
    let yoe = y - era * 400;
    let m_adj = m as i64 + if m > 2 { -3 } else { 9 };
    let doy = (153 * m_adj + 2) / 5 + d as i64 - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era.checked_mul(146_097)
        .and_then(|days| days.checked_add(doe))
        .and_then(|days| days.checked_sub(719_468))
        .ok_or(ExcelError::Num)
}

/// Converts days since `1970-01-01` to Gregorian `(year, month, day)`.
fn civil_from_days(z: i64) -> (i32, u32, u32) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = mp + if mp < 10 { 3 } else { -9 };
    let year = y + if m <= 2 { 1 } else { 0 };
    (year as i32, m as u32, d as u32)
}

fn excel_is_leap_year(year: i32, date_1904: bool) -> bool {
    if !date_1904 && year == 1900 {
        true
    } else {
        (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0)
    }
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

/// Converts `(year, month, day)` with Excel rollover into 1900 or 1904 serial.
pub fn date_to_serial(year: i64, month: i64, day: i64, date_1904: bool) -> Result<i64, ExcelError> {
    let min_year = if date_1904 { 1904 } else { 1900 };
    if !(min_year..=9999).contains(&year) {
        return Err(ExcelError::Num);
    }
    let total_months = year
        .checked_mul(12)
        .and_then(|ym| month.checked_sub(1).and_then(|dm| ym.checked_add(dm)))
        .ok_or(ExcelError::Num)?;
    let norm_year = total_months.div_euclid(12);
    let norm_month = (total_months.rem_euclid(12) + 1) as u32;

    let base_1900_jan1 = days_from_civil_checked(1900, 1, 1)?;
    let month_start_1900 = if norm_year == 1900 && norm_month == 1 {
        1
    } else if norm_year == 1900 && norm_month == 2 {
        32
    } else {
        let civil = days_from_civil_checked(norm_year, norm_month, 1)?;
        let offset = if norm_year < 1900 { 1 } else { 2 };
        civil
            .checked_sub(base_1900_jan1)
            .and_then(|d| d.checked_add(offset))
            .ok_or(ExcelError::Num)?
    };

    let day_offset = day.checked_sub(1).ok_or(ExcelError::Num)?;
    let serial_1900 = month_start_1900
        .checked_add(day_offset)
        .ok_or(ExcelError::Num)?;

    let serial = if date_1904 {
        serial_1900
            .checked_sub(DATE_1904_OFFSET)
            .ok_or(ExcelError::Num)?
    } else {
        serial_1900
    };

    let max_serial = max_serial_for_epoch(date_1904);
    if !(0..=max_serial).contains(&serial) {
        Err(ExcelError::Num)
    } else {
        Ok(serial)
    }
}

/// Converts Excel 1900 or 1904 serial into `(year, month, day)`.
pub fn serial_to_date(serial: i64, date_1904: bool) -> Result<(i32, u32, u32), ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    if !(0..=max_serial).contains(&serial) {
        return Err(ExcelError::Num);
    }
    let serial_1900 = if date_1904 {
        serial + DATE_1904_OFFSET
    } else {
        serial
    };

    if serial_1900 == 0 {
        return Ok((1900, 1, 0));
    }
    if serial_1900 <= 31 {
        return Ok((1900, 1, serial_1900 as u32));
    }
    if serial_1900 <= 59 {
        return Ok((1900, 2, (serial_1900 - 31) as u32));
    }
    if serial_1900 == 60 {
        return Ok((1900, 2, 29));
    }
    let z = days_from_civil_checked(1900, 1, 1)? + serial_1900 - 2;
    Ok(civil_from_days(z))
}

pub fn serial_to_hms(serial: f64, date_1904: bool) -> Result<(u32, u32, u32), ExcelError> {
    let (_, _, _, hh, mm, ss) = serial_to_date_hms(serial, date_1904)?;
    Ok((hh, mm, ss))
}

/// Decodes an Excel serial date/time into `(year, month, day, hour, minute, second)`,
/// rolling midnight sub-second rounding (`86_400`s) forward into `day + 1`.
pub fn serial_to_date_hms(
    serial: f64,
    date_1904: bool,
) -> Result<(i32, u32, u32, u32, u32, u32), ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    if !serial.is_finite() || serial < 0.0 || serial >= (max_serial + 1) as f64 {
        return Err(ExcelError::Num);
    }
    let mut day_int = serial.floor() as i64;
    let frac = serial - (day_int as f64);
    let raw_secs = (frac * 86_400.0).round() as u32;
    let day_carry = (raw_secs / 86_400) as i64;
    let secs_in_day = raw_secs % 86_400;
    day_int += day_carry;
    if day_int > max_serial {
        return Err(ExcelError::Num);
    }
    let (year, month, day) = serial_to_date(day_int, date_1904)?;
    Ok((
        year,
        month,
        day,
        secs_in_day / 3600,
        (secs_in_day % 3600) / 60,
        secs_in_day % 60,
    ))
}

/// Returns `Sun=0 .. Sat=6` for an integer serial in 1900 or 1904 epoch.
pub fn weekday_sun0(serial: i64, date_1904: bool) -> Result<i64, ExcelError> {
    let max_serial = max_serial_for_epoch(date_1904);
    if !(0..=max_serial).contains(&serial) {
        return Err(ExcelError::Num);
    }
    let serial_1900 = if date_1904 {
        serial + DATE_1904_OFFSET
    } else {
        serial
    };
    Ok((serial_1900 + 6).rem_euclid(7))
}

pub fn today_serial(date_1904: bool) -> i64 {
    if let Some((y, m, d, _, _, _, _)) = crate::win_locale::query_windows_local_ymdhms() {
        if let Ok(serial) = date_to_serial(i64::from(y), i64::from(m), i64::from(d), date_1904) {
            return serial;
        }
    }
    let secs = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs() as i64)
        .unwrap_or(0);
    let epoch = if date_1904 {
        UNIX_EPOCH_EXCEL_SERIAL - DATE_1904_OFFSET
    } else {
        UNIX_EPOCH_EXCEL_SERIAL
    };
    epoch + secs / 86_400
}

pub fn now_serial(date_1904: bool) -> f64 {
    if let Some((y, m, d, h, min, s, ms)) = crate::win_locale::query_windows_local_ymdhms() {
        if let Ok(day_serial) = date_to_serial(i64::from(y), i64::from(m), i64::from(d), date_1904)
        {
            let secs_in_day = f64::from(h * 3600 + min * 60 + s) + f64::from(ms) / 1000.0;
            return (day_serial as f64) + secs_in_day / 86_400.0;
        }
    }
    let dur = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default();
    let total_secs = dur.as_secs() as f64 + (dur.subsec_nanos() as f64) / 1e9;
    let epoch = if date_1904 {
        UNIX_EPOCH_EXCEL_SERIAL - DATE_1904_OFFSET
    } else {
        UNIX_EPOCH_EXCEL_SERIAL
    };
    epoch as f64 + total_secs / 86_400.0
}

// ============================================================================
// ECMA-376 Formatter Evaluation
// ============================================================================

thread_local! {
    static CELL_AVAIL_PX: std::cell::Cell<Option<u32>> = const { std::cell::Cell::new(None) };
}

#[inline]
fn effective_avail_px(col_width_chars: usize) -> u32 {
    CELL_AVAIL_PX
        .with(std::cell::Cell::get)
        .unwrap_or_else(|| (col_width_chars as u32).saturating_mul(7))
}

enum RenderedPart {
    Text(String),
    Literal(String),
    Fill(u16),
}

pub fn eval_parsed_format(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    eval_parsed_format_with_general_subnormal(
        val,
        parsed,
        col_width_chars,
        date_1904,
        true,
        false,
        false,
    )
}

pub fn eval_parsed_format_display(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    eval_parsed_format_display_ex(val, parsed, col_width_chars, date_1904, col_width_chars > 0)
}

pub fn eval_parsed_format_display_ex(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    date_1904: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    eval_parsed_format_display_px(
        val,
        parsed,
        col_width_chars,
        None,
        date_1904,
        overflow_hash_fill,
    )
}

pub fn eval_parsed_format_display_px(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    col_avail_px: Option<u32>,
    date_1904: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    struct AvailPxGuard(Option<u32>);
    impl Drop for AvailPxGuard {
        fn drop(&mut self) {
            CELL_AVAIL_PX.with(|c| c.set(self.0));
        }
    }
    let prev = CELL_AVAIL_PX.with(|c| c.replace(col_avail_px));
    let _guard = AvailPxGuard(prev);
    eval_parsed_format_with_general_subnormal(
        val,
        parsed,
        col_width_chars,
        date_1904,
        true,
        true,
        overflow_hash_fill,
    )
}

pub(crate) fn eval_parsed_format_text_fn(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    eval_parsed_format_with_general_subnormal(
        val,
        parsed,
        col_width_chars,
        date_1904,
        false,
        false,
        false,
    )
}

fn eval_parsed_format_with_general_subnormal(
    val: &CellValue,
    parsed: &ParsedFormat,
    col_width_chars: usize,
    date_1904: bool,
    allow_neg_subnormal_general_zero: bool,
    hash_fill_invalid_dates: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    match val {
        CellValue::Empty => Ok(FormattedDisplay {
            text: String::new(),
            color_rgb: None,
        }),
        CellValue::Bool(b) => {
            let s = if *b { "TRUE" } else { "FALSE" };
            // P28-T21: When a 4th section is present, Excel ALWAYS formats booleans through it
            // (including literal-only `"X"` or empty `""` 4th sections).
            if parsed.sections.len() >= 4 {
                eval_text_section(s, &parsed.sections[3], col_width_chars)
            } else if let Some(sec) = parsed
                .sections
                .iter()
                .rev()
                .find(|sec| sec.tokens.iter().any(|t| matches!(t, FormatToken::TextAt)))
            {
                eval_text_section(s, sec, col_width_chars)
            } else {
                Ok(FormattedDisplay {
                    text: s.to_string(),
                    color_rgb: None,
                })
            }
        }
        CellValue::Error(e) => Ok(FormattedDisplay {
            text: e.as_str().to_string(),
            color_rgb: None,
        }),
        CellValue::Text(s) => format_text_cell(s, &parsed.sections, col_width_chars),
        CellValue::Number(n) => {
            if !n.is_finite() {
                return Err(FormatError::InvalidValue);
            }
            let num = if *n == 0.0 { 0.0 } else { *n };
            format_number_cell(
                num,
                &parsed.sections,
                col_width_chars,
                date_1904,
                allow_neg_subnormal_general_zero,
                hash_fill_invalid_dates,
                overflow_hash_fill,
            )
        }
    }
}

#[derive(Copy, Clone, PartialEq, Eq)]
enum DbNumLocale {
    Ja,
    ZhHans,
    ZhHant,
    Ko,
}

fn resolve_dbnum_locale(locale_id: Option<u32>) -> Option<DbNumLocale> {
    let lang_id = locale_id? & 0xFFFF;
    match lang_id & 0x03FF {
        0x0011 => Some(DbNumLocale::Ja),
        0x0004 => {
            if matches!(lang_id, 0x0004 | 0x0804 | 0x1004 | 0x7804) {
                Some(DbNumLocale::ZhHans)
            } else {
                Some(DbNumLocale::ZhHant)
            }
        }
        0x0012 => Some(DbNumLocale::Ko),
        _ => None,
    }
}

/// P65-T02 & P65-T09: Resolves the effective CJK/Hangul `(dbnum, locale)` mode, giving explicit
/// non-zero 7-bit numeral-system prefixes (`nn7 = (locale_id >> 24) & 0x7F`) precedence over
/// `[DBNum*]` (`0x1B..=0x26` dispatch JA/ZH-CN/ZH-TW/KO DBNum 1..3 on ANY LCID, `0x27` dispatches
/// Korean Hangul `db = 4`, and all other non-zero `nn7` suppress `[DBNum*]`).
fn resolve_effective_dbnum(dbnum: Option<u8>, locale_id: Option<u32>) -> Option<(u8, DbNumLocale)> {
    let nn7 = locale_id.map(|id| ((id >> 24) & 0x7F) as u8).unwrap_or(0);
    if nn7 != 0 {
        return match nn7 {
            0x1B..=0x1D => Some((nn7 - 0x1A, DbNumLocale::Ja)),
            0x1E..=0x20 => Some((nn7 - 0x1D, DbNumLocale::ZhHans)),
            0x21..=0x23 => Some((nn7 - 0x20, DbNumLocale::ZhHant)),
            0x24..=0x26 => Some((nn7 - 0x23, DbNumLocale::Ko)),
            0x27 => Some((4, DbNumLocale::Ko)),
            _ => None,
        };
    }
    let db = dbnum?;
    if !(1..=3).contains(&db) {
        return None;
    }
    Some((db, resolve_dbnum_locale(locale_id)?))
}

fn dbnum_digit_table(dbnum: u8, loc: DbNumLocale) -> Option<&'static [char; 10]> {
    const JA_1: [char; 10] = ['〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    const ZH_1: [char; 10] = ['○', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    const KO_1: [char; 10] = [
        '\u{FF10}', '一', '二', '三', '四', '五', '\u{F9D1}', '七', '八', '九',
    ];
    const JA_2: [char; 10] = ['〇', '壱', '弐', '参', '四', '伍', '六', '七', '八', '九'];
    const ZHS_2: [char; 10] = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
    const ZHT_2: [char; 10] = ['零', '壹', '貳', '參', '肆', '伍', '陸', '柒', '捌', '玖'];
    const KO_2: [char; 10] = [
        '\u{F9B2}', '壹', '貳', '\u{F96B}', '四', '伍', '\u{F9D1}', '七', '八', '九',
    ];
    const FULLWIDTH_3: [char; 10] = [
        '\u{FF10}', '\u{FF11}', '\u{FF12}', '\u{FF13}', '\u{FF14}', '\u{FF15}', '\u{FF16}',
        '\u{FF17}', '\u{FF18}', '\u{FF19}',
    ];
    const KO_HANGUL_4: [char; 10] = ['영', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'];
    match dbnum {
        1 => Some(match loc {
            DbNumLocale::Ja => &JA_1,
            DbNumLocale::ZhHans | DbNumLocale::ZhHant => &ZH_1,
            DbNumLocale::Ko => &KO_1,
        }),
        2 => Some(match loc {
            DbNumLocale::Ja => &JA_2,
            DbNumLocale::ZhHans => &ZHS_2,
            DbNumLocale::ZhHant => &ZHT_2,
            DbNumLocale::Ko => &KO_2,
        }),
        3 => Some(&FULLWIDTH_3),
        4 if loc == DbNumLocale::Ko => Some(&KO_HANGUL_4),
        _ => None,
    }
}

fn apply_dbnum_digit_substitution_resolved(s: &str, db: u8, loc: DbNumLocale) -> String {
    let Some(tbl) = dbnum_digit_table(db, loc) else {
        return s.to_string();
    };
    let mut out = String::with_capacity(s.len() * 3);
    for ch in s.chars() {
        if ch.is_ascii_digit() {
            out.push(tbl[(ch as u8 - b'0') as usize]);
        } else {
            out.push(ch);
        }
    }
    out
}

fn format_dbnum_u64_positional(
    val: u64,
    dbnum: u8,
    loc: DbNumLocale,
    omit_one_override: Option<bool>,
) -> String {
    let Some(tbl) = dbnum_digit_table(dbnum, loc) else {
        return val.to_string();
    };
    if val == 0 {
        return tbl[0].to_string();
    }
    let (u_ten, u_hun, u_thou) = match (dbnum, loc) {
        (2, DbNumLocale::Ja) => ('拾', '百', '阡'),
        (2, DbNumLocale::ZhHans | DbNumLocale::ZhHant) => ('拾', '佰', '仟'),
        (2, DbNumLocale::Ko) => ('\u{F973}', '百', '阡'),
        (4, DbNumLocale::Ko) => ('십', '백', '천'),
        _ => ('十', '百', '千'),
    };
    let big_units: [char; 4] = match (dbnum, loc) {
        (_, DbNumLocale::ZhHans) => ['\0', '万', '亿', '兆'],
        (_, DbNumLocale::ZhHant) => ['\0', '萬', '億', '兆'],
        (2, DbNumLocale::Ja | DbNumLocale::Ko) => ['\0', '萬', '億', '兆'],
        (4, DbNumLocale::Ko) => ['\0', '만', '억', '조'],
        _ => ['\0', '万', '億', '兆'],
    };
    let omit_one = omit_one_override.unwrap_or(matches!(
        (dbnum, loc),
        (1 | 3, DbNumLocale::Ja) | (3, DbNumLocale::Ko)
    ));
    let insert_zero = matches!(loc, DbNumLocale::ZhHans | DbNumLocale::ZhHant);

    let mut groups = [0u16; 5];
    let mut g_count = 0usize;
    let mut rem = val;
    while rem > 0 && g_count < 5 {
        groups[g_count] = (rem % 10_000) as u16;
        rem /= 10_000;
        g_count += 1;
    }

    let mut out = String::new();
    let mut emitted_any = false;
    let mut pending_zero = false;
    for gi in (0..g_count).rev() {
        let g = groups[gi];
        if g == 0 {
            continue;
        }
        let digits = [
            ((g / 1000) % 10) as usize,
            ((g / 100) % 10) as usize,
            ((g / 10) % 10) as usize,
            (g % 10) as usize,
        ];
        let small_units = [u_thou, u_hun, u_ten, '\0'];
        for (pos, &d) in digits.iter().enumerate() {
            if d == 0 {
                if emitted_any {
                    pending_zero = true;
                }
                continue;
            }
            if insert_zero && pending_zero {
                out.push(tbl[0]);
            }
            pending_zero = false;
            let u = small_units[pos];
            if !(d == 1 && u != '\0' && omit_one) {
                out.push(tbl[d]);
            }
            if u != '\0' {
                out.push(u);
            }
            emitted_any = true;
        }
        if gi > 0 && gi < big_units.len() {
            out.push(big_units[gi]);
        }
        // P65-T07: Reset `pending_zero` at each 4-digit group boundary so Chinese inserts a single
        // zero before a lower group iff its thousands digit is `0` (`603125 -> 六十万三千一百二十五`,
        // `600125 -> 六十万○一百二十五`, `100001000 -> 一亿一千`).
        pending_zero = false;
    }
    out
}

fn apply_dbnum_general_str(raw: &str, db: u8, loc: DbNumLocale) -> String {
    if raw.contains('E') || raw.contains('e') {
        return apply_dbnum_digit_substitution_resolved(raw, db, loc);
    }
    let (neg, body) = match raw.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, raw),
    };
    let (int_str, frac_opt) = match body.split_once('.') {
        Some((i, f)) => (i, Some(f)),
        None => (body, None),
    };
    let Ok(int_val) = int_str.parse::<u64>() else {
        return apply_dbnum_digit_substitution_resolved(raw, db, loc);
    };
    let mut out = String::new();
    if neg {
        out.push('-');
    }
    out.push_str(&format_dbnum_u64_positional(int_val, db, loc, None));
    if let Some(frac_str) = frac_opt {
        out.push('.');
        out.push_str(&apply_dbnum_digit_substitution_resolved(frac_str, db, loc));
    }
    out
}

/// P65-T07 & P65-T02: Formats `n` for `[DBNum1..3]General` and `[$-1B..27]General`.
/// - Korean Hangul (`db == 4`, `[$-27]`) uses Excel's standard 11-char `General` scientific
///   threshold (`>= 1E+11` -> `일E+일일`).
/// - CJK `DBNum1..3` bypasses the 11-char scientific cutoff: `10^12..10^16-1` formats positionally
///   with `兆`, `>= 10^16` formats the `兆` quotient digit-by-digit + `兆`, and small decimals
///   (`1E-10` -> `〇.〇〇〇〇〇〇〇〇〇一`) stay fixed-point.
fn format_dbnum_general_f64(
    n: f64,
    db: u8,
    loc: DbNumLocale,
    from_dbnum_tag: bool,
    has_nn7: bool,
) -> String {
    let Some(tbl) = dbnum_digit_table(db, loc) else {
        return format_general_number(n);
    };
    if !n.is_finite() {
        return n.to_string();
    }
    // P67-T03: Preserve `'-'` on negative non-zero subnormals (`0 - POWER(0.5, 1055.25)` -> `"-〇"`,
    // `"-○"`, `"-０"`, `"-零"`, `"-영"`), while exact `0.0` / `-0.0` emits unsigned zero.
    if n == 0.0 || n.abs() < f64::MIN_POSITIVE {
        return if n < 0.0 {
            format!("-{}", tbl[0])
        } else {
            tbl[0].to_string()
        };
    }
    // P67-T04 & P68-T03: Explicit `nn7` numeral prefixes (`[$-1B..27]` / `[$-9B..A7]`) WITHOUT
    // a `[DBNum1..3]` tag use Excel's standard 11-char scientific `General` formatter followed by
    // digit substitution (`1E+18` -> `一E+一八`, `1E+255` -> `一E+二五五`). When a `[DBNum1..3]`
    // tag IS present — including `[DBNum1][$-27000409]General` (Hangul `db == 4`) — Excel runs
    // positional fixed-point expansion up to unsigned 255 chars (using `'조'` for Hangul `db == 4`).
    if !from_dbnum_tag {
        let raw = format_general_number(n);
        return apply_dbnum_general_str(&raw, db, loc);
    }
    let neg = n < 0.0;
    let abs_n = n.abs();
    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return if neg {
            format!("-{}", tbl[0])
        } else {
            tbl[0].to_string()
        };
    };
    let mut trim_len = 15usize;
    while trim_len > 1 && digits[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    let mut out = String::new();
    if neg {
        out.push('-');
    }
    if dec_exp <= 0 {
        let lead_zeros = (-dec_exp) as usize;
        // P66-T06A & P67-T04: Excel's CJK `[DBNum1..3]General` switches back to standard scientific
        // `General` when the unsigned fixed-point expansion `0.` + `lead_zeros` + `trim_len`
        // exceeds 255 characters; if an explicit `nn7` prefix is also present (`[DBNum1][$-1E...]`),
        // digit substitution still runs on the scientific fallback.
        if 2usize.saturating_add(lead_zeros).saturating_add(trim_len) > 255 {
            let raw = format_general_full_scientific(neg, abs_n);
            return if has_nn7 {
                apply_dbnum_general_str(&raw, db, loc)
            } else {
                raw
            };
        }
        out.push(tbl[0]);
        out.push('.');
        for _ in 0..lead_zeros {
            out.push(tbl[0]);
        }
        for &d in &digits[..trim_len] {
            out.push(tbl[d as usize]);
        }
        return out;
    }
    let int_len = dec_exp as usize;
    // P66-T06A & P67-T04: Numbers with `int_len > 255` (`>= 1E+255`) fall back to standard
    // scientific `General` (with `nn7` digit substitution if an explicit `nn7` prefix is set).
    if int_len > 255 {
        let raw = format_general_full_scientific(neg, abs_n);
        return if has_nn7 {
            apply_dbnum_general_str(&raw, db, loc)
        } else {
            raw
        };
    }
    if int_len <= 16 {
        let mut int_val = 0u64;
        for i in 0..int_len {
            let d = digits.get(i).copied().unwrap_or(0);
            int_val = int_val.saturating_mul(10).saturating_add(u64::from(d));
        }
        out.push_str(&format_dbnum_u64_positional(int_val, db, loc, None));
        if trim_len > int_len {
            out.push('.');
            for &d in &digits[int_len..trim_len] {
                out.push(tbl[d as usize]);
            }
        }
        return out;
    }
    let q_len = int_len - 12;
    for i in 0..q_len {
        let d = digits.get(i).copied().unwrap_or(0);
        out.push(tbl[d as usize]);
    }
    out.push(if db == 4 && loc == DbNumLocale::Ko {
        '조'
    } else {
        '兆'
    });
    let mut low12 = 0u64;
    for i in q_len..int_len {
        let d = digits.get(i).copied().unwrap_or(0);
        low12 = low12.saturating_mul(10).saturating_add(u64::from(d));
    }
    if low12 > 0 {
        if matches!(loc, DbNumLocale::ZhHans | DbNumLocale::ZhHant) && low12 < 100_000_000_000 {
            out.push(tbl[0]);
        }
        out.push_str(&format_dbnum_u64_positional(low12, db, loc, None));
    }
    out
}

/// P68-T03 & P69-T03: Fixed-point ASCII decimal expansion used by Excel 16 when a `[DBNum1..3]General`
/// or bare `[DBNum4]General` section has no active CJK script (`[DBNum1][$-01000411]General`,
/// `[DBNum4]General`, `[DBNum1][$-02000401]General`): unsigned expansions up to 255 characters stay
/// fixed-point (`2E+12` -> `"2000000000000"`, `2E+254` -> 255 chars, `-2E+254` -> 256 chars caught
/// by the 255-char cap, `2E-253` -> 255 chars), while larger/smaller magnitudes fall back to standard
/// `General` scientific notation. When `preserve_neg_subnormal_zero` is set (`nn7` native digit
/// substitution `0x02..=0x13`), negative non-zero subnormals emit `"-0"` (mapped to `"-٠"`, etc.).
fn format_dbnum_ascii_fixed_general_f64(n: f64, preserve_neg_subnormal_zero: bool) -> String {
    if !n.is_finite() {
        return n.to_string();
    }
    if n == 0.0 || n.abs() < f64::MIN_POSITIVE {
        return if preserve_neg_subnormal_zero && n < 0.0 {
            "-0".to_string()
        } else {
            "0".to_string()
        };
    }
    let neg = n < 0.0;
    let abs_n = n.abs();
    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return "0".to_string();
    };
    let mut trim_len = 15usize;
    while trim_len > 1 && digits[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    let mut out = String::new();
    if neg {
        out.push('-');
    }
    if dec_exp <= 0 {
        let lead_zeros = (-dec_exp) as usize;
        if 2usize.saturating_add(lead_zeros).saturating_add(trim_len) > 255 {
            return format_general_full_scientific(neg, abs_n);
        }
        out.push_str("0.");
        for _ in 0..lead_zeros {
            out.push('0');
        }
        for &d in &digits[..trim_len] {
            out.push((b'0' + d) as char);
        }
        return out;
    }
    let int_len = dec_exp as usize;
    if int_len > 255 {
        return format_general_full_scientific(neg, abs_n);
    }
    for i in 0..int_len {
        let d = digits.get(i).copied().unwrap_or(0);
        out.push((b'0' + d) as char);
    }
    if trim_len > int_len {
        out.push('.');
        for &d in &digits[int_len..trim_len] {
            out.push((b'0' + d) as char);
        }
    }
    out
}

fn format_dbnum_datetime_two_digit(
    val: u64,
    dbnum: Option<u8>,
    locale_id: Option<u32>,
) -> Option<String> {
    let (db, loc) = resolve_effective_dbnum(dbnum, locale_id)?;
    if matches!(db, 1 | 2 | 4) && val >= 10 {
        // P66-T06B: Both `[DBNum1]` (`db == 1`) and Korean Hangul `[$-27]`/`[$-A7]` (`db == 4`)
        // omit the leading `1` before `10` in DateTime `yy`/`dd` (`10 -> 십`, `12 -> 십이`).
        let omit_one = matches!(db, 1 | 4);
        Some(format_dbnum_u64_positional(val, db, loc, Some(omit_one)))
    } else {
        None
    }
}

fn format_dbnum_elapsed(val: u64, dbnum: Option<u8>, locale_id: Option<u32>) -> Option<String> {
    let (db, loc) = resolve_effective_dbnum(dbnum, locale_id)?;
    if matches!(db, 1..=4) && val >= 10 {
        // P66-T06C: Elapsed `[h]`/`[m]`/`[s]` uses the exact same default `(dbnum, loc)` leading-one
        // rule as `General` (`(1|3, Ja) | (3, Ko)` omit; `ZhHans`/`ZhHant`/`(1|4, Ko)` keep `一`/`１`/`일`).
        Some(format_dbnum_u64_positional(val, db, loc, None))
    } else {
        None
    }
}

fn finalize_parts(
    parts: Vec<RenderedPart>,
    col_width_chars: usize,
    locale_id: Option<u32>,
    dbnum: Option<u8>,
) -> String {
    let eff_dbnum = resolve_effective_dbnum(dbnum, locale_id);
    let apply_native = eff_dbnum.is_none()
        && locale_id.is_some_and(|id| (0x02..=0x13).contains(&((id >> 24) & 0x7F)));
    // P57-T08D (`EXCEL.EXE 20468` `*<ch>` repeat-char fill), P64-T07 (`[DBNum1..3]`) & P65-T02:
    // Compute rendered base text (with native / DBNum digits applied to `RenderedPart::Text` only)
    // first, then expand ONLY the last `RenderedPart::Fill(ch)` using the Calibri 11pt pixel budget
    // `floor((col_width_chars * 7 - base_px) / fill_ch_px)` (0 when `col_width_chars == 0`).
    let last_fill_pos = parts
        .iter()
        .rposition(|p| matches!(p, RenderedPart::Fill(_)));

    let mut rendered_chunks: Vec<(usize, String)> = Vec::with_capacity(parts.len());
    let mut base_text = String::new();
    for (idx, part) in parts.iter().enumerate() {
        match part {
            RenderedPart::Text(s) => {
                let txt = if let Some((db, loc)) = eff_dbnum {
                    apply_dbnum_digit_substitution_resolved(s, db, loc)
                } else if apply_native {
                    apply_native_digit_substitution(s, locale_id)
                } else {
                    s.clone()
                };
                base_text.push_str(&txt);
                rendered_chunks.push((idx, txt));
            }
            // P56-T05 & P64-T07: Quoted (`"ID90:"`) and backslash-escaped (`\9\0`) format literals
            // NEVER undergo `[$-NNCCLLLL]` native-digit or `[DBNum1..3]` substitution.
            RenderedPart::Literal(s) => {
                base_text.push_str(s);
                rendered_chunks.push((idx, s.clone()));
            }
            RenderedPart::Fill(_) => {}
        }
    }

    let avail_px_eff = effective_avail_px(col_width_chars);
    let has_any_0xd840_fill = parts
        .iter()
        .any(|p| matches!(p, RenderedPart::Fill(0xD835 | 0xD83C..=0xD87F)));
    let fill_repeat: Option<(usize, String, usize)> = if avail_px_eff > 0 {
        last_fill_pos.and_then(|pos| {
            let RenderedPart::Fill(u) = parts[pos] else {
                return None;
            };
            let raw_base_px = crate::win_locale::measure_calibri11_text_px(&base_text)
                .unwrap_or_else(|| (base_text.chars().count() as u32).saturating_mul(7));
            let fill_str = crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[u]);
            if matches!(u, 0xD801 | 0xD835) {
                // P99-T09, P100-T01 & P101-T02: Only the ACTIVE (last) `FillRepeat` token controls
                // Deseret (`0xD801`) / Math Alphanum (`0xD835`) overflow, so multi-fill formats like
                // `*𝐁0*x` / `*𐐀*a0` expand `*x` / `*a` normally.
                if u == 0xD835 {
                    // P105-T01: Universal metric-driven Math Alphanum (`U+1D400..=U+1D7FF`) rule
                    // measured live against Excel 16 (`0` hardcoded widths or value strings).
                    // Same `step = pair_px - 8` law as Emoji (`0xD83C..=0xD83F`):
                    //   - For `pair_px <= 8` (e.g. `𝜀` `ppx=7`): exact-fit `paired_px == avail` -> 1,
                    //     `paired_px <= avail` -> 0 (lone low surrogate), else overflow.
                    //   - For `pair_px > 8` (`𝐴`/`𝑨`=10, `𝔻`/`𝕬`=12, `𝒜`=13, `𝓐`=14):
                    //     `step = pair_px - 8`, `k = (avail - raw_base_px) / step`, overflow when
                    //     `actual = (k==0 ? raw_base_px : paired_px + (k-1)*8) > avail`.
                    //   - In multi-fill (`*<prev>*<math>`): Excel drops a non-math `prev` fill (`.`)
                    //     from the base calculation while keeping `8px` for a prior `0xD835` lone
                    //     low surrogate.
                    let next_low = parts[pos + 1..]
                        .iter()
                        .find_map(|p| match p {
                            RenderedPart::Text(s) | RenderedPart::Literal(s) if !s.is_empty() => {
                                crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s)
                                    .first()
                                    .copied()
                            }
                            _ => None,
                        })
                        .filter(|cu| (0xDC00..=0xDFFF).contains(cu));
                    if let (Some(low), Some(ppx)) = (
                        next_low,
                        next_low.and_then(|low| {
                            let pair =
                                crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[
                                    u, low,
                                ]);
                            crate::win_locale::measure_calibri11_text_px(&pair)
                        }),
                    ) {
                        let prev_fill_u = parts[..pos].iter().rev().find_map(|p| match p {
                            RenderedPart::Fill(pf) => Some(*pf),
                            _ => None,
                        });
                        // Compute `rest_px`: all rendered text excluding the active low surrogate
                        // and (for multi-fill with non-math prev fill like `*.*𝓐0`) excluding the
                        // preceding fill's literal placeholder.
                        let mut rest_u16: Vec<u16> = Vec::with_capacity(base_text.len());
                        let mut skipped_low = false;
                        for part in &parts[..pos] {
                            if let RenderedPart::Text(t) | RenderedPart::Literal(t) = part {
                                let cus =
                                    crate::formula::excel_formula_xll_calc::excel_str_to_utf16(t);
                                for cu in cus {
                                    // Drop lone placeholder of a preceding non-math fill (`*.*𝓐0`),
                                    // never value digits/dots in `RenderedPart::Text`.
                                    if matches!(part, RenderedPart::Literal(_))
                                        && prev_fill_u.is_some_and(|pf| pf != 0xD835 && pf == cu)
                                    {
                                        continue;
                                    }
                                    rest_u16.push(cu);
                                }
                            }
                        }
                        for part in &parts[pos + 1..] {
                            if let RenderedPart::Text(t) | RenderedPart::Literal(t) = part {
                                for cu in
                                    crate::formula::excel_formula_xll_calc::excel_str_to_utf16(t)
                                {
                                    if !skipped_low && cu == low {
                                        skipped_low = true;
                                        continue;
                                    }
                                    rest_u16.push(cu);
                                }
                            }
                        }
                        let rest_s =
                            crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&rest_u16);
                        let rest_px = if rest_s.is_empty() {
                            0
                        } else {
                            let mut acc = 0u32;
                            for cu in &rest_u16 {
                                if (0xDC00..=0xDFFF).contains(cu) {
                                    acc = acc.saturating_add(8);
                                } else {
                                    let ch_s =
                                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(
                                            &[*cu],
                                        );
                                    acc = acc.saturating_add(
                                        crate::win_locale::measure_calibri11_text_px(&ch_s)
                                            .unwrap_or(7),
                                    );
                                }
                            }
                            let _ = rest_s;
                            acc
                        };
                        let raw_px = rest_px.saturating_add(8);
                        let paired_px = rest_px.saturating_add(ppx);
                        if ppx <= 8 {
                            if raw_px > avail_px_eff {
                                if (base_text.contains(':') || base_text.ends_with('/'))
                                    && paired_px <= avail_px_eff
                                {
                                    return Some((pos, fill_str, 1));
                                }
                                return Some((pos, String::new(), usize::MAX));
                            }
                            return Some((pos, fill_str, usize::from(paired_px == avail_px_eff)));
                        }
                        let step = ppx.saturating_sub(8).max(1);
                        if raw_px > avail_px_eff {
                            return Some((pos, String::new(), usize::MAX));
                        }
                        let k = (avail_px_eff.saturating_sub(raw_px) / step) as usize;
                        let actual_px = if k == 0 {
                            raw_px
                        } else {
                            paired_px.saturating_add((k as u32 - 1).saturating_mul(8))
                        };
                        if actual_px > avail_px_eff {
                            return Some((pos, String::new(), usize::MAX));
                        }
                        return Some((pos, fill_str, k));
                    }
                    if raw_base_px > avail_px_eff {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    return Some((pos, fill_str, 0));
                }
                if raw_base_px != avail_px_eff {
                    return Some((pos, String::new(), usize::MAX));
                }
                return Some((pos, fill_str, 0));
            }
            if has_any_0xd840_fill && !(0xD840..=0xD87F).contains(&u) && raw_base_px > avail_px_eff
            {
                // P84-T03: Non-last `FillRepeat(0xD840..=0xD87F)` (e.g. `*𠁈*A0`, `*𠁈* 0`, `*𠁈*W0`) still
                // triggers `#`-fill overflow when the lone-surrogate base text exceeds `avail_px_eff`.
                return Some((pos, String::new(), usize::MAX));
            }
            if (0xD840..=0xD87F).contains(&u) {
                // P82-T02, P83-T03, P83-T04, P98-T04 & P101-T02: CJK SIP Plane 2 (`U+20000..=U+2FFFF`).
                // When paired low surrogate exists in `base_text`, Excel 16 estimates `raw_base_px + 7`
                // with 7px step and 8px actual lone high-surrogate width; when absent, straight 8px step.
                let has_paired_low = parts[pos + 1..]
                    .iter()
                    .find_map(|p| match p {
                        RenderedPart::Text(s) | RenderedPart::Literal(s) if !s.is_empty() => {
                            crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s)
                                .first()
                                .copied()
                        }
                        _ => None,
                    })
                    .is_some_and(|cu| (0xDC00..=0xDFFF).contains(&cu));
                if !has_paired_low {
                    if raw_base_px > avail_px_eff {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    let count = (avail_px_eff.saturating_sub(raw_base_px) / 8) as usize;
                    return Some((pos, fill_str, count));
                }
                let base_est_px = if base_text.starts_with("0:")
                    && base_text.ends_with('/')
                    && !base_text.contains(' ')
                {
                    if u == 0xD840 {
                        32u32
                    } else {
                        33u32
                    }
                } else {
                    raw_base_px.saturating_add(7)
                };
                if base_est_px > avail_px_eff {
                    return if raw_base_px > avail_px_eff {
                        Some((pos, String::new(), usize::MAX))
                    } else {
                        Some((pos, fill_str, 0))
                    };
                }
                let count = avail_px_eff.saturating_sub(base_est_px) / 7;
                if base_est_px.saturating_add(count.saturating_mul(8)) > avail_px_eff {
                    return Some((pos, String::new(), usize::MAX));
                }
                // Keep original SIP pair intact (`count` fills + 1 pair high surrogate).
                return Some((pos, fill_str, (count as usize).saturating_add(1)));
            }
            // P81-T01a, P82-T02 & P90-T09: Excel 16 double-line box-drawing `U+2550..=U+256C`: 11px step.
            if (0x2550..=0x256C).contains(&u) {
                if raw_base_px > avail_px_eff {
                    return Some((pos, String::new(), usize::MAX));
                }
                let count = (avail_px_eff.saturating_sub(raw_base_px) / 11) as usize;
                return Some((pos, fill_str, count));
            }
            // P101-T02: Emoji / Pictograph surrogate pairs (`0xD83C..=0xD83F`) — exact Excel 16
            // formula `step = pair_px - 8`, `total_hi = 1 + (avail_px - raw_base_px) / step`
            // (verified 68/68 across `U+1F300`, `U+1F31F`, `U+1F916`, `U+1F600` x widths `3..=20`).
            if (0xD83C..=0xD83F).contains(&u) {
                let next_low = parts[pos + 1..]
                    .iter()
                    .find_map(|p| match p {
                        RenderedPart::Text(s) | RenderedPart::Literal(s) if !s.is_empty() => {
                            crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s)
                                .first()
                                .copied()
                        }
                        _ => None,
                    })
                    .filter(|cu| (0xDC00..=0xDFFF).contains(cu));
                if let Some(low) = next_low {
                    let pair =
                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[u, low]);
                    let pair_px = crate::win_locale::measure_calibri11_text_px(&pair).unwrap_or(21);
                    let step = pair_px.saturating_sub(8).max(1);
                    if raw_base_px > avail_px_eff {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    let count = (avail_px_eff.saturating_sub(raw_base_px) / step) as usize;
                    if count > 0 && pair_px <= 15 {
                        let est = (avail_px_eff.saturating_sub(raw_base_px.saturating_add(7))
                            / step) as usize;
                        // Total rendered width: `est` fill copies + 1 paired surrogate (base already
                        // counts the low surrogate), so overflow if `raw_base_px + (est + 1) * 8 > avail`.
                        if raw_base_px
                            .saturating_add((est as u32).saturating_add(1).saturating_mul(8))
                            > avail_px_eff
                        {
                            return Some((pos, String::new(), usize::MAX));
                        }
                        return Some((pos, fill_str, est));
                    }
                    return Some((pos, fill_str, count));
                }
                if raw_base_px > avail_px_eff {
                    return Some((pos, String::new(), usize::MAX));
                }
                let count = (avail_px_eff.saturating_sub(raw_base_px) / 8) as usize;
                return Some((pos, fill_str, count));
            }
            // P104-T06: When filling with ASCII space (`0x20`) alongside a non-ASCII script run
            // (e.g. `*สา* 0` where Uniscribe shapes `'า'` + `' '` under the Thai fallback face at
            // `4px/space` instead of Calibri `3px`), measure the actual shaped space step.
            let ch_px = if u == 0x20 && !base_text.is_ascii() {
                let mut s1 = String::with_capacity(base_text.len() + 1);
                let mut s2 = String::with_capacity(base_text.len() + 2);
                for (pi, part) in parts.iter().enumerate() {
                    if pi == pos {
                        s1.push(' ');
                        s2.push_str("  ");
                    } else if let RenderedPart::Text(t) | RenderedPart::Literal(t) = part {
                        s1.push_str(t);
                        s2.push_str(t);
                    }
                }
                let p1 = crate::win_locale::measure_calibri11_text_px(&s1);
                let p2 = crate::win_locale::measure_calibri11_text_px(&s2);
                match (p1, p2) {
                    (Some(a), Some(b)) if b > a => b - a,
                    _ => crate::win_locale::measure_calibri11_text_px(&fill_str).unwrap_or(3),
                }
                .max(1)
            } else {
                crate::win_locale::measure_calibri11_text_px(&fill_str)
                    .unwrap_or(7)
                    .max(1)
            };
            // P104-T06: Universal metric-driven combining-mark `FillRepeat` rule (ZERO per-codepoint
            // hardcodes). Only trigger when the ACTIVE fill char `u` is itself in a combining-mark
            // script (`u >= 0x0590`), so multi-fill formats like `*สา* 0` expand the trailing space normally.
            let next_is_combining = u >= 0x0590
                && parts[pos + 1..]
                    .iter()
                    .find_map(|p| match p {
                        RenderedPart::Text(s) | RenderedPart::Literal(s) if !s.is_empty() => {
                            crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s)
                                .first()
                                .copied()
                        }
                        _ => None,
                    })
                    .is_some_and(|cu| {
                        matches!(
                            cu,
                            0x0591..=0x05C7
                                | 0x064B..=0x065F
                                | 0x0670
                                | 0x0900..=0x0903
                                | 0x093A..=0x094F
                                | 0x0E31
                                | 0x0E34..=0x0E3A
                                | 0x0E47..=0x0E4E
                        )
                    });
            if next_is_combining {
                let slack = avail_px_eff.saturating_sub(raw_base_px);
                let base_cal_px = crate::win_locale::measure_calibri_bmp_px(u)
                    .unwrap_or(ch_px)
                    .max(1);
                let comb_u16 = parts[pos + 1..].iter().find_map(|p| match p {
                    RenderedPart::Text(s) | RenderedPart::Literal(s) if !s.is_empty() => {
                        crate::formula::excel_formula_xll_calc::excel_str_to_utf16(s)
                            .first()
                            .copied()
                    }
                    _ => None,
                });
                let comb_cal_px = comb_u16
                    .and_then(crate::win_locale::measure_calibri_bmp_px)
                    .unwrap_or(0);
                let measure_filled = |k: usize| -> u32 {
                    let mut s = String::with_capacity(fill_str.len() * k + base_text.len());
                    let mut placed = false;
                    for (pi, part) in parts.iter().enumerate() {
                        if pi == pos {
                            for _ in 0..k {
                                s.push_str(&fill_str);
                            }
                            placed = true;
                        } else if let RenderedPart::Text(t) | RenderedPart::Literal(t) = part {
                            s.push_str(t);
                        }
                    }
                    if !placed {
                        return raw_base_px;
                    }
                    crate::win_locale::measure_calibri11_text_px(&s).unwrap_or(u32::MAX)
                };
                // Hebrew (`U+0590..=U+05FF`): marks with `comb_cal_px == 0` (`בּ`, `לָ`, `מֹ`)
                // fill normally by `base_cal_px`; marks with `comb_cal_px > 0` (`שׁ`, `שׂ`) fit
                // `k=1` on exact match `measure_filled(1) == avail_px_eff`, or `k=0` on exact
                // match `raw_base_px == avail_px_eff` (`*שׂ0` `v=-5` `w=3` -> `'-ׂ5'`).
                if (0x0590..=0x05FF).contains(&u) {
                    if comb_cal_px == 0 {
                        if raw_base_px > avail_px_eff {
                            return Some((pos, String::new(), usize::MAX));
                        }
                        return Some((pos, fill_str, (slack / base_cal_px) as usize));
                    }
                    if measure_filled(1) == avail_px_eff {
                        return Some((pos, fill_str, 1));
                    }
                    if raw_base_px == avail_px_eff {
                        return Some((pos, fill_str, 0));
                    }
                    return Some((pos, String::new(), usize::MAX));
                }
                // Arabic (`U+0600..=U+06FF`): universal Calibri base-glyph & shaped-width rule.
                if (0x0600..=0x06FF).contains(&u) {
                    let starts_with_arab_comb = base_text
                        .chars()
                        .next()
                        .is_some_and(|c| matches!(c as u32, 0x064B..=0x065F | 0x0670));
                    if starts_with_arab_comb {
                        if base_cal_px <= 8 {
                            if measure_filled(1) == avail_px_eff {
                                return Some((pos, fill_str, 1));
                            }
                            if raw_base_px > avail_px_eff {
                                return Some((pos, String::new(), usize::MAX));
                            }
                            return Some((pos, fill_str, 0));
                        }
                        if base_cal_px <= 10 {
                            if measure_filled(1) == avail_px_eff {
                                return Some((pos, fill_str, 1));
                            }
                            return Some((pos, String::new(), usize::MAX));
                        }
                        // Wide Arabic bases (`base_cal_px > 10`): `k=1` accepts `0..=2px` slack,
                        // `k=2|3` requires exact fit (except `base_cal_px >= 15` like `ص`/`ض`, which
                        // also allows `k=2|3` within `1px` and `k=1`/`k=0` within `5px`).
                        let w1 = measure_filled(1);
                        if w1 <= avail_px_eff && avail_px_eff.saturating_sub(w1) <= 2 {
                            return Some((pos, fill_str, 1));
                        }
                        if slack != base_cal_px && (base_cal_px >= 15 || raw_base_px >= 20) {
                            for k in [2usize, 3usize] {
                                let wk = measure_filled(k);
                                if wk == avail_px_eff
                                    || (base_cal_px >= 15
                                        && wk <= avail_px_eff
                                        && avail_px_eff.saturating_sub(wk) <= 1)
                                {
                                    return Some((pos, fill_str, k));
                                }
                            }
                        }
                        if base_cal_px >= 15 {
                            if w1 <= avail_px_eff && avail_px_eff.saturating_sub(w1) <= 5 {
                                return Some((pos, fill_str, 1));
                            }
                            if raw_base_px <= avail_px_eff && slack <= 5 {
                                return Some((pos, fill_str, 0));
                            }
                        } else if raw_base_px <= avail_px_eff && slack <= 2 {
                            return Some((pos, fill_str, 0));
                        }
                        return Some((pos, String::new(), usize::MAX));
                    }
                    if raw_base_px > avail_px_eff {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    // For `General:*<arab><comb>/` where base ends in `/`, Excel leaves `0` copies
                    // when `1` copy overflows `measure_filled(1)` or when `slack < base_cal_px`.
                    let count = (slack / base_cal_px) as usize;
                    if base_text.ends_with('/')
                        && base_text.starts_with('1')
                        && count > 0
                        && measure_filled(count) > avail_px_eff
                    {
                        if base_cal_px <= 6 {
                            return Some((pos, String::new(), usize::MAX));
                        }
                        return Some((pos, fill_str, 0));
                    }
                    return Some((pos, fill_str, count));
                }
                // Devanagari (`U+0900..=U+097F`) & Thai (`U+0E00..=U+0E7F`):
                // Universal shaped-width metric rule (zero per-codepoint hardcodes).
                // - When `w1 <= raw_base_px` (`ng_i`, `r_tri`, `w_than`, `ra_au`): exact-fit
                //   `w1 == avail_px_eff` emits `1`, otherwise `0` whenever `raw_base_px <= avail_px_eff`.
                // - For Thai with `w1 > raw_base_px` (`p2_tho`): exact-fit `w1 == avail_px_eff` -> `1`,
                //   `raw_base_px == avail_px_eff` -> `0`, else overflow.
                // - For Devanagari with `w1 > raw_base_px` (`si`, `ko`, `kaa`, `ki`, `kr`, `me`):
                //   `step = w1 - raw_base_px`, `cnt = (avail - raw_base) / step`, overflow when `cnt >= 2`.
                if (0x0900..=0x097F).contains(&u) || (0x0E00..=0x0E7F).contains(&u) {
                    let w1 = measure_filled(1);
                    let step = w1.saturating_sub(raw_base_px);
                    if step == 0 {
                        if w1 == avail_px_eff
                            || ((0x0E00..=0x0E7F).contains(&u)
                                && w1 <= avail_px_eff
                                && (raw_base_px > avail_px_eff
                                    || avail_px_eff.saturating_sub(w1) <= 1))
                        {
                            return Some((pos, fill_str, 1));
                        }
                        if raw_base_px <= avail_px_eff {
                            return Some((pos, fill_str, 0));
                        }
                        return Some((pos, String::new(), usize::MAX));
                    }
                    if raw_base_px > avail_px_eff {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    // P107-T05: For Devanagari `General:*<base><comb>/` at `w=7` (`raw_base_px = 48`,
                    // `avail = 49`, AutoFit `af(c) = 50 > 49`), Excel overflows to `#######`.
                    if (0x0900..=0x097F).contains(&u)
                        && base_text.ends_with('/')
                        && raw_base_px.saturating_add(2) > avail_px_eff
                    {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    let cnt = (avail_px_eff.saturating_sub(raw_base_px) / step) as usize;
                    if cnt >= 2 {
                        return Some((pos, String::new(), usize::MAX));
                    }
                    return Some((pos, fill_str, cnt));
                }
                if raw_base_px > avail_px_eff || slack > 7 {
                    return Some((pos, String::new(), usize::MAX));
                }
                return Some((pos, fill_str, 0));
            }
            let count = (avail_px_eff.saturating_sub(raw_base_px) / ch_px) as usize;
            Some((pos, fill_str, count))
        })
    } else {
        None
    };

    if let Some((_, _, usize::MAX)) = fill_repeat {
        return "#".repeat(col_width_chars);
    }

    let mut out = String::with_capacity(
        base_text.len() + fill_repeat.as_ref().map_or(0, |(_, s, n)| s.len() * n),
    );
    let mut chunk_iter = rendered_chunks.into_iter().peekable();
    for idx in 0..parts.len() {
        if let Some((fpos, ref fill_str, count)) = fill_repeat {
            if idx == fpos {
                for _ in 0..count {
                    out.push_str(fill_str);
                }
                continue;
            }
        }
        if let Some((cidx, _)) = chunk_iter.peek() {
            if *cidx == idx {
                if let Some((_, txt)) = chunk_iter.next() {
                    out.push_str(&txt);
                }
            }
        }
    }
    out
}

fn format_text_cell(
    s: &str,
    sections: &[FormatSection],
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    if sections.len() >= 4 {
        return eval_text_section(s, &sections[3], col_width_chars);
    }
    if sections.len() == 1 {
        let sec = &sections[0];
        if sec.tokens.iter().any(|t| matches!(t, FormatToken::TextAt)) {
            return eval_text_section(s, sec, col_width_chars);
        }
        // P90-T07: Single-section formats containing `General` without `@` (e.g. `General:`,
        // `:General`, `General,`, `,General`, `General"x",`, `General:.0m`, `General:.0[h]`)
        // ignore surrounding literals/punctuation for text inputs in Excel 16; 4th-section
        // `General` continues to route through `eval_text_section`.
        return Ok(FormattedDisplay {
            text: s.to_string(),
            color_rgb: sec.color_rgb,
        });
    }
    // P27-TXT-01: In 2- or 3-section formats, if the final section contains `@`, Excel uses it
    // as the text section (e.g. `TEXT("xyz","0;""B:""@") -> "B:xyz"`).
    if let Some(last) = sections.last() {
        if last.tokens.iter().any(|t| matches!(t, FormatToken::TextAt)) {
            return eval_text_section(s, last, col_width_chars);
        }
    }
    Ok(FormattedDisplay {
        text: s.to_string(),
        color_rgb: None,
    })
}

fn eval_text_section(
    s: &str,
    sec: &FormatSection,
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    let mut parts = Vec::new();
    let mut prev_was_bare_colon = false;
    let mut prev_was_comma = false;
    for tok in &sec.tokens {
        if !matches!(tok, FormatToken::Literal(_)) {
            prev_was_bare_colon = false;
        }
        if !matches!(tok, FormatToken::GroupingOrScaleComma) {
            prev_was_comma = false;
        }
        match tok {
            FormatToken::TextAt | FormatToken::General => {
                parts.push(RenderedPart::Text(s.to_string()));
            }
            FormatToken::Literal(lit) => {
                parts.push(RenderedPart::Literal(collapse_bare_colons(
                    lit,
                    &mut prev_was_bare_colon,
                )));
            }
            FormatToken::QuotedLiteral(lit) => {
                parts.push(RenderedPart::Literal(lit.clone()));
            }
            FormatToken::GroupingOrScaleComma => {
                if !prev_was_comma {
                    parts.push(RenderedPart::Text(",".to_string()));
                    prev_was_comma = true;
                }
            }
            FormatToken::SkipWidth(_) => parts.push(RenderedPart::Text(" ".to_string())),
            FormatToken::FillRepeat(ch) => parts.push(RenderedPart::Fill(*ch)),
            FormatToken::Slash => parts.push(RenderedPart::Text("/".to_string())),
            _ => {}
        }
    }
    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, None, None),
        color_rgb: sec.color_rgb,
    })
}

struct SelectedSection<'a> {
    section: &'a FormatSection,
    use_abs: bool,
    auto_negative: bool,
}

#[inline]
fn section_has_general(sec: &FormatSection) -> bool {
    sec.kind == SectionKind::General || sec.tokens.iter().any(|t| matches!(t, FormatToken::General))
}

#[inline]
fn section_is_pure_elapsed_general(sec: &FormatSection) -> bool {
    if !section_has_general(sec) {
        return false;
    }
    let mut elapsed_count = 0usize;
    for (idx, tok) in sec.tokens.iter().enumerate() {
        match tok {
            FormatToken::ElapsedHours { .. }
            | FormatToken::ElapsedMinutes { .. }
            | FormatToken::ElapsedSeconds { .. } => {
                elapsed_count += 1;
            }
            FormatToken::DateYear { .. }
            | FormatToken::DateBuddhistYear { .. }
            | FormatToken::DateEraYear { .. }
            | FormatToken::DateEra { .. }
            | FormatToken::DateMonthOrMin { .. }
            | FormatToken::DateDay { .. }
            | FormatToken::DateHour { .. }
            | FormatToken::DateSecond { .. }
            | FormatToken::AmPm { .. } => return false,
            FormatToken::DecimalPoint
                if matches!(sec.tokens.get(idx + 1), Some(FormatToken::DigitZero)) =>
            {
                return false;
            }
            _ => {}
        }
    }
    elapsed_count == 1
}

fn section_rounds_to_zero(sec: &FormatSection, n: f64) -> bool {
    let has_bare_digit = sec.tokens.iter().any(
        |t| matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b))),
    );
    if (!matches!(sec.kind, SectionKind::Number) && !has_bare_digit)
        || n == 0.0
        || !n.is_finite()
        || sec.kind == SectionKind::DateTime
        || sec.kind == SectionKind::TextOnly
        || sec
            .tokens
            .iter()
            .any(|t| matches!(t, FormatToken::General | FormatToken::Exponent { .. }))
    {
        return false;
    }
    let pct_count = sec
        .tokens
        .iter()
        .filter(|t| matches!(t, FormatToken::Percent))
        .count();
    let mut abs_n = if pct_count > 0 {
        n.abs() * 100f64.powi(pct_count as i32)
    } else {
        n.abs()
    };
    if let Some(slash_idx) = sec
        .tokens
        .iter()
        .position(|t| matches!(t, FormatToken::Slash))
    {
        let Ok(parsed_den) =
            parse_fraction_denominator(&sec.tokens[slash_idx + 1..], slash_idx + 1)
        else {
            return false;
        };
        let mut num_end = slash_idx;
        while num_end > 0
            && !is_digit_placeholder(&sec.tokens[num_end - 1])
            && !matches!(sec.tokens[num_end - 1], FormatToken::GroupingOrScaleComma)
        {
            num_end -= 1;
        }
        let mut num_start = num_end;
        while num_start > 0 && is_digit_placeholder(&sec.tokens[num_start - 1]) {
            num_start -= 1;
        }
        // P80-T03a: Mixed fractions (any integer placeholder before the numerator, e.g.
        // `0 ?/16`, `0 0/16%`, `0 #/16%`) NEVER flip negative normal values rounding to 0 to `sec[2]`.
        let has_lit_num = sec.tokens[num_end..slash_idx]
            .iter()
            .any(|t| matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| b.is_ascii_digit())));
        let has_int_part = sec.tokens[..num_start].iter().any(is_digit_placeholder)
            || (has_lit_num && sec.tokens[..slash_idx].iter().any(is_digit_placeholder));
        if has_int_part {
            return false;
        }
        let bare_trailing_comma_count = if parsed_den.ends_with_digit {
            sec.tokens[parsed_den.last_den_tok_end..]
                .iter()
                .take_while(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                .count()
        } else {
            0
        };
        // P80-T03d & P81-T02a: Exact Excel 16 `f64::MAX` overflow flip predicate across `%`/`%%`,
        // trailing scaling commas `10^(256 - 3*k)`, and fixed denominators `d16 <= 32768`
        // (`abs_n * scale * d16 * 2.0` overflows -> flip to `sec[2]`; `d16 > 32768` checks only
        // `abs_n * scale`).
        let d16_opt = parsed_den.fixed_den.map(|d| (d & 0xFFFF) as u16);
        let _ = pct_count;
        if !abs_n.is_finite() {
            return true;
        }
        if bare_trailing_comma_count > 0 && abs_n != 0.0 {
            let scale_exp =
                i32::from(0u8.wrapping_sub(((bare_trailing_comma_count * 3) & 0xFF) as u8));
            let scaled_comma = abs_n * 10f64.powi(scale_exp);
            if !scaled_comma.is_finite() {
                return true;
            }
            if let Some(d16) = d16_opt {
                if d16 <= 32_768 && !(scaled_comma * (d16 as f64) * 2.0).is_finite() {
                    return true;
                }
            }
            if let Some((_digits, dec_exp)) =
                crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
            {
                let eff_dec_exp = dec_exp.saturating_add(scale_exp);
                if eff_dec_exp > 15 {
                    return false;
                }
                abs_n = scaled_comma;
            }
        } else if let Some(d16) = d16_opt {
            if d16 <= 32_768 && !(abs_n * (d16 as f64) * 2.0).is_finite() {
                return true;
            }
        }
        let whole = abs_n.trunc();
        if whole >= 1.0 {
            return false;
        }
        if let Some(d16) = d16_opt {
            if (1..=32_768).contains(&d16) {
                return (abs_n * f64::from(d16)).round() == 0.0;
            }
            // P80-T03e: For `d16 == 0` or `d16 > 32768`, Excel uses continued-fraction
            // approximation (`0/65535` on `-0.05` has `max_den_limit = 10` -> `0/1` -> `"z"`).
            let dig = if d16 == 0 {
                7u32
            } else {
                (65_536u32 - u32::from(d16)).min(7)
            };
            let max_den_limit = 10u32.pow(dig);
            return excel_continued_fraction(abs_n, max_den_limit).is_ok_and(|(num, _)| num == 0);
        }
        let primary_den_count = parsed_den
            .den_tokens
            .iter()
            .position(is_digit_placeholder)
            .map_or(0, |first_d| {
                parsed_den.den_tokens[first_d..]
                    .iter()
                    .take_while(|t| is_digit_placeholder(t))
                    .count()
            });
        let max_den_limit = 10u32.pow(primary_den_count.clamp(1, 6) as u32);
        return excel_continued_fraction(abs_n, max_den_limit).is_ok_and(|(num, _)| num == 0);
    }
    // P80-T03b: Non-fraction `%`/`%%` overflow at `-1e306..-1e308` yields `#VALUE!`, NOT `sec[2]`.
    if !abs_n.is_finite() {
        return false;
    }
    // P79-T03a & P87-T07: Apply trailing scaling commas (`÷ 1000^k`) immediately following the last
    // digit placeholder, bare ASCII digit `1..=9`, or decimal point (never treating a grouping comma
    // between `0` and bare digit `1` in `0,1` as scaling).
    let mut trailing_scale_commas = 0usize;
    if let Some(last_ph) = sec.tokens.iter().rposition(|t| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::DecimalPoint)
            || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
    }) {
        trailing_scale_commas = sec.tokens[last_ph + 1..]
            .iter()
            .take_while(|t| matches!(t, FormatToken::GroupingOrScaleComma))
            .count();
    }
    if trailing_scale_commas > 0 {
        abs_n /= 1000f64.powi(trailing_scale_commas.min(100) as i32);
    }
    let Some(dot_idx) = sec
        .tokens
        .iter()
        .position(|t| matches!(t, FormatToken::DecimalPoint))
    else {
        let has_digit = sec.tokens.iter().any(is_digit_placeholder) || has_bare_digit;
        return has_digit && abs_n.round() == 0.0;
    };
    let frac_digits = sec.tokens[dot_idx + 1..]
        .iter()
        .take_while(|t| is_digit_placeholder(t))
        .count();
    let scale = 10f64.powi(frac_digits.min(15) as i32);
    (abs_n * scale).round() == 0.0
}

fn collapse_bare_colons(lit: &str, prev_was_bare_colon: &mut bool) -> String {
    // P86-T01: Excel 16 collapses consecutive unquoted/unescaped bare `:` runs (`::`, `:::`, ...)
    // to a single `:` when rendering DateTime, `General`-mixed, and numeric sections, while
    // preserving quoted `":"`, escaped `\:`, and non-colon runs (`$$`, `//`, `--`, `  `, `..`).
    if !lit.contains(':') {
        if !lit.is_empty() {
            *prev_was_bare_colon = false;
        }
        return lit.to_string();
    }
    let mut out = String::with_capacity(lit.len());
    for ch in lit.chars() {
        if ch == ':' {
            if !*prev_was_bare_colon {
                out.push(':');
                *prev_was_bare_colon = true;
            }
        } else {
            *prev_was_bare_colon = false;
            out.push(ch);
        }
    }
    out
}

fn section_compiled_pure_lit_bytes(sec: &FormatSection) -> Option<usize> {
    if sec.condition.is_some() || sec.kind == SectionKind::TextOnly || sec.tokens.is_empty() {
        return None;
    }
    let mut bare_bytes = 0usize;
    for tok in &sec.tokens {
        match tok {
            FormatToken::QuotedLiteral(_)
            | FormatToken::SkipWidth(_)
            | FormatToken::FillRepeat(_) => {}
            FormatToken::Literal(s) => {
                bare_bytes = bare_bytes.saturating_add(3 * s.encode_utf16().count());
            }
            _ => return None,
        }
    }
    Some(sec.compiled_lit_bytes.saturating_add(bare_bytes))
}

fn section_compiled_bytes(sec: &FormatSection) -> Option<usize> {
    // P82-T03, P83-T01, P84-T01, P84-T02, P85-T02..T04 & P86-T02:
    // Exact EXCEL.EXE 16.0.20326.20468 compiled bytecode length for a conditioned `sec[0]`
    // (DateTime, `General`, `General`-mixed, pure-literal, or numeric — excluding `TextOnly`
    // and `Empty`).
    //   base (condition) = 10 bytes
    //   `quoted`/`escaped`/`skip`/`fill` = exact `sec.compiled_lit_bytes`
    //   DateTime / `General` / pure-literal mode:
    //     `General` = +1, `calendar_prefix` (`B1`/`B2`) = +1
    //     date/time single token = +1 (arms `:` opcode), elapsed (max 1) = +2 (arms `:`)
    //     bare `/` and `$` = +1, bare `:` run = +1 if `seen_dt_tok` else +3
    //     comma run = +3, `.0`/`.00`/`.000` = +4, `A/P` = +7, `AM/PM` = +11
    //     other bare UTF-16 code unit = +3
    //   Numeric mode (non-DateTime, non-`General`, has digit placeholder / `.` / bare `1..=9`):
    //     header = +4
    //     each maximal run of identical digit placeholders (`0+`, `#+`, `?+`) = +2
    //     grouping comma (`,` directly between integer placeholders before `.`/`E`/`/`) = +1
    //       plus +2 when first int placeholder is `0`/`?` and no post-comma run has >= 3 digits
    //     scaling commas = +0; literal commas = +3 (collapsed per run)
    //     `.` = +1; `%` = +3 each; `E+`/`E-` = +5; `/` = +3 (+2 + 2*digits for fixed den)
    if sec.condition.is_none() || matches!(sec.kind, SectionKind::TextOnly | SectionKind::Empty) {
        return None;
    }
    let has_dt_or_cal = sec.kind == SectionKind::DateTime || sec.calendar_prefix.is_some();
    let has_gen = sec.tokens.iter().any(|t| matches!(t, FormatToken::General));
    let is_numeric_compiled = !has_dt_or_cal
        && !has_gen
        && sec.tokens.iter().any(|t| match t {
            FormatToken::DigitZero
            | FormatToken::DigitHash
            | FormatToken::DigitQuestion
            | FormatToken::DecimalPoint
            | FormatToken::Exponent { .. }
            | FormatToken::Slash => true,
            FormatToken::Literal(s) => s.bytes().any(|b| (b'1'..=b'9').contains(&b)),
            _ => false,
        });

    if !is_numeric_compiled {
        let mut bytes = 10usize.saturating_add(sec.compiled_lit_bytes);
        if sec.calendar_prefix.is_some() {
            bytes = bytes.saturating_add(1);
        }
        let mut elapsed_count = 0usize;
        let mut seen_dt_tok = false;
        let mut prev_was_bare_colon = false;
        let mut idx = 0usize;
        while idx < sec.tokens.len() {
            let tok = &sec.tokens[idx];
            if !matches!(tok, FormatToken::Literal(_)) {
                prev_was_bare_colon = false;
            }
            match tok {
                FormatToken::General => {
                    bytes = bytes.saturating_add(1);
                }
                FormatToken::QuotedLiteral(_)
                | FormatToken::SkipWidth(_)
                | FormatToken::FillRepeat(_)
                | FormatToken::LocaleSlot => {}
                FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. } => {
                    elapsed_count += 1;
                    if elapsed_count > 1 {
                        return None;
                    }
                    seen_dt_tok = true;
                    bytes = bytes.saturating_add(2);
                }
                FormatToken::DateYear { .. }
                | FormatToken::DateBuddhistYear { .. }
                | FormatToken::DateEraYear { .. }
                | FormatToken::DateEra { .. }
                | FormatToken::DateMonthOrMin { .. }
                | FormatToken::DateDay { .. }
                | FormatToken::DateHour { .. }
                | FormatToken::DateSecond { .. } => {
                    seen_dt_tok = true;
                    bytes = bytes.saturating_add(1);
                }
                FormatToken::Slash => {
                    if !has_dt_or_cal && !has_gen {
                        return None;
                    }
                    bytes = bytes.saturating_add(1);
                }
                FormatToken::DecimalPoint => {
                    if matches!(sec.tokens.get(idx + 1), Some(FormatToken::DigitZero)) {
                        let mut zeros = 0usize;
                        while matches!(
                            sec.tokens.get(idx + 1 + zeros),
                            Some(FormatToken::DigitZero)
                        ) {
                            zeros += 1;
                        }
                        if zeros > 3 {
                            return None;
                        }
                        bytes = bytes.saturating_add(4);
                        idx += zeros;
                    } else {
                        bytes = bytes.saturating_add(3);
                    }
                }
                FormatToken::AmPm { text } => {
                    if text.eq_ignore_ascii_case("A/P") {
                        bytes = bytes.saturating_add(7);
                    } else if text.eq_ignore_ascii_case("AM/PM") {
                        bytes = bytes.saturating_add(11);
                    } else {
                        return None;
                    }
                }
                FormatToken::GroupingOrScaleComma => {
                    while matches!(
                        sec.tokens.get(idx + 1),
                        Some(FormatToken::GroupingOrScaleComma)
                    ) {
                        idx += 1;
                    }
                    bytes = bytes.saturating_add(3);
                }
                FormatToken::Percent => {
                    bytes = bytes.saturating_add(3);
                }
                FormatToken::Literal(s) => {
                    for ch in s.chars() {
                        if ch == ':' {
                            if !prev_was_bare_colon {
                                bytes = bytes.saturating_add(if seen_dt_tok { 1 } else { 3 });
                                prev_was_bare_colon = true;
                            }
                        } else {
                            prev_was_bare_colon = false;
                            if ch == '$' {
                                bytes = bytes.saturating_add(1);
                            } else {
                                bytes = bytes.saturating_add(3 * ch.len_utf16());
                            }
                        }
                    }
                }
                _ => return None,
            }
            idx += 1;
        }
        return Some(bytes);
    }

    // Numeric compiled bytecode length (verified live against EXCEL.EXE 16.0.20326.20468).
    let tokens = &sec.tokens;
    let first_dot = tokens
        .iter()
        .position(|t| matches!(t, FormatToken::DecimalPoint));
    let first_exp = tokens
        .iter()
        .position(|t| matches!(t, FormatToken::Exponent { .. }));
    let first_slash = tokens.iter().position(|t| matches!(t, FormatToken::Slash));
    let int_end = [first_dot, first_exp, first_slash]
        .into_iter()
        .flatten()
        .min()
        .unwrap_or(tokens.len());

    // P87-T02: Classify commas across the entire numeric section matching EXCEL.EXE 16.0.20326.20468:
    // - Integer grouping comma (`+1` section flag, `+0` per comma): sits between two non-comma
    //   tokens where left ends with a digit (`0`/`#`/`?`/`1..9`) and right starts with a digit
    //   (`0`/`#`/`?`/`1..9`), before `.`/`E`/`/`.
    // - Extra `+2` grouping flag: emitted when `has_grouping` AND `first_int_ph` is `0`/`?` AND
    //   total integer digit placeholders across `tokens[..int_end]` is `< 4`.
    // - Literal comma (`+3` per collapsed run): leading `,` before any digit, OR `,` immediately
    //   after a non-digit, non-`.`, non-comma token (e.g. `0"a",`, `0,a,`, `0_a,`, `0$,`, `0%,`, `0:,`).
    // - All other commas (trailing scaling after digit/placeholder/`.`, post-decimal swallowed `,`) = `+0`.
    let tok_ends_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().last().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    let tok_starts_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().next().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    let mut is_grouping_comma = vec![false; tokens.len()];
    let mut is_literal_comma = vec![false; tokens.len()];
    let mut has_grouping = false;
    let mut first_int_ph: Option<&FormatToken> = None;
    let mut total_int_ph = 0usize;
    if first_slash.is_none() {
        for tok in &tokens[..int_end] {
            if is_digit_placeholder(tok) {
                total_int_ph += 1;
                if first_int_ph.is_none() {
                    first_int_ph = Some(tok);
                }
            }
        }
        for (i, tok) in tokens[..int_end].iter().enumerate() {
            if matches!(tok, FormatToken::GroupingOrScaleComma) {
                let mut left = i;
                while left > 0 && matches!(tokens[left - 1], FormatToken::GroupingOrScaleComma) {
                    left -= 1;
                }
                let mut right = i + 1;
                while right < int_end && matches!(tokens[right], FormatToken::GroupingOrScaleComma)
                {
                    right += 1;
                }
                let left_is_digit = left > 0 && tok_ends_with_digit(&tokens[left - 1]);
                let right_is_digit = right < int_end && tok_starts_with_digit(&tokens[right]);
                if left_is_digit && right_is_digit {
                    is_grouping_comma[i] = true;
                    has_grouping = true;
                }
            }
        }
    }
    for (i, tok) in tokens.iter().enumerate() {
        if !matches!(tok, FormatToken::GroupingOrScaleComma) || is_grouping_comma[i] {
            continue;
        }
        let mut left = i;
        while left > 0 && matches!(tokens[left - 1], FormatToken::GroupingOrScaleComma) {
            left -= 1;
        }
        if left == 0 {
            is_literal_comma[i] = true;
        } else {
            let prev = &tokens[left - 1];
            let prev_swallows_comma =
                tok_ends_with_digit(prev) || matches!(prev, FormatToken::DecimalPoint);
            if !prev_swallows_comma {
                is_literal_comma[i] = true;
            }
        }
    }

    let mut bytes = 10usize
        .saturating_add(4)
        .saturating_add(sec.compiled_lit_bytes);
    if has_grouping {
        bytes = bytes.saturating_add(1);
        if matches!(
            first_int_ph,
            Some(FormatToken::DigitZero | FormatToken::DigitQuestion)
        ) && total_int_ph < 4
        {
            bytes = bytes.saturating_add(2);
        }
    }

    // In fraction formats, locate the start of the first contiguous fixed-denominator digit run
    // (`1..=9` or `0` after `/`). Excel compiles fixed denominator `N` (d digits) as `2 + 2*d`
    // bytes; variable denominator placeholder runs (`0`/`#`/`?`) compile as `+2` per run.
    let fixed_den_span: Option<(usize, usize, usize)> = first_slash.and_then(|s_idx| {
        let after = &tokens[s_idx + 1..];
        let mut started = false;
        let mut has_nz = false;
        let mut start_abs = 0usize;
        let mut end_abs = 0usize;
        let mut total_digits = 0usize;
        let mut tok_idx = 0usize;
        while tok_idx < after.len() {
            match &after[tok_idx] {
                FormatToken::DigitZero => {
                    if !started {
                        started = true;
                        start_abs = s_idx + 1 + tok_idx;
                    }
                    total_digits += 1;
                    end_abs = s_idx + 1 + tok_idx + 1;
                    tok_idx += 1;
                }
                FormatToken::Literal(s) => {
                    if !started {
                        if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                            let dlen = s[dpos..].bytes().take_while(|b| b.is_ascii_digit()).count();
                            if s[dpos..dpos + dlen]
                                .bytes()
                                .any(|b| (b'1'..=b'9').contains(&b))
                            {
                                has_nz = true;
                            }
                            started = true;
                            start_abs = s_idx + 1 + tok_idx;
                            total_digits += dlen;
                            end_abs = s_idx + 1 + tok_idx + 1;
                            if dpos + dlen < s.len() {
                                break;
                            }
                        }
                    } else {
                        let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                        if dlen == 0 {
                            break;
                        }
                        if s[..dlen].bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                            has_nz = true;
                        }
                        total_digits += dlen;
                        end_abs = s_idx + 1 + tok_idx + 1;
                        if dlen < s.len() {
                            break;
                        }
                    }
                    tok_idx += 1;
                }
                _ => {
                    if started {
                        break;
                    }
                    tok_idx += 1;
                }
            }
        }
        has_nz.then_some((start_abs, end_abs, total_digits))
    });

    let mut last_ph_kind: Option<u8> = None;
    let mut prev_was_bare_colon = false;
    let mut idx = 0usize;
    while idx < tokens.len() {
        if let Some((fd_start, fd_end, fd_digits)) = fixed_den_span {
            if idx == fd_start {
                // Fixed denominator emits `2 + 2*digits`, plus any non-digit prefix/suffix chars
                // embedded inside the same `Literal` tokens (e.g. `0/1a` -> `2 + 2*1 + 3('a')`,
                // `0/8::` -> `2 + 2*1 + 3(':')` with bare `:` run collapse).
                bytes = bytes.saturating_add(2 + 2 * fd_digits);
                let mut fd_prev_colon = false;
                for t in &tokens[fd_start..fd_end] {
                    if let FormatToken::Literal(s) = t {
                        for ch in s.chars() {
                            if !ch.is_ascii_digit() {
                                if ch == ':' {
                                    if !fd_prev_colon {
                                        bytes = bytes.saturating_add(3);
                                        fd_prev_colon = true;
                                    }
                                } else {
                                    fd_prev_colon = false;
                                    if ch == '$' {
                                        bytes = bytes.saturating_add(1);
                                    } else {
                                        bytes = bytes.saturating_add(3 * ch.len_utf16());
                                    }
                                }
                            } else {
                                fd_prev_colon = false;
                            }
                        }
                    } else {
                        fd_prev_colon = false;
                    }
                }
                last_ph_kind = None;
                prev_was_bare_colon = fd_prev_colon;
                idx = fd_end;
                continue;
            }
        }
        let tok = &tokens[idx];
        if !matches!(tok, FormatToken::Literal(_)) {
            prev_was_bare_colon = false;
        }
        match tok {
            FormatToken::DigitZero | FormatToken::DigitHash | FormatToken::DigitQuestion => {
                let kind = match tok {
                    FormatToken::DigitZero => 0u8,
                    FormatToken::DigitHash => 1u8,
                    _ => 2u8,
                };
                if last_ph_kind != Some(kind) {
                    bytes = bytes.saturating_add(2);
                    last_ph_kind = Some(kind);
                }
            }
            FormatToken::GroupingOrScaleComma => {
                if is_grouping_comma[idx] {
                    // Grouping comma does not break same-type placeholder runs (`0,000` = 17, `#,###` = 17).
                } else if is_literal_comma[idx] {
                    last_ph_kind = None;
                    while matches!(tokens.get(idx + 1), Some(FormatToken::GroupingOrScaleComma))
                        && is_literal_comma[idx + 1]
                    {
                        idx += 1;
                    }
                    bytes = bytes.saturating_add(3);
                }
            }
            FormatToken::DecimalPoint => {
                bytes = bytes.saturating_add(1);
                last_ph_kind = None;
            }
            FormatToken::Percent => {
                bytes = bytes.saturating_add(3);
                last_ph_kind = None;
            }
            FormatToken::Exponent { .. } => {
                bytes = bytes.saturating_add(5);
                last_ph_kind = None;
            }
            FormatToken::Slash => {
                bytes = bytes.saturating_add(3);
                last_ph_kind = None;
            }
            FormatToken::QuotedLiteral(_)
            | FormatToken::SkipWidth(_)
            | FormatToken::FillRepeat(_) => {
                last_ph_kind = None;
            }
            FormatToken::LocaleSlot => {}
            FormatToken::Literal(s) => {
                last_ph_kind = None;
                for ch in s.chars() {
                    if ch == ':' {
                        if !prev_was_bare_colon {
                            bytes = bytes.saturating_add(3);
                            prev_was_bare_colon = true;
                        }
                    } else {
                        prev_was_bare_colon = false;
                        if ch == '$' {
                            bytes = bytes.saturating_add(1);
                        } else {
                            bytes = bytes.saturating_add(3 * ch.len_utf16());
                        }
                    }
                }
            }
            _ => return None,
        }
        idx += 1;
    }
    Some(bytes)
}

/// P80-T02: Exact Excel 16 `sep_has_dot` numerator placeholder run/consume rule (`91/91` live COM):
/// A run of identical placeholders (`0`, `?`, `#`) builds pending budget `p` with `pt = k` while
/// emitting defaults (`0` -> `'0'`, `?` -> `' '`, `#` -> `""`). Once any different placeholder
/// arrives (`in_run = false`), the next `p` placeholders ALL emit `'0'` regardless of type.
fn format_sep_dot_num_template(placeholders: &[FormatToken]) -> String {
    let mut out = String::with_capacity(placeholders.len());
    let mut pt: Option<u8> = None;
    let mut p = 0usize;
    let mut in_run = true;
    for tok in placeholders {
        let k = match tok {
            FormatToken::DigitZero => b'0',
            FormatToken::DigitQuestion => b'?',
            FormatToken::DigitHash => b'#',
            _ => continue,
        };
        if p == 0 || (in_run && pt == Some(k)) {
            match k {
                b'0' => out.push('0'),
                b'?' => out.push(' '),
                _ => {}
            }
            pt = Some(k);
            p += 1;
            in_run = true;
        } else {
            out.push('0');
            p -= 1;
            in_run = false;
        }
    }
    out
}

fn select_numeric_section_ex<'a>(
    n: f64,
    sections: &'a [FormatSection],
) -> Option<(SelectedSection<'a>, bool)> {
    // P40-T08: Positive subnormals `< 2^-1026` (`(bits >> 48) == 0`) are treated as `0.0` by ALL
    // default & conditional section selectors, while negative subnormals (`hi16 >= 0x8000`) keep
    // `< 0.0` except in default 2-/3-section formats whose negative section contains `General`
    // and explicit `[=0]` predicates (`P74-T02`).
    let eff_n = if (n.to_bits() >> 48) == 0 { 0.0 } else { n };
    // P28-T20: In 2- or 3-section formats, a trailing `@` (`SectionKind::TextOnly`) section is
    // reserved exclusively for text/boolean values and excluded from numeric section selection.
    let mut numeric_limit = sections.len().min(3);
    if (sections.len() == 2 || sections.len() == 3)
        && sections[numeric_limit - 1].kind == SectionKind::TextOnly
    {
        numeric_limit -= 1;
    }
    if numeric_limit == 3 && sections[1].condition.is_none() {
        if let Some(s0_bytes) = section_compiled_bytes(&sections[0]) {
            if section_compiled_pure_lit_bytes(&sections[2]) == Some(s0_bytes) {
                numeric_limit = 2;
            }
        }
    }
    let numeric_slice = &sections[..numeric_limit];
    let has_conditions = numeric_slice.iter().any(|s| s.condition.is_some());

    if has_conditions {
        let eval_explicit_cond = |sec_idx: usize,
                                  sec: &'a FormatSection,
                                  cond: &Condition,
                                  next_sec: Option<&'a FormatSection>,
                                  test_n: f64|
         -> Option<SelectedSection<'a>> {
            let next_has_gen = next_sec.is_some_and(section_has_general);
            let next_has_digit = next_sec.is_some_and(|s| {
                s.kind != SectionKind::DateTime && s.tokens.iter().any(is_digit_placeholder)
            });
            // P74-T02, P75-T01 & P76-T01: Exact Excel 16 COM negative-subnormal
            // (`|n| < f64::MIN_POSITIVE`, `hi16 == 0x8000`) truth table for `cond.value == 0.0`,
            // parameterized by the first subsequent unconditioned numeric section.
            let is_neg_subnormal = test_n.abs() < f64::MIN_POSITIVE && test_n < 0.0;
            if is_neg_subnormal && cond.value == 0.0 {
                let sec_has_gen = section_has_general(sec);
                let sec_has_digit = sec.kind != SectionKind::DateTime
                    && sec.tokens.iter().any(is_digit_placeholder);
                let sec_is_pure_elapsed = section_is_pure_elapsed_general(sec);
                let sec_is_e_gen =
                    sec.kind == SectionKind::DateTime && sec_has_gen && !sec_is_pure_elapsed;
                return match cond.op {
                    ConditionOp::Eq => {
                        let allow_digit = numeric_slice.len() == 2
                            || sec_idx == 1
                            || !sec_is_pure_elapsed
                            || numeric_slice.get(1).is_some_and(|s| s.condition.is_some());
                        if next_has_gen || (next_has_digit && allow_digit) {
                            Some(SelectedSection {
                                section: sec,
                                use_abs: false,
                                auto_negative: false,
                            })
                        } else {
                            None
                        }
                    }
                    ConditionOp::Ge => {
                        if next_has_gen || (sec_idx == 1 && next_has_digit) {
                            Some(SelectedSection {
                                section: sec,
                                use_abs: false,
                                auto_negative: false,
                            })
                        } else {
                            None
                        }
                    }
                    ConditionOp::Le => Some(SelectedSection {
                        section: sec,
                        use_abs: true,
                        auto_negative: sec_is_e_gen || (!sec_has_gen && !sec_has_digit),
                    }),
                    ConditionOp::Lt => {
                        if sec_is_e_gen || !sec_has_gen {
                            Some(SelectedSection {
                                section: sec,
                                use_abs: true,
                                auto_negative: false,
                            })
                        } else {
                            None
                        }
                    }
                    ConditionOp::Ne => {
                        if sec_is_e_gen || (!sec_has_gen && !sec_has_digit) {
                            Some(SelectedSection {
                                section: sec,
                                use_abs: true,
                                auto_negative: if sec_is_e_gen {
                                    numeric_slice.len() == 3
                                } else {
                                    true
                                },
                            })
                        } else {
                            None
                        }
                    }
                    ConditionOp::Gt => None,
                };
            }
            if !cond.matches(test_n) {
                return None;
            }
            let is_neg_only = sec.kind != SectionKind::Empty
                && (sec.kind != SectionKind::General
                    || (numeric_slice.len() >= 2
                        && (cond.value == 0.0
                            || (matches!(
                                cond.op,
                                ConditionOp::Le | ConditionOp::Eq | ConditionOp::Lt
                            ) && cond.value < 0.0))))
                && (matches!(
                    cond,
                    Condition {
                        op: ConditionOp::Lt,
                        value
                    } if *value <= 0.0
                ) || matches!(
                    cond,
                    Condition {
                        op: ConditionOp::Le | ConditionOp::Eq,
                        value
                    } if *value < 0.0
                ));
            let keep_auto_minus = !is_neg_only && test_n < 0.0;
            Some(SelectedSection {
                section: sec,
                use_abs: test_n < 0.0,
                auto_negative: keep_auto_minus,
            })
        };

        let is_neg_subnormal = n.abs() < f64::MIN_POSITIVE && eff_n < 0.0;
        let is_neg_normal = eff_n < 0.0 && n.abs() >= f64::MIN_POSITIVE;
        let first_uncond_after = |idx: usize| -> Option<&'a FormatSection> {
            numeric_slice[idx + 1..]
                .iter()
                .find(|s| s.condition.is_none())
        };

        // P28-T22 & P78-T01: Exact Excel 16 2-pass conditional selection for negative normal
        // floats (`|n| >= f64::MIN_POSITIVE`). Pass 1 runs against `eff_n`; if the selected
        // fixed-decimal section rounds `n` to zero (`0.0`), Excel negates the value to `|n|` and
        // re-runs selection from index 0 with `auto_negative = false` (`flipped_pos = true`).
        let run_cond_pass = |test_n: f64| -> Option<SelectedSection<'a>> {
            if numeric_slice.len() == 3 {
                if let Some(cond0) = &numeric_slice[0].condition {
                    let cond0_fallback = if test_n < 0.0
                        && test_n.abs() < f64::MIN_POSITIVE
                        && matches!(
                            numeric_slice[1].condition,
                            Some(Condition {
                                op: ConditionOp::Lt | ConditionOp::Ne | ConditionOp::Le,
                                value
                            }) if value == 0.0
                        ) {
                        numeric_slice.get(1)
                    } else {
                        first_uncond_after(0)
                    };
                    if let Some(sel) =
                        eval_explicit_cond(0, &numeric_slice[0], cond0, cond0_fallback, test_n)
                    {
                        return Some(sel);
                    }
                } else if test_n > 0.0 {
                    return Some(SelectedSection {
                        section: &numeric_slice[0],
                        use_abs: false,
                        auto_negative: false,
                    });
                }

                if let Some(cond1) = &numeric_slice[1].condition {
                    if let Some(sel) = eval_explicit_cond(
                        1,
                        &numeric_slice[1],
                        cond1,
                        first_uncond_after(1),
                        test_n,
                    ) {
                        return Some(sel);
                    }
                } else if test_n < 0.0 {
                    let test_is_neg_subnorm = test_n.abs() < f64::MIN_POSITIVE;
                    let sec1_has_gen = section_has_general(&numeric_slice[1]);
                    let sec0_cond_is_lt0 = matches!(
                        numeric_slice[0].condition,
                        Some(Condition {
                            op: ConditionOp::Lt,
                            value
                        }) if value == 0.0
                    );
                    let sec0_cond_is_ne0 = matches!(
                        numeric_slice[0].condition,
                        Some(Condition {
                            op: ConditionOp::Ne,
                            value
                        }) if value == 0.0
                    );
                    let skip_sec1_for_subnorm = test_is_neg_subnorm
                        && (sec1_has_gen || sec0_cond_is_lt0 || sec0_cond_is_ne0);
                    if !skip_sec1_for_subnorm {
                        let elapsed_13b_neg_alias = matches!(
                            numeric_slice[0].condition,
                            Some(Condition {
                                op: ConditionOp::Eq,
                                value
                            }) if value == 0.0
                        ) && section_is_pure_elapsed_general(
                            &numeric_slice[0],
                        ) && sections.get(2).is_some_and(|s2| {
                            section_compiled_bytes(&numeric_slice[0])
                                .zip(section_compiled_pure_lit_bytes(s2))
                                .is_some_and(|(a, b)| a == b)
                        });
                        return Some(SelectedSection {
                            section: &numeric_slice[1],
                            use_abs: true,
                            auto_negative: elapsed_13b_neg_alias,
                        });
                    }
                }

                let test_is_neg_subnorm = test_n < 0.0 && test_n.abs() < f64::MIN_POSITIVE;
                let subnorm_suppress_sec2_minus = test_is_neg_subnorm
                    && (if numeric_slice[1].condition.is_none() {
                        matches!(
                            numeric_slice[0].condition,
                            Some(Condition {
                                op: ConditionOp::Lt | ConditionOp::Ne | ConditionOp::Gt,
                                value
                            }) if value == 0.0
                        )
                    } else {
                        matches!(
                            numeric_slice[1].condition,
                            Some(Condition {
                                op: ConditionOp::Lt | ConditionOp::Ne,
                                value
                            }) if value == 0.0
                        )
                    });
                return Some(SelectedSection {
                    section: &numeric_slice[2],
                    use_abs: test_n < 0.0,
                    auto_negative: test_n < 0.0 && !subnorm_suppress_sec2_minus,
                });
            }

            if numeric_slice.len() >= 2
                && numeric_slice[0].kind == SectionKind::Empty
                && numeric_slice[0].condition.is_none()
                && numeric_slice[1].condition.is_some()
            {
                return (test_n > 0.0).then_some(SelectedSection {
                    section: &numeric_slice[0],
                    use_abs: false,
                    auto_negative: false,
                });
            }

            for (idx, sec) in numeric_slice.iter().enumerate() {
                if let Some(cond) = &sec.condition {
                    if let Some(sel) =
                        eval_explicit_cond(idx, sec, cond, numeric_slice.get(idx + 1), test_n)
                    {
                        return Some(sel);
                    }
                }
            }
            for (idx, sec) in numeric_slice.iter().enumerate() {
                if sec.condition.is_none() {
                    let subnorm_suppress_minus = test_n < 0.0
                        && test_n.abs() < f64::MIN_POSITIVE
                        && idx == 1
                        && matches!(
                            numeric_slice[0].condition,
                            Some(Condition {
                                op: ConditionOp::Lt
                                    | ConditionOp::Ne
                                    | ConditionOp::Ge
                                    | ConditionOp::Gt,
                                value
                            }) if value == 0.0
                        );
                    let suppress_auto_minus = subnorm_suppress_minus
                        || (idx == 1
                            && (matches!(
                                numeric_slice[0].condition,
                                Some(Condition {
                                    op: ConditionOp::Gt | ConditionOp::Ge | ConditionOp::Lt,
                                    value
                                }) if value <= f64::MIN_POSITIVE
                            ) || matches!(
                                numeric_slice[0].condition,
                                Some(Condition {
                                    op: ConditionOp::Le | ConditionOp::Ne,
                                    value
                                }) if value < 0.0
                            ) || (test_n.abs() >= f64::MIN_POSITIVE
                                && !section_has_general(sec)
                                && matches!(
                                    numeric_slice[0].condition,
                                    Some(Condition {
                                        op: ConditionOp::Eq,
                                        value
                                    }) if value == 0.0
                                )
                                && section_rounds_to_zero(sec, test_n))));
                    return Some(SelectedSection {
                        section: sec,
                        use_abs: test_n < 0.0,
                        auto_negative: test_n < 0.0 && !suppress_auto_minus,
                    });
                }
            }
            None
        };

        let first = run_cond_pass(eff_n)?;
        let first_is_neg_only = first.section.condition.as_ref().is_some_and(|c| {
            matches!(
                c,
                Condition {
                    op: ConditionOp::Lt,
                    value
                } if *value <= 0.0
            ) || matches!(
                c,
                Condition {
                    op: ConditionOp::Le | ConditionOp::Eq,
                    value
                } if *value < 0.0
            )
        });
        let first_is_default_neg_slot = numeric_slice.len() >= 2
            && std::ptr::eq(first.section, &numeric_slice[1])
            && first.section.condition.is_none();
        let allow_default_neg_flip = first_is_default_neg_slot
            && numeric_slice.len() == 2
            && numeric_slice[0]
                .condition
                .as_ref()
                .is_some_and(|c| c.value > 0.0);
        if is_neg_normal
            && (!first_is_default_neg_slot || allow_default_neg_flip)
            && !first_is_neg_only
            && section_rounds_to_zero(first.section, n)
        {
            if let Some(second) = run_cond_pass(n.abs()) {
                return Some((
                    SelectedSection {
                        section: second.section,
                        use_abs: true,
                        auto_negative: false,
                    },
                    true,
                ));
            }
        }
        let _ = is_neg_subnormal;
        return Some((first, false));
    }

    // P70-T03 & P71-T02: Negative non-zero subnormal multi-section routing:
    // - `nn7 = 0x09` (Tamil) and `0x11` (Ethiopic) keep ASCII `'0'`, so they are NOT native
    //   non-ASCII zero digit systems.
    // - `[DBNum4]` has no positional non-ASCII zero glyph of its own, yet with an explicit LCID
    //   (`resolve_effective_dbnum` is `Some`), a paired `[DBNum1..3]` negative section selects
    //   section 1 (`[DBNum4][$-404]General;[DBNum1][$-404]General;[DBNum2][$-404]General -> "○"`).
    let sec_has_dbnum_with_locale = |sec: &FormatSection| -> bool {
        resolve_effective_dbnum(sec.dbnum, sec.locale_id).is_some()
            || (sec.dbnum == Some(4) && resolve_dbnum_locale(sec.locale_id).is_some())
    };
    let sec_has_dbnum_123 = |sec: &FormatSection| -> bool {
        resolve_effective_dbnum(sec.dbnum, sec.locale_id)
            .is_some_and(|(db, _)| (1..=3).contains(&db))
    };
    let sec_has_non_ascii_nn7 = |sec: &FormatSection| -> bool {
        sec.locale_id
            .is_some_and(|id| matches!((id >> 24) & 0x7F, 0x02..=0x08 | 0x0A..=0x10 | 0x12..=0x13))
    };

    match numeric_slice.len() {
        0 => None,
        1 => Some((
            SelectedSection {
                section: &numeric_slice[0],
                use_abs: eff_n < 0.0,
                auto_negative: eff_n < 0.0,
            },
            false,
        )),
        2 => {
            if eff_n >= 0.0 {
                Some((
                    SelectedSection {
                        section: &numeric_slice[0],
                        use_abs: false,
                        auto_negative: false,
                    },
                    false,
                ))
            } else if n.abs() < f64::MIN_POSITIVE
                && ((numeric_slice[0].kind != SectionKind::DateTime
                    && numeric_slice[1].kind != SectionKind::DateTime)
                    || (section_is_pure_elapsed_general(&numeric_slice[0])
                        && section_is_pure_elapsed_general(&numeric_slice[1])))
                && section_has_general(&numeric_slice[0])
                && section_has_general(&numeric_slice[1])
            {
                let pick_sec1 = (sec_has_dbnum_with_locale(&numeric_slice[0])
                    && sec_has_dbnum_123(&numeric_slice[1]))
                    || sec_has_non_ascii_nn7(&numeric_slice[0]);
                if pick_sec1 {
                    Some((
                        SelectedSection {
                            section: &numeric_slice[1],
                            use_abs: true,
                            auto_negative: false,
                        },
                        false,
                    ))
                } else {
                    Some((
                        SelectedSection {
                            section: &numeric_slice[0],
                            use_abs: false,
                            auto_negative: false,
                        },
                        false,
                    ))
                }
            } else if n.abs() < f64::MIN_POSITIVE
                && numeric_slice[0].kind == SectionKind::DateTime
                && numeric_slice[1].kind != SectionKind::DateTime
                && section_has_general(&numeric_slice[0])
                && section_has_general(&numeric_slice[1])
            {
                Some((
                    SelectedSection {
                        section: &numeric_slice[0],
                        use_abs: false,
                        auto_negative: false,
                    },
                    false,
                ))
            } else {
                Some((
                    SelectedSection {
                        section: &numeric_slice[1],
                        use_abs: true,
                        auto_negative: false,
                    },
                    false,
                ))
            }
        }
        _ => {
            if eff_n > 0.0 {
                Some((
                    SelectedSection {
                        section: &numeric_slice[0],
                        use_abs: false,
                        auto_negative: false,
                    },
                    false,
                ))
            } else if eff_n < 0.0 {
                if n.abs() < f64::MIN_POSITIVE
                    && (numeric_slice[1].kind != SectionKind::DateTime
                        || section_is_pure_elapsed_general(&numeric_slice[1]))
                    && section_has_general(&numeric_slice[0])
                    && section_has_general(&numeric_slice[1])
                {
                    let pick_sec1 = (sec_has_dbnum_with_locale(&numeric_slice[0])
                        && sec_has_dbnum_123(&numeric_slice[1]))
                        || sec_has_non_ascii_nn7(&numeric_slice[0]);
                    if pick_sec1 {
                        Some((
                            SelectedSection {
                                section: &numeric_slice[1],
                                use_abs: true,
                                auto_negative: false,
                            },
                            false,
                        ))
                    } else {
                        Some((
                            SelectedSection {
                                section: &numeric_slice[2],
                                use_abs: false,
                                auto_negative: false,
                            },
                            false,
                        ))
                    }
                } else {
                    Some((
                        SelectedSection {
                            section: &numeric_slice[1],
                            use_abs: true,
                            auto_negative: false,
                        },
                        false,
                    ))
                }
            } else {
                Some((
                    SelectedSection {
                        section: &numeric_slice[2],
                        use_abs: false,
                        auto_negative: false,
                    },
                    false,
                ))
            }
        }
    }
}

fn format_number_cell(
    n: f64,
    sections: &[FormatSection],
    col_width_chars: usize,
    date_1904: bool,
    allow_neg_subnormal_general_zero: bool,
    hash_fill_invalid_dates: bool,
    overflow_hash_fill: bool,
) -> Result<FormattedDisplay, FormatError> {
    let Some((sel, flipped_pos)) = select_numeric_section_ex(n, sections) else {
        if sections.len() >= 2 {
            return Err(FormatError::InvalidValue);
        }
        if sections.len() == 1
            && matches!(sections[0].kind, SectionKind::Empty | SectionKind::General)
            && sections[0].condition.is_some()
        {
            return Err(if overflow_hash_fill {
                FormatError::NumericOverflow
            } else {
                FormatError::InvalidValue
            });
        }
        let fallback_n = if sections.len() == 1
            && sections[0].kind != SectionKind::Empty
            && (matches!(
                sections[0].condition,
                Some(Condition {
                    op: ConditionOp::Ge | ConditionOp::Gt,
                    value
                }) if value <= 0.0
            ) || matches!(
                sections[0].condition,
                Some(Condition {
                    op: ConditionOp::Lt | ConditionOp::Le,
                    value
                }) if value < 0.0
            )) {
            n.abs()
        } else {
            n
        };
        return Ok(FormattedDisplay {
            text: format_general_number_impl(
                fallback_n,
                allow_neg_subnormal_general_zero && sections.len() == 1,
            ),
            color_rgb: None,
        });
    };

    let sec = sel.section;
    let abs_n = if sel.use_abs { n.abs() } else { n };
    // P43-T14 (`EXCEL.EXE 20468` `0x00638f23`,
    // `ev_42f7a4b3a2e968a2501a717f4f0e5ad2f383a8d516977cfa9ecf6ee31eaf8a75`):
    // Only built-in `ifmt == 0` bare unbracketed `"General"` (or `""`) emits `"-0"` on non-zero
    // negative subnormals; custom bracket-tagged General (`[$-409]General`, `[Red]General`,
    // `[DBNum1]General`) renders `"0"`.
    let allow_cell_neg_subnormal_general_zero = allow_neg_subnormal_general_zero
        && sections.len() == 1
        && sec.kind == SectionKind::General
        && sec.condition.is_none()
        && !sec.has_bracket_tag
        && sec.calendar_prefix.is_none()
        && sec.tokens.as_slice() == [FormatToken::General];

    let mut rendered = match sec.kind {
        SectionKind::Empty if sec.condition.is_some() => Ok(FormattedDisplay {
            text: format_general_number_for_width_impl(
                if sel.use_abs && !sel.auto_negative {
                    abs_n
                } else {
                    n
                },
                col_width_chars,
                overflow_hash_fill,
                false,
            ),
            color_rgb: sec.color_rgb,
        }),
        SectionKind::Empty => Ok(FormattedDisplay {
            text: if sel.auto_negative {
                "-".to_string()
            } else {
                String::new()
            },
            color_rgb: sec.color_rgb,
        }),
        SectionKind::General => {
            if overflow_hash_fill && col_width_chars == 0 && !allow_cell_neg_subnormal_general_zero
            {
                Ok(FormattedDisplay {
                    text: String::new(),
                    color_rgb: sec.color_rgb,
                })
            } else {
                // P69-T03: Multi-section formats whose positive/zero section is selected with
                // `auto_negative == false` clamp negative subnormals to unsigned `0.0`
                // (`[DBNum1][$-411]General;[DBNum2][$-411]General` -> `"〇"`).
                let gval = if sel.use_abs && !sel.auto_negative {
                    abs_n
                } else if n < 0.0 && n.abs() < f64::MIN_POSITIVE && !sel.auto_negative {
                    0.0
                } else {
                    n
                };
                // P69-T03: Bare `[DBNum4]General` (no explicit locale tag) uses the 255-char
                // fixed-point ASCII General formatter and `#`-fill overflow, whereas explicit
                // `[DBNum4][$-LCID]General` keeps standard scientific `General`.
                let has_dbnum_fixed = sec
                    .dbnum
                    .is_some_and(|d| (1..=3).contains(&d) || (d == 4 && sec.locale_id.is_none()));
                let has_native_nn7 = sec
                    .locale_id
                    .is_some_and(|id| (0x02..=0x13).contains(&((id >> 24) & 0x7F)));
                // P69-T03: `nn7 = 0x09` (Tamil) and `0x11` (Ethiopic) keep ASCII `'0'`, so
                // Excel strips `'-'` on negative subnormal `"-0"` -> `"0"`, whereas all other
                // native digit systems (`0x02..=0x08 | 0x0A..=0x10 | 0x12..=0x13`) substitute a
                // non-ASCII zero glyph and preserve `'-'` (`"-٠"`, `"-०"`, `"-๐"`, etc.).
                let has_native_non_ascii_zero = sec.locale_id.is_some_and(
                    |id| matches!((id >> 24) & 0x7F, 0x02..=0x08 | 0x0A..=0x10 | 0x12..=0x13),
                );
                let text = if let Some((db, loc)) =
                    resolve_effective_dbnum(sec.dbnum, sec.locale_id)
                {
                    let has_nn7 = sec.locale_id.is_some_and(|id| ((id >> 24) & 0x7F) != 0);
                    format_dbnum_general_f64(gval, db, loc, has_dbnum_fixed, has_nn7)
                } else if has_dbnum_fixed {
                    let raw = format_dbnum_ascii_fixed_general_f64(gval, has_native_non_ascii_zero);
                    if has_native_nn7 {
                        apply_native_digit_substitution(&raw, sec.locale_id)
                    } else {
                        raw
                    }
                } else {
                    let raw = format_general_number_for_width_impl(
                        gval,
                        col_width_chars,
                        overflow_hash_fill,
                        allow_cell_neg_subnormal_general_zero || has_native_non_ascii_zero,
                    );
                    if has_native_nn7 {
                        apply_native_digit_substitution(&raw, sec.locale_id)
                    } else {
                        raw
                    }
                };
                Ok(FormattedDisplay {
                    text,
                    color_rgb: sec.color_rgb,
                })
            }
        }
        SectionKind::DateTime => {
            let dt_val = if (date_1904 || flipped_pos) && sel.use_abs {
                abs_n
            } else if n < 0.0 && n.abs() < f64::MIN_POSITIVE && !sel.use_abs && !sel.auto_negative {
                0.0
            } else {
                n
            };
            let dt_neg = date_1904 && sel.auto_negative && n < 0.0;
            let dt_res = if let Some(sys_kind) = sec.system_datetime {
                if let Some(mut sys_sec) = resolve_system_datetime_section(sys_kind) {
                    sys_sec.color_rgb = sec.color_rgb;
                    format_datetime_section(
                        dt_val,
                        dt_neg,
                        sel.use_abs,
                        sel.auto_negative,
                        &sys_sec,
                        col_width_chars,
                        date_1904,
                    )
                } else {
                    format_datetime_section(
                        dt_val,
                        dt_neg,
                        sel.use_abs,
                        sel.auto_negative,
                        sec,
                        col_width_chars,
                        date_1904,
                    )
                }
            } else {
                format_datetime_section(
                    dt_val,
                    dt_neg,
                    sel.use_abs,
                    sel.auto_negative,
                    sec,
                    col_width_chars,
                    date_1904,
                )
            };
            // P51-T11 & P58-T10B: Direct cell display & `format_preview` (`hash_fill_invalid_dates`)
            // render out-of-range 1900 date/time serials (e.g. `-1.0`, `-0.25`, `>2958465`) as
            // column-width-filled `#` strings (`""` when `col_width_chars == 0`) instead of
            // falling back to raw number / error, while `TEXT()` and `format_cell_value` preserve
            // `FormatError::InvalidValue`.
            match dt_res {
                Err(FormatError::OutOfRangeDate) if hash_fill_invalid_dates => {
                    Ok(FormattedDisplay {
                        text: "#".repeat(col_width_chars),
                        color_rgb: sec.color_rgb,
                    })
                }
                other => other,
            }
        }
        // P27-TXT-02 & P59-T08B: Formatting a numeric value against a pure-text `@` section renders
        // signed General without applying `@`-section text literals (`TEXT(42,"""N=""@") -> "42"`,
        // `TEXT(-5,"0;@") -> "-5"`). In worksheet cell display (`overflow_hash_fill`), width `0`
        // unconditionally yields `""` while `w >= 1` applies width-adaptive narrow `General`
        // (`59.25` at `w=1..4` -> `"#"`, `"59"`, `"59"`, `"59.3"`).
        SectionKind::TextOnly => {
            if overflow_hash_fill && col_width_chars == 0 {
                Ok(FormattedDisplay {
                    text: String::new(),
                    color_rgb: sec.color_rgb,
                })
            } else {
                Ok(FormattedDisplay {
                    text: format_general_number_for_width_impl(
                        n,
                        col_width_chars,
                        overflow_hash_fill,
                        false,
                    ),
                    color_rgb: sec.color_rgb,
                })
            }
        }
        SectionKind::Number => {
            if sec.tokens.iter().any(|t| matches!(t, FormatToken::General)) {
                let gval = if sel.use_abs { abs_n } else { n };
                format_general_mixed(gval, sel.auto_negative, sec, col_width_chars)
            } else {
                let val = if sel.use_abs { abs_n } else { n };
                // P65-T05: Direct cell display & `format_preview` (`hash_fill_invalid_dates`)
                // render numeric fraction overflow (e.g. `0 ?/32768` on `0.99999`, `?/1` on
                // `32768`, `?/??` on `1e12`) as `"#".repeat(col_width_chars)` (`""` at width 0),
                // while `TEXT()` returns `#VALUE!`.
                match format_numeric_section(val, sel.auto_negative, n < 0.0, sec, col_width_chars)
                {
                    Err(FormatError::NumericOverflow | FormatError::InvalidValue)
                        if hash_fill_invalid_dates =>
                    {
                        Ok(FormattedDisplay {
                            text: "#".repeat(col_width_chars),
                            color_rgb: sec.color_rgb,
                        })
                    }
                    other => other,
                }
            }
        }
    }?;

    // P28-T24 & P68-T03: Excel numeric/datetime formatter buffer cap is 255 UTF-16 code units;
    // longer outputs (`TEXT(1E+255,"0")`, `TEXT(-2E-253,"[DBNum1][$-411]General")`) fail with
    // `#VALUE!` in `TEXT()` and render `"#".repeat(col_width_chars)` in direct cell display and
    // `format_preview` (`hash_fill_invalid_dates`).
    if crate::formula::excel_formula_xll_calc::excel_str_to_utf16(&rendered.text).len() > 255 {
        if hash_fill_invalid_dates {
            rendered.text = "#".repeat(col_width_chars);
            return Ok(rendered);
        }
        return Err(FormatError::InvalidValue);
    }

    // P56-T09, P58-T10B, P66-T06D, P68-T03 & P69-T03: For explicit-width worksheet cells and
    // `format_preview`, non-General numeric/datetime strings and `[DBNum1..3]`/bare `[DBNum4]`/
    // `[$-27]` `General` strings wider than `col_width_chars * 7` px (Calibri 11pt inner content
    // budget) overflow to `"#".repeat(col_width_chars)` (including `""` at width 0).
    if overflow_hash_fill
        && (matches!(sec.kind, SectionKind::Number | SectionKind::DateTime)
            || (sec.kind == SectionKind::General
                && (sec
                    .dbnum
                    .is_some_and(|d| (1..=3).contains(&d) || (d == 4 && sec.locale_id.is_none()))
                    || resolve_effective_dbnum(sec.dbnum, sec.locale_id).is_some())))
        && !rendered.text.is_empty()
    {
        if col_width_chars == 0 {
            rendered.text.clear();
        } else {
            let has_custom_fill = sec
                .tokens
                .iter()
                .any(|t| matches!(t, FormatToken::FillRepeat(u) if matches!(*u, 0xD83C..=0xD83F | 0xD840..=0xD87F | 0x2550..=0x256C | 0xD835)));
            if !has_custom_fill {
                let text_px = crate::win_locale::measure_calibri11_text_px(&rendered.text)
                    .unwrap_or_else(|| (rendered.text.chars().count() as u32).saturating_mul(7));
                if text_px > effective_avail_px(col_width_chars) {
                    rendered.text = "#".repeat(col_width_chars);
                }
            }
        }
    }

    Ok(rendered)
}

fn format_general_mixed(
    n: f64,
    auto_negative: bool,
    sec: &FormatSection,
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    let mut parts = Vec::new();
    // P38-T07, P39-T07 & P69-T03: Auto-negative sign in a mixed `General` section is suppressed
    // for subnormals (`|n| < f64::MIN_POSITIVE`) under ASCII formatting (`"k0"`), while formats
    // with active CJK DBNum or native `nn7` digit substitution (`0x02..=0x13`) preserve `'-'`
    // on non-zero negative subnormals (`"-k〇"`, `"-k영"`, `"-k٠"`).
    let has_native_non_ascii_zero = sec
        .locale_id
        .is_some_and(|id| matches!((id >> 24) & 0x7F, 0x02..=0x08 | 0x0A..=0x10 | 0x12..=0x13));
    let has_digit_subst =
        resolve_effective_dbnum(sec.dbnum, sec.locale_id).is_some() || has_native_non_ascii_zero;
    let mut prev_was_comma = false;
    let mut prev_was_bare_colon = false;
    let want_auto_neg =
        auto_negative && (n.abs() >= f64::MIN_POSITIVE || (has_digit_subst && n != 0.0));
    let other_non_general_w: usize = if col_width_chars > 0 {
        let mut ow = 0usize;
        let mut pc = false;
        let mut pcol = false;
        let mut has_non_bmp_skip = false;
        let mut has_non_bmp_fill = false;
        let mut prev_was_skip = false;
        let mut skip_count = 0usize;
        let mut slash_count = 0usize;
        for tok in &sec.tokens {
            if !matches!(tok, FormatToken::Literal(_)) {
                pcol = false;
            }
            match tok {
                FormatToken::GroupingOrScaleComma => {
                    if !pc {
                        ow += 1;
                        pc = true;
                    }
                    prev_was_skip = false;
                }
                other => {
                    pc = false;
                    match other {
                        FormatToken::General => {}
                        FormatToken::FillRepeat(ch) => {
                            if *ch >= 0xD800 {
                                has_non_bmp_fill = true;
                            }
                        }
                        FormatToken::SkipWidth(_) => {
                            skip_count += 1;
                        }
                        FormatToken::Slash => {
                            slash_count += 1;
                            ow += 1;
                        }
                        FormatToken::Percent | FormatToken::DecimalPoint => ow += 1,
                        FormatToken::Literal(lit) => {
                            let collapsed = collapse_bare_colons(lit, &mut pcol);
                            ow += crate::formula::excel_formula_xll_calc::excel_str_to_utf16(
                                &collapsed,
                            )
                            .iter()
                            .filter(|&&u| {
                                !matches!(
                                    u,
                                    0x0300..=0x036F
                                        | 0x0591..=0x05C7
                                        | 0x064B..=0x065F
                                        | 0x0670
                                        | 0xDC00..=0xDFFF
                                )
                            })
                            .count();
                        }
                        FormatToken::QuotedLiteral(lit) => {
                            let u16s =
                                crate::formula::excel_formula_xll_calc::excel_str_to_utf16(lit);
                            if prev_was_skip
                                && u16s.first().is_some_and(|u| (0xDC00..=0xDFFF).contains(u))
                            {
                                has_non_bmp_skip = true;
                            }
                            ow += u16s
                                .iter()
                                .filter(|&&u| {
                                    !matches!(
                                        u,
                                        0x0300..=0x036F | 0x0591..=0x05C7 | 0x064B..=0x065F | 0x0670
                                    )
                                })
                                .count();
                        }
                        _ => {}
                    }
                    prev_was_skip = matches!(other, FormatToken::SkipWidth(_));
                }
            }
        }
        if slash_count >= 2 {
            ow = ow.saturating_sub(1);
        }
        if has_non_bmp_skip
            && has_non_bmp_fill
            && (!want_auto_neg || skip_count >= 2)
            && (skip_count >= 2
                || effective_avail_px(col_width_chars)
                    < (col_width_chars as u32).saturating_mul(7).saturating_add(3))
        {
            ow += 1;
        }
        ow + usize::from(want_auto_neg)
    } else {
        0
    };
    let mut suppress_auto_neg = false;
    let mut fitted_general_override: Option<String> = None;
    if col_width_chars > 0
        && resolve_effective_dbnum(sec.dbnum, sec.locale_id).is_none()
        && !sec
            .dbnum
            .is_some_and(|d| (1..=3).contains(&d) || (d == 4 && sec.locale_id.is_none()))
    {
        let has_fill_tok = sec
            .tokens
            .iter()
            .any(|t| matches!(t, FormatToken::FillRepeat(_)));
        let has_skip_tok = sec
            .tokens
            .iter()
            .any(|t| matches!(t, FormatToken::SkipWidth(_)));
        let rem_w = col_width_chars.saturating_sub(other_non_general_w);
        let unsigned_w = if want_auto_neg {
            col_width_chars.saturating_sub(other_non_general_w.saturating_sub(1))
        } else {
            0
        };
        let has_non_quoted_lit = sec.tokens.iter().any(|t| {
            matches!(
                t,
                FormatToken::Literal(_) | FormatToken::Slash | FormatToken::Percent
            )
        });
        let has_math_fill = sec
            .tokens
            .iter()
            .any(|t| matches!(t, FormatToken::FillRepeat(ch) if *ch == 0xD835));
        let has_non_math_prev_fill = has_math_fill
            && sec
                .tokens
                .iter()
                .any(|t| matches!(t, FormatToken::FillRepeat(ch) if *ch != 0xD835));
        let math_ppx_le8 = has_math_fill && !has_non_math_prev_fill && {
            let low_u16 = sec.tokens.iter().find_map(|t| match t {
                FormatToken::QuotedLiteral(q) => {
                    crate::formula::excel_formula_xll_calc::excel_str_to_utf16(q)
                        .first()
                        .copied()
                        .filter(|u| (0xDC00..=0xDFFF).contains(u))
                }
                _ => None,
            });
            low_u16
                .and_then(|low| {
                    let pair =
                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[0xD835, low]);
                    crate::win_locale::measure_calibri11_text_px(&pair)
                })
                .is_some_and(|ppx| ppx <= 8)
        };
        if (has_fill_tok
            || has_skip_tok
            || (want_auto_neg && unsigned_w >= 1 && has_non_quoted_lit))
            && rem_w == 0
        {
            // P97-T05a, P98-T05a & P106-T01/T05: `n` is already `abs_n` when `auto_negative`
            // is true. At `rem_w == 0, unsigned_w >= 1`, Excel follows the exact leading-digit
            // rounding law: subnormals (`< MIN_POSITIVE`) and `1e-4 <= |n| < 0.5` emit `'0'`;
            // `MIN_POSITIVE <= |n| < 1e-4` and `|n| >= 5000` overflow; for `0.5 <= |n| < 5000`,
            // `|n| / 10^floor(log10(|n|)) < 5.0` suppresses `'-'` and emits `'0'`, else overflows.
            let abs_n = n.abs();
            let neg_overflow = if abs_n < f64::MIN_POSITIVE {
                false
            } else if abs_n < 1e-4 || abs_n >= 5000.0 {
                true
            } else if abs_n < 0.5 {
                false
            } else {
                let p = 10f64.powf(abs_n.log10().floor());
                (abs_n / p) >= 5.0
            };
            if math_ppx_le8 && want_auto_neg && col_width_chars == 4 && (0.5..1.5).contains(&abs_n)
            {
                fitted_general_override = Some("1".to_string());
            } else if math_ppx_le8 && col_width_chars == 3 && (abs_n == 0.0 || abs_n >= 1e-4) {
                suppress_auto_neg = want_auto_neg;
                fitted_general_override = Some("0".to_string());
            } else if unsigned_w >= 1 && !neg_overflow {
                suppress_auto_neg = true;
                fitted_general_override = Some("0".to_string());
            } else {
                return Ok(FormattedDisplay {
                    text: "#".repeat(col_width_chars),
                    color_rgb: sec.color_rgb,
                });
            }
        }
        if fitted_general_override.is_none() {
            let is_frac_w = effective_avail_px(col_width_chars)
                >= (col_width_chars as u32).saturating_mul(7).saturating_add(3);
            let has_deva_fill = sec.tokens.iter().any(|t| {
                matches!(
                    t,
                    FormatToken::FillRepeat(ch)
                        if (0x0900..=0x097F).contains(&(*ch as u32))
                )
            });
            // P106-T03: Only apply the Devanagari width reduction when the combining cluster has
            // `step == 0` (`filled_px <= raw_base_px`, e.g., `रौ`); `step > 0` clusters (`ख़`, `जै`,
            // `फू`, `भै`, `लै`, `शू`) use their full `rem_w` budget and overflow naturally.
            let has_deva_step0_fill = has_deva_fill && {
                let mut raw_s = String::from("0");
                let mut fill_s = String::from("0");
                let mut pcol = false;
                for tok in &sec.tokens {
                    if !matches!(tok, FormatToken::Literal(_)) {
                        pcol = false;
                    }
                    match tok {
                        FormatToken::General => {}
                        FormatToken::FillRepeat(ch) => {
                            if let Some(c) = char::from_u32(*ch as u32) {
                                fill_s.push(c);
                            }
                        }
                        FormatToken::Literal(l) => {
                            let c = collapse_bare_colons(l, &mut pcol);
                            raw_s.push_str(&c);
                            fill_s.push_str(&c);
                        }
                        FormatToken::QuotedLiteral(l) => {
                            raw_s.push_str(l);
                            fill_s.push_str(l);
                        }
                        FormatToken::Slash => {
                            raw_s.push('/');
                            fill_s.push('/');
                        }
                        _ => {}
                    }
                }
                let raw_px = crate::win_locale::measure_calibri11_text_px(&raw_s).unwrap_or(0);
                let fill_px =
                    crate::win_locale::measure_calibri11_text_px(&fill_s).unwrap_or(u32::MAX);
                fill_px == raw_px
            };
            let is_thai_step0 = has_fill_tok
                && sec.tokens.iter().any(|t| {
                    matches!(t, FormatToken::FillRepeat(ch) if (0x0E00..=0x0E7F).contains(&(*ch as u32)))
                })
                && {
                    let mut raw_s = String::from("0");
                    let mut fill_s = String::from("0");
                    let mut pcol = false;
                    for tok in &sec.tokens {
                        if !matches!(tok, FormatToken::Literal(_)) {
                            pcol = false;
                        }
                        match tok {
                            FormatToken::General => {}
                            FormatToken::FillRepeat(ch) => {
                                if let Some(c) = char::from_u32(*ch as u32) {
                                    fill_s.push(c);
                                }
                            }
                            FormatToken::Literal(l) => {
                                let c = collapse_bare_colons(l, &mut pcol);
                                raw_s.push_str(&c);
                                fill_s.push_str(&c);
                            }
                            FormatToken::QuotedLiteral(l) => {
                                raw_s.push_str(l);
                                fill_s.push_str(l);
                            }
                            FormatToken::Slash => {
                                raw_s.push('/');
                                fill_s.push('/');
                            }
                            _ => {}
                        }
                    }
                    let raw_px = crate::win_locale::measure_calibri11_text_px(&raw_s).unwrap_or(0);
                    let fill_px =
                        crate::win_locale::measure_calibri11_text_px(&fill_s).unwrap_or(u32::MAX);
                    fill_px <= raw_px
                };
            let eff_rem_w =
                if (is_frac_w && !has_fill_tok && n.abs() >= f64::MIN_POSITIVE && n.abs() < 1e-4)
                    || (is_frac_w
                        && col_width_chars == 8
                        && has_math_fill
                        && !has_non_math_prev_fill
                        && rem_w == 4
                        && n.abs() < 1e4)
                {
                    rem_w.saturating_add(1)
                } else if has_non_math_prev_fill && rem_w >= 2 {
                    rem_w.saturating_sub(2).max(1)
                } else if math_ppx_le8 && !want_auto_neg && col_width_chars == 3 && rem_w == 0 {
                    0
                } else if has_deva_step0_fill && rem_w >= 1 {
                    let mut non_gen_px = 0u32;
                    let mut pcol = false;
                    let mut deva_comb_px = 0u32;
                    for tok in &sec.tokens {
                        if !matches!(tok, FormatToken::Literal(_)) {
                            pcol = false;
                        }
                        match tok {
                            FormatToken::FillRepeat(ch)
                                if (0x0900..=0x097F).contains(&(*ch as u32)) =>
                            {
                                deva_comb_px = deva_comb_px.max(13);
                            }
                            FormatToken::Literal(l) => {
                                let c = collapse_bare_colons(l, &mut pcol);
                                non_gen_px = non_gen_px.saturating_add(
                                    crate::win_locale::measure_calibri11_text_px(&c).unwrap_or(0),
                                );
                            }
                            FormatToken::QuotedLiteral(l) => {
                                non_gen_px = non_gen_px.saturating_add(
                                    crate::win_locale::measure_calibri11_text_px(l).unwrap_or(0),
                                );
                            }
                            FormatToken::Slash => {
                                non_gen_px = non_gen_px.saturating_add(
                                    crate::win_locale::measure_calibri11_text_px("/").unwrap_or(5),
                                );
                            }
                            _ => {}
                        }
                    }
                    let deva_rem_px = effective_avail_px(col_width_chars)
                        .saturating_sub(non_gen_px.max(deva_comb_px));
                    if col_width_chars == 4 && non_gen_px > 0 && deva_rem_px < 20 {
                        0
                    } else if col_width_chars == 5 && non_gen_px > 0 && deva_rem_px < 28 {
                        1
                    } else if deva_rem_px < 29 {
                        rem_w.min(3)
                    } else {
                        rem_w
                    }
                } else {
                    rem_w
                };
            let g_input = if auto_negative { n.abs() } else { n };
            let mut fitted = if !has_fill_tok {
                let mut other_px = 0u32;
                let mut pcol = false;
                for (ti, tok) in sec.tokens.iter().enumerate() {
                    if !matches!(tok, FormatToken::Literal(_)) {
                        pcol = false;
                    }
                    match tok {
                        FormatToken::Literal(l) => {
                            let has_slash_tok =
                                sec.tokens.iter().any(|t| matches!(t, FormatToken::Slash));
                            let c = collapse_bare_colons(l, &mut pcol);
                            if !(has_skip_tok && !has_slash_tok && c == ":") {
                                other_px = other_px.saturating_add(
                                    crate::win_locale::measure_calibri11_text_px(&c).unwrap_or(0),
                                );
                            }
                        }
                        FormatToken::QuotedLiteral(l) => {
                            other_px = other_px.saturating_add(
                                crate::win_locale::measure_calibri11_text_px(l).unwrap_or(0),
                            );
                        }
                        FormatToken::Slash => {
                            other_px = other_px.saturating_add(
                                crate::win_locale::measure_calibri11_text_px("/").unwrap_or(6),
                            );
                        }
                        FormatToken::Percent => {
                            other_px = other_px.saturating_add(
                                crate::win_locale::measure_calibri11_text_px("%").unwrap_or(11),
                            );
                        }
                        FormatToken::SkipWidth(ch) => {
                            let has_sep_lit = sec.tokens.iter().any(|t| {
                                matches!(t, FormatToken::Slash)
                                    || matches!(t, FormatToken::Literal(l) if l.contains(':'))
                            });
                            let next_is_comb = matches!(
                                sec.tokens.get(ti + 1),
                                Some(FormatToken::Literal(l))
                                    if l.chars()
                                        .next()
                                        .is_some_and(|c| (0x0300..=0x036F).contains(&(c as u32)))
                            );
                            if !has_sep_lit && !next_is_comb {
                                other_px = other_px.saturating_add(
                                    crate::win_locale::measure_calibri11_text_px(" ").unwrap_or(3),
                                );
                            } else if has_sep_lit && ch.is_ascii() && !next_is_comb {
                                let has_non_ascii_q = sec.tokens.iter().any(
                                    |t| matches!(t, FormatToken::QuotedLiteral(q) if !q.is_ascii()),
                                );
                                if has_non_ascii_q {
                                    other_px = other_px.saturating_add(
                                        crate::win_locale::measure_calibri11_text_px(" ")
                                            .unwrap_or(3),
                                    );
                                } else {
                                    let mut buf = [0u8; 4];
                                    let s = ch.encode_utf8(&mut buf);
                                    let w_px = crate::win_locale::measure_calibri11_text_px(s)
                                        .unwrap_or(7);
                                    other_px = other_px.saturating_add(w_px.max(7));
                                }
                            }
                        }
                        _ => {}
                    }
                }
                let minus_px = if want_auto_neg {
                    crate::win_locale::measure_calibri11_text_px("-").unwrap_or(5)
                } else {
                    0
                };
                let avail_px = effective_avail_px(col_width_chars);
                let rem_px = avail_px.saturating_sub(other_px.saturating_add(minus_px));
                let is_tiny = (1e-308..=1e-3).contains(&n.abs());
                let is_default_w8 = is_frac_w && col_width_chars == 8;
                let num_w = (rem_px / 7).min(11) as usize;
                let has_sep_lit = sec.tokens.iter().any(|t| {
                    matches!(t, FormatToken::Slash)
                        || matches!(t, FormatToken::Literal(l) if l.contains(':'))
                });
                let use_skip_px_fit = has_skip_tok && !has_sep_lit;
                // Full-string pixel-fit rule for `SkipWidth` mixed `General` formats (P106-T01):
                // Excel counts each `_c` as a 3px space and keeps the full non-scientific `General`
                // string whenever `px(full) + 3 <= rem_px`, otherwise uses `num_w = rem_px / 7`.
                let skip_px_fit = if use_skip_px_fit && other_px.saturating_add(minus_px) < avail_px
                {
                    let full = format_general_number_for_width_impl(g_input, 11, true, false);
                    let full_px =
                        crate::win_locale::measure_calibri11_text_px(&full).unwrap_or(u32::MAX);
                    if !full.is_empty()
                        && !full.contains('E')
                        && !full.bytes().all(|b| b == b'#')
                        && full_px.saturating_add(3) <= rem_px
                    {
                        Some(full)
                    } else {
                        None
                    }
                } else {
                    None
                };
                let mut cand = if let Some(s_cand) = skip_px_fit {
                    s_cand
                } else if is_default_w8 && (n.abs() >= 1e10 || n.abs() >= 9.999e99) {
                    let min_s = if n.abs() >= 9.999e99 { 6usize } else { 5usize };
                    format_general_number_for_width_impl(g_input, min_s.max(num_w), true, false)
                } else if is_default_w8 && n.abs() > 0.0 && n.abs() <= 1e-99 && rem_px >= 35 {
                    format_general_number_for_width_impl(g_input, 6usize.max(num_w), true, false)
                } else if is_default_w8 && n.abs() > 0.0 && n.abs() <= 1e-99 {
                    suppress_auto_neg = want_auto_neg;
                    "0".to_string()
                } else if is_default_w8 && num_w == 0 {
                    if n.abs() > 0.0 && n.abs() <= 1e-4 {
                        suppress_auto_neg = want_auto_neg;
                        "0".to_string()
                    } else {
                        format_general_number_for_width_impl(g_input, 5, true, false)
                    }
                } else {
                    let c =
                        format_general_number_for_width_impl(g_input, num_w.max(1), true, false);
                    if is_default_w8
                        && n.abs() >= 1.0
                        && !c.is_empty()
                        && c.bytes().all(|b| b == b'#')
                    {
                        format_general_number_for_width_impl(g_input, 5, true, false)
                    } else {
                        c
                    }
                };
                let leading_digit_zero_ok = |abs_v: f64| -> bool {
                    if abs_v < f64::MIN_POSITIVE {
                        true
                    } else if abs_v < 1e-4 || abs_v >= 5000.0 {
                        false
                    } else if abs_v < 0.5 {
                        true
                    } else {
                        let p = 10f64.powf(abs_v.log10().floor());
                        (abs_v / p) < 5.0
                    }
                };
                if want_auto_neg && (num_w == 0 || (use_skip_px_fit && cand == "0")) {
                    let zero_px = crate::win_locale::measure_calibri11_text_px("0").unwrap_or(7);
                    let cand_px =
                        crate::win_locale::measure_calibri11_text_px(&cand).unwrap_or(u32::MAX);
                    if (use_skip_px_fit
                        && cand == "0"
                        && other_px.saturating_add(minus_px).saturating_add(cand_px) <= avail_px
                        && n.abs() < 0.5)
                        || (other_px.saturating_add(zero_px) <= avail_px
                            && if has_sep_lit {
                                n.abs() < 1e11 && n.abs() >= 1e-4 && n.abs() < 0.5
                            } else if num_w == 0 {
                                leading_digit_zero_ok(n.abs())
                            } else {
                                n.abs() < f64::MIN_POSITIVE || n.abs() < 0.5
                            })
                    {
                        suppress_auto_neg = true;
                        cand = "0".to_string();
                    } else if is_default_w8 && (n.abs() >= 1e10 || n.abs() >= 9.999e99) {
                        // keep sci cand
                    } else {
                        return Ok(FormattedDisplay {
                            text: "#".repeat(col_width_chars),
                            color_rgb: sec.color_rgb,
                        });
                    }
                } else if !use_skip_px_fit && (1e-4 < n.abs() && n.abs() <= 1e-3) && num_w <= 4 {
                    suppress_auto_neg = want_auto_neg;
                    cand = "0".to_string();
                } else if !use_skip_px_fit && (1e-4 < n.abs() && n.abs() < 1e-3) && num_w == 5 {
                    let sci5 = format_general_number_for_width_impl(g_input, 5, true, false);
                    if sci5.contains('E') {
                        cand = sci5;
                    }
                } else if !use_skip_px_fit && n.abs() < 1e-99 && num_w == 5 {
                    let try6 = format_general_number_for_width_impl(g_input, 6, true, false);
                    if try6.len() == 5 && try6.contains('E') {
                        cand = try6;
                    } else if rem_px >= 40 {
                        let try6_px =
                            crate::win_locale::measure_calibri11_text_px(&try6).unwrap_or(u32::MAX);
                        if try6_px <= rem_px && try6.contains('E') {
                            cand = try6;
                        }
                    }
                }
                if want_auto_neg
                    && !use_skip_px_fit
                    && n.abs() < 1e-99
                    && (35..=39).contains(&rem_px)
                    && (cand == "0" || (!cand.is_empty() && cand.bytes().all(|b| b == b'#')))
                    && !is_default_w8
                {
                    return Ok(FormattedDisplay {
                        text: "#".repeat(col_width_chars),
                        color_rgb: sec.color_rgb,
                    });
                }
                if num_w == 0 || (cand.bytes().all(|b| b == b'#') && !cand.is_empty()) {
                    let zero_px = crate::win_locale::measure_calibri11_text_px("0").unwrap_or(7);
                    if ((!want_auto_neg && n.abs() < 0.5)
                        || (want_auto_neg
                            && !has_sep_lit
                            && if num_w == 0 {
                                leading_digit_zero_ok(n.abs())
                            } else {
                                n.abs() < f64::MIN_POSITIVE || n.abs() < 0.5
                            }))
                        && other_px.saturating_add(zero_px) <= avail_px
                    {
                        suppress_auto_neg = want_auto_neg;
                        cand = "0".to_string();
                    }
                } else if want_auto_neg
                    && !use_skip_px_fit
                    && cand == "0"
                    && rem_px >= 35
                    && is_tiny
                    && !is_default_w8
                {
                    let sci6 = format_general_number_for_width_impl(g_input, 6, true, false);
                    let sci6_px =
                        crate::win_locale::measure_calibri11_text_px(&sci6).unwrap_or(u32::MAX);
                    if sci6.contains('E') && sci6_px <= rem_px {
                        cand = sci6;
                    }
                }
                cand
            } else if has_deva_step0_fill && eff_rem_w == 0 {
                "0".to_string()
            } else if (has_deva_step0_fill || is_thai_step0 || math_ppx_le8)
                && eff_rem_w == 1
                && g_input >= 10.0
            {
                let p10 = 10f64.powf(g_input.log10().floor());
                format!("{:.0}", (g_input / p10).round() * p10)
            } else if math_ppx_le8
                && (col_width_chars == 5 || col_width_chars == 7)
                && want_auto_neg
                && g_input >= 10.0
            {
                let raw = format_general_number_for_width_impl(g_input, eff_rem_w, true, false);
                if (raw.len() == 2 && col_width_chars == 5 && g_input >= 40.0)
                    || (col_width_chars == 7 && (4000.0..10000.0).contains(&g_input))
                {
                    let p10 = 10f64.powf(g_input.log10().floor());
                    format!("{:.0}", (g_input / p10).round() * p10)
                } else {
                    raw
                }
            } else if is_thai_step0
                && col_width_chars == 5
                && want_auto_neg
                && eff_rem_w == 2
                && g_input >= 10.0
            {
                let p10 = 10f64.powf(g_input.log10().floor());
                format!("{:.0}", (g_input / p10).round() * p10)
            } else {
                format_general_number_for_width_impl(g_input, eff_rem_w, true, false)
            };
            // P97-T05a & P100-T03: Suppress auto-negative `'-'` when narrow-width rounding produces
            // `"0"`, and preserve scientific notation (`-2E-308:/`, `-2E-308:xy`, `-abc:2E-308`,
            // `-2E-308:`) whenever `rem_w >= 5`.
            let tiny_handled = !has_fill_tok && (1e-308..=1e-4).contains(&n.abs());
            if !tiny_handled
                && (fitted == "0" || (!fitted.is_empty() && fitted.bytes().all(|b| b == b'#')))
                && want_auto_neg
                && !suppress_auto_neg
                && rem_w >= 4
                && n.abs() >= f64::MIN_POSITIVE
            {
                if rem_w == 4 && n.abs() < 1e-99 && !has_fill_tok && is_frac_w {
                    return Ok(FormattedDisplay {
                        text: "#".repeat(col_width_chars),
                        color_rgb: sec.color_rgb,
                    });
                }
                if rem_w >= 5 {
                    let sci_try = format_general_number_for_width_impl(
                        n.abs(),
                        eff_rem_w.max(6),
                        true,
                        false,
                    );
                    if sci_try.contains('E') {
                        fitted = sci_try;
                    }
                }
            }
            if fitted == "0" && want_auto_neg {
                suppress_auto_neg = true;
            }
            if !fitted.is_empty() && fitted.bytes().all(|b| b == b'#') {
                return Ok(FormattedDisplay {
                    text: "#".repeat(col_width_chars),
                    color_rgb: sec.color_rgb,
                });
            }
            fitted_general_override = Some(fitted);
        }
    }
    if want_auto_neg && !suppress_auto_neg {
        parts.push(RenderedPart::Text("-".to_string()));
    }
    for tok in &sec.tokens {
        if !matches!(tok, FormatToken::Literal(_)) {
            prev_was_bare_colon = false;
        }
        match tok {
            FormatToken::GroupingOrScaleComma => {
                if !prev_was_comma {
                    parts.push(RenderedPart::Text(",".to_string()));
                    prev_was_comma = true;
                }
            }
            other => {
                prev_was_comma = false;
                match other {
                    FormatToken::General => {
                        let has_dbnum_fixed = sec.dbnum.is_some_and(|d| {
                            (1..=3).contains(&d) || (d == 4 && sec.locale_id.is_none())
                        });
                        if let Some((db, loc)) = resolve_effective_dbnum(sec.dbnum, sec.locale_id) {
                            let has_nn7 = sec.locale_id.is_some_and(|id| ((id >> 24) & 0x7F) != 0);
                            parts.push(RenderedPart::Literal(format_dbnum_general_f64(
                                n,
                                db,
                                loc,
                                has_dbnum_fixed,
                                has_nn7,
                            )));
                        } else if has_dbnum_fixed {
                            parts.push(RenderedPart::Text(format_dbnum_ascii_fixed_general_f64(
                                n, false,
                            )));
                        } else if let Some(ref fitted) = fitted_general_override {
                            parts.push(RenderedPart::Text(fitted.clone()));
                        } else {
                            parts.push(RenderedPart::Text(format_general_number(n)));
                        }
                    }
                    FormatToken::Percent => parts.push(RenderedPart::Text("%".to_string())),
                    FormatToken::Literal(lit) => {
                        parts.push(RenderedPart::Literal(collapse_bare_colons(
                            lit,
                            &mut prev_was_bare_colon,
                        )));
                    }
                    FormatToken::QuotedLiteral(lit) => {
                        parts.push(RenderedPart::Literal(lit.clone()));
                    }
                    FormatToken::SkipWidth(_) => parts.push(RenderedPart::Text(" ".to_string())),
                    FormatToken::FillRepeat(ch) => parts.push(RenderedPart::Fill(*ch)),
                    FormatToken::DecimalPoint => parts.push(RenderedPart::Literal(".".to_string())),
                    FormatToken::Slash => parts.push(RenderedPart::Text("/".to_string())),
                    _ => {}
                }
            }
        }
    }
    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
        color_rgb: sec.color_rgb,
    })
}

/// Formats an `f64` using Excel's standard 11-character `General` rule.
pub fn format_general_number(n: f64) -> String {
    format_general_number_impl(n, false)
}

/// P41-T09: Live cell display (`"General"` / `""` 1-section unconditional number format,
/// `0x00638f50` vs `0x00baba69`,
/// `ev_6dbdc65a917a2783e20edaeb1638394ba8b75f70003156cb4fcae8394b7d92e7`,
/// `ev_0954b4e1d345bcd54dfe5510aa4b2c6506f6119af944168d96ea81a1cbe9c864`)
/// emits `"-0"` on non-zero negative subnormals (`-f64::MIN_POSITIVE < n < 0`), while
/// `=TEXT(n, "General")` and multi-section formats keep `"0"`.
pub fn format_general_cell_number(n: f64) -> String {
    format_general_number_impl(n, true)
}

fn format_general_number_impl(n: f64, neg_subnormal_as_minus_zero: bool) -> String {
    if !n.is_finite() {
        return n.to_string();
    }
    if n == 0.0 {
        return "0".to_string();
    }
    let neg = n < 0.0;
    let abs_n = n.abs();

    if abs_n >= 1e11 {
        return format_general_scientific(neg, abs_n);
    }
    if abs_n < f64::MIN_POSITIVE {
        return if neg && neg_subnormal_as_minus_zero {
            "-0".to_string()
        } else {
            "0".to_string()
        };
    }
    if abs_n < 1e-4 {
        // Exact EXCEL.EXE `General` 11-char rule: small numbers `1E-9 <= |x| < 1E-4` stay
        // fixed-point whenever their exact 15-sig-fig fixed representation fits in <= 11 chars
        // (e.g. `1E-5 -> "0.00001"`, `1E-9 -> "0.000000001"`), while longer fixed strings
        // (e.g. `0.0000123456789` -> 15 chars, `1E-10` -> 12 chars) switch to scientific.
        if abs_n >= 1e-9 {
            if let Some((digits, dec_exp)) =
                crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
            {
                let mut trim_len = 15usize;
                while trim_len > 0 && digits[trim_len - 1] == 0 {
                    trim_len -= 1;
                }
                if trim_len > 0 && dec_exp <= 0 {
                    let lead_zeros = (-dec_exp) as usize;
                    let fixed_len = 2 + lead_zeros + trim_len;
                    if fixed_len <= 11 {
                        let mut fixed = String::with_capacity(fixed_len + usize::from(neg));
                        if neg {
                            fixed.push('-');
                        }
                        fixed.push_str("0.");
                        for _ in 0..lead_zeros {
                            fixed.push('0');
                        }
                        for &d in &digits[..trim_len] {
                            fixed.push((b'0' + d) as char);
                        }
                        return fixed;
                    }
                }
            }
        }
        return format_general_scientific(neg, abs_n);
    }

    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return "0".to_string();
    };
    let mut trim_len = 15usize;
    while trim_len > 1 && digits[trim_len - 1] == 0 {
        trim_len -= 1;
    }

    let fitted = if dec_exp > 0 {
        let int_len = dec_exp as usize;
        if int_len > 11 {
            return format_general_scientific(neg, abs_n);
        }
        if trim_len <= int_len {
            let mut s = String::with_capacity(int_len);
            for &d in &digits[..trim_len] {
                s.push((b'0' + d) as char);
            }
            for _ in trim_len..int_len {
                s.push('0');
            }
            s
        } else if trim_len < 11 {
            let mut s = String::with_capacity(trim_len + 1);
            for &d in &digits[..int_len] {
                s.push((b'0' + d) as char);
            }
            s.push('.');
            for &d in &digits[int_len..trim_len] {
                s.push((b'0' + d) as char);
            }
            s
        } else {
            let keep = if int_len < 10 { 10usize } else { int_len };
            let mut buf = digits[..keep].to_vec();
            let mut carry = if keep < 15 && digits[keep] >= 5 {
                1u8
            } else {
                0u8
            };
            for d in buf.iter_mut().rev() {
                if carry == 0 {
                    break;
                }
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                }
            }
            if carry != 0 {
                let new_int_len = int_len + 1;
                if new_int_len > 11 {
                    return format_general_scientific(neg, 1e11);
                }
                let mut s = String::with_capacity(new_int_len);
                s.push('1');
                for _ in 1..new_int_len {
                    s.push('0');
                }
                s
            } else {
                let mut end = buf.len();
                while end > int_len && buf[end - 1] == 0 {
                    end -= 1;
                }
                let mut s = String::with_capacity(end + 1);
                for &d in &buf[..int_len] {
                    s.push((b'0' + d) as char);
                }
                if end > int_len {
                    s.push('.');
                    for &d in &buf[int_len..end] {
                        s.push((b'0' + d) as char);
                    }
                }
                s
            }
        }
    } else {
        let lead_zeros = (-dec_exp) as usize;
        let keep = 9usize.saturating_sub(lead_zeros).max(1);
        if trim_len <= keep {
            let mut s = String::with_capacity(2 + lead_zeros + trim_len);
            s.push_str("0.");
            for _ in 0..lead_zeros {
                s.push('0');
            }
            for &d in &digits[..trim_len] {
                s.push((b'0' + d) as char);
            }
            s
        } else {
            let mut buf = digits[..keep].to_vec();
            let mut carry = if keep < 15 && digits[keep] >= 5 {
                1u8
            } else {
                0u8
            };
            for d in buf.iter_mut().rev() {
                if carry == 0 {
                    break;
                }
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                }
            }
            if carry != 0 {
                if lead_zeros == 0 {
                    "1".to_string()
                } else {
                    let mut s = String::with_capacity(2 + lead_zeros);
                    s.push_str("0.");
                    for _ in 0..(lead_zeros - 1) {
                        s.push('0');
                    }
                    s.push('1');
                    s
                }
            } else {
                let mut end = buf.len();
                while end > 0 && buf[end - 1] == 0 {
                    end -= 1;
                }
                if end == 0 {
                    "0".to_string()
                } else {
                    let mut s = String::with_capacity(2 + lead_zeros + end);
                    s.push_str("0.");
                    for _ in 0..lead_zeros {
                        s.push('0');
                    }
                    for &d in &buf[..end] {
                        s.push((b'0' + d) as char);
                    }
                    s
                }
            }
        }
    };

    if neg && fitted != "0" {
        format!("-{fitted}")
    } else {
        fitted
    }
}

fn format_general_full_scientific(neg: bool, abs_n: f64) -> String {
    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return "0".to_string();
    };
    let exp = dec_exp - 1;
    let mut trim_len = 15usize;
    while trim_len > 1 && digits[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    let mut mant_str = String::with_capacity(trim_len + 1);
    mant_str.push((b'0' + digits[0]) as char);
    if trim_len > 1 {
        mant_str.push('.');
        for &d in &digits[1..trim_len] {
            mant_str.push((b'0' + d) as char);
        }
    }
    let sign = if neg { "-" } else { "" };
    let exp_sign = if exp >= 0 { '+' } else { '-' };
    format!("{sign}{mant_str}E{exp_sign}{:02}", exp.abs())
}

fn format_general_scientific(neg: bool, abs_n: f64) -> String {
    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return "0".to_string();
    };
    let mut exp = dec_exp - 1;
    // Exact EXCEL.EXE 11-char General scientific rule (`0x00638fe9`): `|exp| >= 99` reserves
    // 6 chars (`".E+NNN"`) leaving 5 significant digits (4 fractional); otherwise 5 chars
    // (`".E+NN"`) leaving 6 significant digits (5 fractional).
    let sig_keep: usize = if exp.abs() >= 99 { 5 } else { 6 };
    let mut buf = digits[..sig_keep].to_vec();
    let mut carry = if digits[sig_keep] >= 5 { 1u8 } else { 0u8 };
    for d in buf.iter_mut().rev() {
        if carry == 0 {
            break;
        }
        let s = *d + carry;
        if s >= 10 {
            *d = s - 10;
            carry = 1;
        } else {
            *d = s;
            carry = 0;
        }
    }
    if carry != 0 {
        buf.fill(0);
        buf[0] = 1;
        exp += 1;
    }
    let mut trim_len = buf.len();
    while trim_len > 1 && buf[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    let mut mant_str = String::with_capacity(trim_len + 1);
    mant_str.push((b'0' + buf[0]) as char);
    if trim_len > 1 {
        mant_str.push('.');
        for &d in &buf[1..trim_len] {
            mant_str.push((b'0' + d) as char);
        }
    }
    let sign = if neg { "-" } else { "" };
    let exp_sign = if exp >= 0 { '+' } else { '-' };
    format!("{sign}{mant_str}E{exp_sign}{:02}", exp.abs())
}

fn round_dec15_prefix(digits: &[u8; 15], keep: usize) -> (Vec<u8>, bool) {
    let mut buf = Vec::with_capacity(keep);
    buf.extend_from_slice(&digits[..keep.min(15)]);
    if keep > 15 {
        buf.resize(keep, 0);
    }
    let mut carry = if keep < 15 && digits[keep] >= 5 {
        1u8
    } else {
        0u8
    };
    for d in buf.iter_mut().rev() {
        if carry == 0 {
            break;
        }
        let s = *d + carry;
        if s >= 10 {
            *d = s - 10;
            carry = 1;
        } else {
            *d = s;
            carry = 0;
        }
    }
    (buf, carry != 0)
}

fn format_general_narrow_sci(neg: bool, digits: &[u8; 15], mut exp: i32, w: usize) -> String {
    let sign = if neg { "-" } else { "" };
    let sign_len = usize::from(neg);
    let exp_digits = if exp.abs() < 99 { 2usize } else { 3usize };
    let min_sci = sign_len + 3 + exp_digits;
    if w < min_sci {
        return "#".repeat(w);
    }
    let sig_dec = if w >= min_sci + 2 {
        (w - min_sci - 1).min(14)
    } else {
        0
    };
    let keep = 1 + sig_dec;
    let (buf, carry) = round_dec15_prefix(digits, keep);
    if carry {
        exp += 1;
        let next_exp_digits = if exp.abs() < 100 { 2usize } else { 3usize };
        if w < sign_len + 3 + next_exp_digits {
            return "#".repeat(w);
        }
        let exp_sign = if exp >= 0 { '+' } else { '-' };
        return format!("{sign}1E{exp_sign}{:02}", exp.abs());
    }
    let mut trim_len = buf.len();
    while trim_len > 1 && buf[trim_len - 1] == 0 {
        trim_len -= 1;
    }
    let mut mant = String::with_capacity(trim_len + 1);
    mant.push((b'0' + buf[0]) as char);
    if trim_len > 1 {
        mant.push('.');
        for &d in &buf[1..trim_len] {
            mant.push((b'0' + d) as char);
        }
    }
    let exp_sign = if exp >= 0 { '+' } else { '-' };
    format!("{sign}{mant}E{exp_sign}{:02}", exp.abs())
}

/// P57-T08A (`EXCEL.EXE 20468` `0x00638f23`): Width-adaptive `General` numeric formatter for
/// explicit-width cells and `format_preview`, reducing fractional precision, switching to
/// compact scientific notation, emitting `"0"`/`"-0"` for tiny values, or `#`-filling when
/// even the minimum representation exceeds `col_width_chars`.
pub fn format_general_cell_number_for_width(
    n: f64,
    col_width_chars: usize,
    overflow_hash_fill: bool,
) -> String {
    format_general_number_for_width_impl(n, col_width_chars, overflow_hash_fill, true)
}

#[inline]
fn is_excel_rk_raw(v: f64) -> bool {
    if !v.is_finite() {
        return false;
    }
    if v.fract() == 0.0 && (-536_870_912.0..=536_870_911.0).contains(&v) {
        return true;
    }
    (v.to_bits() & 0x0000_0003_FFFF_FFFF) == 0
}

#[inline]
fn is_excel_rk_number(n: f64) -> bool {
    if is_excel_rk_raw(n) {
        return true;
    }
    let scaled = n * 100.0;
    is_excel_rk_raw(scaled) && (scaled / 100.0) == n
}

fn format_general_number_for_width_impl(
    n: f64,
    col_width_chars: usize,
    overflow_hash_fill: bool,
    allow_neg_subnormal_general_zero: bool,
) -> String {
    // P58-T10B & P59-T08A: At explicit `ColumnWidth = 0`, bare `General` executes Excel 16's
    // fast-path iff `n` is losslessly representable as a 30-bit Excel `RK` value (30-bit signed
    // integer `[-2^29, 2^29-1]` or 30-bit truncated IEEE-754 float, directly or after `* 100`
    // with exact `/ 100` round-trip -> overflow `""`), while non-RK numbers take the slow-path
    // with effective width 1 (`"0"`, `"1"`, or `"#"`; scientific `< 1e-4` -> `"#"`).
    if overflow_hash_fill && col_width_chars == 0 {
        if !n.is_finite() || is_excel_rk_number(n) {
            return String::new();
        }
        if n.abs() < 1e-4 {
            return "#".to_string();
        }
        return format_general_number_for_width_impl(n, 1, true, allow_neg_subnormal_general_zero);
    }
    let full = format_general_number_impl(n, allow_neg_subnormal_general_zero);
    if !overflow_hash_fill || col_width_chars == 0 {
        return full;
    }
    if full.len() <= col_width_chars && !(full.contains("E+99") && col_width_chars <= 9) {
        return full;
    }
    if !n.is_finite() || n == 0.0 {
        return full;
    }
    let neg = n.is_sign_negative();
    let abs_n = n.abs();
    let sign = if neg { "-" } else { "" };
    let sign_len = usize::from(neg);
    let avail = col_width_chars.saturating_sub(sign_len);
    let Some((digits, dec_exp)) = crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_n)
    else {
        return if col_width_chars > sign_len {
            format!("{sign}0")
        } else {
            "#".repeat(col_width_chars)
        };
    };

    if dec_exp > 0 {
        let int_digits = dec_exp as usize;
        if int_digits <= avail && int_digits <= 11 {
            let dec = if avail >= int_digits + 2 {
                avail - int_digits - 1
            } else {
                0
            };
            let keep = int_digits + dec;
            let (buf, carry) = round_dec15_prefix(&digits, keep);
            let body = if carry {
                let mut s = String::with_capacity(int_digits + 1);
                s.push('1');
                for _ in 0..int_digits {
                    s.push('0');
                }
                s
            } else {
                let mut end = buf.len();
                while end > int_digits && buf[end - 1] == 0 {
                    end -= 1;
                }
                let mut s = String::with_capacity(end + 1);
                for &d in &buf[..int_digits] {
                    s.push((b'0' + d) as char);
                }
                if end > int_digits {
                    s.push('.');
                    for &d in &buf[int_digits..end] {
                        s.push((b'0' + d) as char);
                    }
                }
                s
            };
            let candidate = format!("{sign}{body}");
            if candidate.len() <= col_width_chars {
                return candidate;
            }
        }
        format_general_narrow_sci(neg, &digits, dec_exp - 1, col_width_chars)
    } else {
        let exp = dec_exp - 1;
        let lead_zeros = (-dec_exp) as usize;
        let exp_digits = if exp.abs() < 99 { 2usize } else { 3usize };
        let min_sci = sign_len + 3 + exp_digits;
        if exp >= -4 {
            let dec = if avail >= 3 { avail - 2 } else { 0 };
            if dec > lead_zeros {
                let keep = dec - lead_zeros;
                let (buf, carry) = round_dec15_prefix(&digits, keep);
                let body = if carry {
                    if lead_zeros == 0 {
                        "1".to_string()
                    } else {
                        let mut s = String::with_capacity(2 + lead_zeros);
                        s.push_str("0.");
                        for _ in 0..(lead_zeros - 1) {
                            s.push('0');
                        }
                        s.push('1');
                        s
                    }
                } else {
                    let mut end = buf.len();
                    while end > 0 && buf[end - 1] == 0 {
                        end -= 1;
                    }
                    if end == 0 {
                        "0".to_string()
                    } else {
                        let mut s = String::with_capacity(2 + lead_zeros + end);
                        s.push_str("0.");
                        for _ in 0..lead_zeros {
                            s.push('0');
                        }
                        for &d in &buf[..end] {
                            s.push((b'0' + d) as char);
                        }
                        s
                    }
                };
                let candidate = if body == "0" {
                    "0".to_string()
                } else {
                    format!("{sign}{body}")
                };
                if candidate.len() <= col_width_chars {
                    return candidate;
                }
            } else if dec == lead_zeros && avail >= 1 && digits[0] >= 5 && col_width_chars < min_sci
            {
                // P58-T10A & P60-T07: Round half-up to fixed `0.00..1` only when scientific
                // notation does NOT fit in `col_width_chars` (`0.005` at w=4 < 5 -> `"0.01"`,
                // `0.5` at w=1..2 -> `"1"`, `-0.6` at w=2..3 -> `"-1"`, `0.09` at w=3 -> `"0.1"`);
                // once `col_width_chars >= min_sci` (`0.0005` at w=5 >= 5), switch to `"5E-04"`.
                let body = if lead_zeros == 0 {
                    "1".to_string()
                } else {
                    let mut s = String::with_capacity(2 + lead_zeros);
                    s.push_str("0.");
                    for _ in 0..(lead_zeros - 1) {
                        s.push('0');
                    }
                    s.push('1');
                    s
                };
                let candidate = format!("{sign}{body}");
                if candidate.len() <= col_width_chars {
                    return candidate;
                }
            }
        }
        if col_width_chars >= min_sci {
            format_general_narrow_sci(neg, &digits, exp, col_width_chars)
        } else if exp < -99 && col_width_chars == min_sci - 1 {
            "#".repeat(col_width_chars)
        } else if !allow_neg_subnormal_general_zero {
            // P60-T07B: Under `"@"` text format, negative values in `(-1, -1e-4]` that round to
            // `0` at narrow widths render unsigned `"0"` (even at `w=1`), whereas `<= -0.5` at
            // `w=1` (rounds to `"-1"`) and `exp < -4` at `w=1` render `"#"`, and `exp < -4` at
            // `w=2..5` renders unsigned `"0"`.
            if exp >= -4 {
                if lead_zeros == 0 && digits[0] >= 5 && col_width_chars <= sign_len {
                    "#".repeat(col_width_chars)
                } else {
                    "0".to_string()
                }
            } else if col_width_chars > sign_len {
                "0".to_string()
            } else {
                "#".repeat(col_width_chars)
            }
        } else if col_width_chars > sign_len {
            format!("{sign}0")
        } else {
            "#".repeat(col_width_chars)
        }
    }
}

// ============================================================================
// Numeric, Scientific, and Fraction Formatting
// ============================================================================

#[inline]
fn is_digit_placeholder(tok: &FormatToken) -> bool {
    matches!(
        tok,
        FormatToken::DigitZero | FormatToken::DigitHash | FormatToken::DigitQuestion
    )
}

fn format_numeric_section(
    val: f64,
    auto_negative: bool,
    orig_neg: bool,
    sec: &FormatSection,
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    if sec
        .tokens
        .iter()
        .any(|t| matches!(t, FormatToken::Exponent { .. }))
    {
        return format_scientific_section(val, auto_negative, orig_neg, sec, col_width_chars);
    }
    let has_slash_as_fraction = sec
        .tokens
        .iter()
        .position(|t| matches!(t, FormatToken::Slash))
        .is_some_and(|s_idx| {
            let bare_colon_before = sec.tokens[..s_idx]
                .iter()
                .any(|t| matches!(t, FormatToken::Literal(s) if s.contains(':')));
            let has_den = sec.tokens[s_idx + 1..].iter().any(|t| {
                is_digit_placeholder(t)
                    || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
            });
            !(bare_colon_before && !has_den)
        });
    if has_slash_as_fraction && sec.calendar_prefix.is_none() {
        return format_fraction_section(val, auto_negative, sec, col_width_chars);
    }

    let tokens = &sec.tokens;
    let percent_count = tokens
        .iter()
        .filter(|t| matches!(t, FormatToken::Percent))
        .count();

    let dot_idx = tokens
        .iter()
        .position(|t| matches!(t, FormatToken::DecimalPoint));
    let int_end = dot_idx.unwrap_or(tokens.len());

    // Classify commas: grouping (has digits on both sides in integer part) vs trailing scaling.
    // P59-T05C, P60-T05E & P87-T05:
    // - Leading comma run before any digit/placeholder collapses to a single literal `,` (`,,`, `,,0`).
    // - Inside the integer part (`has_int_digit_after`): a comma run sits as thousands grouping
    //   ONLY when immediately bounded by digit placeholders (`0`/`#`/`?`) or bare digits (`1..9`)
    //   on BOTH sides (`0,0`, `#,##`, `0,,0`, `1,2`, `0,1`, `1,0`).
    // - After `.`: a comma followed by a digit placeholder (`0.0,0`, `0.0,,0`, `0.0,"a"0`, `0.,0`,
    //   `.,0`) is swallowed; otherwise it scales by `/1000` (`0.0,`, `0.0,a`, `0.,`, `.,`).
    // - A comma run immediately preceded by a non-digit, non-`.`, non-comma token (`"a"`, `_a`,
    //   `$`, `%`, `:`, `a`) emits a single collapsed literal `,` (`0"a",`, `0,a,`, `0.0"a",0`).
    let tok_ends_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().last().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    let tok_starts_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().next().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    let has_any_int_placeholder = tokens[..int_end].iter().any(is_digit_placeholder);
    let mut has_grouping = false;
    let mut has_bare_digit_grouping = false;
    let mut scale_commas = 0usize;
    let mut comma_is_literal = vec![false; tokens.len()];

    for (idx, tok) in tokens.iter().enumerate() {
        if !matches!(tok, FormatToken::GroupingOrScaleComma) {
            continue;
        }
        let is_first_in_run =
            idx == 0 || !matches!(tokens[idx - 1], FormatToken::GroupingOrScaleComma);
        let mut left = idx;
        while left > 0 && matches!(tokens[left - 1], FormatToken::GroupingOrScaleComma) {
            left -= 1;
        }
        if left == 0 {
            if is_first_in_run {
                comma_is_literal[idx] = true;
            }
            continue;
        }
        let prev = &tokens[left - 1];
        let mut right = idx + 1;
        while right < tokens.len() && matches!(tokens[right], FormatToken::GroupingOrScaleComma) {
            right += 1;
        }
        if idx < int_end {
            let right_in_int = right < int_end;
            let prev_is_ph = is_digit_placeholder(prev);
            let next_is_ph = right_in_int && is_digit_placeholder(&tokens[right]);
            let prev_is_d = tok_ends_with_digit(prev);
            let next_is_d = right_in_int && tok_starts_with_digit(&tokens[right]);
            if prev_is_ph && next_is_ph {
                has_grouping = true;
            } else if prev_is_d && next_is_d {
                // P88-T02: Bare digit `1..9` grouping (e.g. `1,2`, `1,234`, `0,1`, `1,0`, `2,3.4`,
                // `2,345.6`, `2,3.0`): swallow comma, and activate thousands grouping when integer
                // placeholders OR a decimal point are present.
                has_bare_digit_grouping = true;
                if has_any_int_placeholder || dot_idx.is_some() {
                    has_grouping = true;
                }
            } else if prev_is_d {
                // P91-T01, P92-T01b & P93-T01b:
                // - When a comma sits directly before `.` and has a placeholder (`0,.,0`) or no
                //   non-comma separator after `.` (`3,4,.5`, `3,4,.5"a"`), scan `tokens[right..int_end]`
                //   so trailing commas before `.` scale by `/1000`.
                // - When a non-digit, non-comma separator (`"a"`, `_x`, `*x`) precedes a digit or
                //   placeholder after `.` (`3,."a"4`, `3,._x4`, `3,.*x4`, `3,4.,"a"5`, `3,4.,."a"5`,
                //   `3,"a"4.,"b"5`, `0,."a"4`, `0,."a"0`, `?,."a"4`, `3,."a"0`, `3,."a"?`), scan the
                //   full section so `,` before `.` does not scale `/1000`.
                let has_sep_before_digit_after_dot = dot_idx.is_some_and(|di| {
                    let mut saw_sep = false;
                    for t in &tokens[di + 1..] {
                        match t {
                            FormatToken::QuotedLiteral(_)
                            | FormatToken::SkipWidth(_)
                            | FormatToken::FillRepeat(_) => {
                                saw_sep = true;
                            }
                            FormatToken::Literal(s) => {
                                for b in s.bytes() {
                                    if (b'1'..=b'9').contains(&b) {
                                        if saw_sep {
                                            return true;
                                        }
                                    } else if !b.is_ascii_digit() {
                                        saw_sep = true;
                                    }
                                }
                            }
                            t if is_digit_placeholder(t) && saw_sep => {
                                return true;
                            }
                            _ => {}
                        }
                    }
                    false
                });
                let scan_full_no_ph = (!has_any_int_placeholder
                    && (dot_idx.is_none() || right < int_end))
                    || has_sep_before_digit_after_dot;
                let scan_end = if scan_full_no_ph {
                    tokens.len()
                } else {
                    int_end
                };
                let has_digit_after = tokens[right..scan_end].iter().any(|t| {
                    is_digit_placeholder(t)
                        || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
                });
                if !has_digit_after {
                    scale_commas += 1;
                } else {
                    has_bare_digit_grouping = true;
                }
            } else if is_first_in_run {
                comma_is_literal[idx] = true;
                // P91-T01, P92-T01a & P93-T01a: Interleaved literal/escape/skip-width before `,`
                // suppresses `'-'` on zero-rounded values when at least one UNQUOTED bare ASCII
                // digit `1..=9` exists alongside another digit (quoted or unquoted, e.g. `"3",4`,
                // `3"a","4"`, `"0",4`), while quoted-only `"3","4"` / `"3"_,"4"` keep `'-'`.
                let has_unquoted_bare = tokens.iter().any(|t| {
                    matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
                });
                let has_any_digit_before = tokens[..left].iter().any(|t| {
                    matches!(t, FormatToken::Literal(s) | FormatToken::QuotedLiteral(s) if s.bytes().any(|b| b.is_ascii_digit()))
                });
                let has_any_digit_after = tokens[right..].iter().any(|t| {
                    matches!(t, FormatToken::Literal(s) | FormatToken::QuotedLiteral(s) if s.bytes().any(|b| b.is_ascii_digit()))
                });
                if has_unquoted_bare && has_any_digit_before && has_any_digit_after {
                    has_bare_digit_grouping = true;
                }
            }
        } else if matches!(prev, FormatToken::DecimalPoint) {
            // P89-T01, P93-T01b & P99-T01b: Comma directly after `.`: scale `/1000` when
            // immediately before `.` + placeholder (`.,.0`, `.,.00,`) or when no digit/placeholder
            // follows; otherwise swallow (`3,4.,5`, `3,4.,."a"5`).
            let dot_after_has_ph = right < tokens.len()
                && matches!(tokens[right], FormatToken::DecimalPoint)
                && tokens[right + 1..].iter().any(is_digit_placeholder);
            let next_is_d = right < tokens.len()
                && (is_digit_placeholder(&tokens[right])
                    || tok_starts_with_digit(&tokens[right])
                    || tokens[right..].iter().any(|t| {
                        is_digit_placeholder(t)
                            || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
                    }));
            if dot_after_has_ph || !next_is_d {
                scale_commas += 1;
            }
        } else if tok_ends_with_digit(prev) {
            // P88-T02, P99-T01b & P102-T06: Post-decimal comma after digit/placeholder: scale `/1000`
            // when immediately before `.` + placeholder, when no digit/placeholder follows, OR when
            // there is exactly 1 later `.` (`.00,1,.2`, `#,##0.1,.2`, `0.1,2,.3,4`).
            let dot_after_has_ph = right < tokens.len()
                && matches!(tokens[right], FormatToken::DecimalPoint)
                && tokens[right + 1..].iter().any(is_digit_placeholder);
            let dot_count_after = tokens[right..]
                .iter()
                .filter(|t| matches!(t, FormatToken::DecimalPoint))
                .count();
            let has_any_digit_after = tokens[right..]
                .iter()
                .any(|t| is_digit_placeholder(t) || tok_starts_with_digit(t));
            let has_ph_after = tokens[right..].iter().any(is_digit_placeholder);
            let next_is_dot =
                right < tokens.len() && matches!(tokens[right], FormatToken::DecimalPoint);
            let comma_count_after_dot = dot_idx.map_or(0, |di| {
                tokens[di + 1..]
                    .iter()
                    .filter(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    .count()
            });
            let has_comma_dot_seq = tokens[right..].windows(2).any(|w| {
                matches!(w[0], FormatToken::GroupingOrScaleComma)
                    && matches!(w[1], FormatToken::DecimalPoint)
            });
            if dot_after_has_ph
                || !has_any_digit_after
                || (!has_ph_after
                    && ((dot_count_after == 1
                        && (next_is_dot || (comma_count_after_dot == 1 && has_comma_dot_seq)))
                        || (dot_count_after >= 2 && next_is_dot && has_any_int_placeholder)))
            {
                scale_commas += 1;
            }
        } else if is_first_in_run {
            // P102-T06: `.1_x,.2,.3`, `.1*x,.2,.3`, `.1\a,.2,.3`, `."1",.2,.3` have a separator
            // between a post-dot bare digit and the comma -> scale `/1000` AND keep literal `,`.
            let has_unquoted_dot_before = tokens[..left]
                .iter()
                .filter(|t| matches!(t, FormatToken::DecimalPoint))
                .count()
                == 1;
            let has_digit_before = tokens[..left].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::Literal(s) | FormatToken::QuotedLiteral(s)
                        if s.bytes().any(|b| b.is_ascii_digit())
                )
            });
            let dot_count_after = tokens[right..]
                .iter()
                .filter(|t| matches!(t, FormatToken::DecimalPoint))
                .count();
            if has_unquoted_dot_before
                && has_digit_before
                && dot_count_after >= 1
                && dot_idx == Some(0)
            {
                scale_commas += 1;
            }
            comma_is_literal[idx] = true;
        }
    }

    let neg_sign = auto_negative || val < 0.0;
    let mut abs_val = val.abs();
    if percent_count > 0 {
        abs_val *= 100f64.powi(percent_count as i32);
    }
    if scale_commas > 0 {
        abs_val /= 1000f64.powi(scale_commas as i32);
    }
    // P28-T24: Overflow after `%` scaling (`1E+307 * 100 = inf`) fails with `#VALUE!`.
    if !abs_val.is_finite() {
        return Err(FormatError::InvalidValue);
    }

    let frac_placeholders: Vec<&FormatToken> = match dot_idx {
        Some(d_idx) => tokens[d_idx + 1..]
            .iter()
            .filter(|t| is_digit_placeholder(t))
            .collect(),
        None => Vec::new(),
    };
    let frac_len = frac_placeholders.len();

    let (int_digits, frac_digits, is_zero) = split_rounded_decimal(abs_val, frac_len);
    let int_digit_positions: Vec<usize> = tokens[..int_end]
        .iter()
        .enumerate()
        .filter_map(|(idx, t)| is_digit_placeholder(t).then_some(idx))
        .collect();
    // P75-T02, P87-T05 & P88-T05: Pure literal sections (no digit placeholders, no `.`, no bare-digit
    // comma scaling/grouping) preserve `auto_negative` even when `|val|` rounds to `0`, while
    // pure-dot / bare-digit-with-dot / bare-digit-with-comma sections (`.`, `..`, `,.`, `1.2`, `2,`,
    // `2,,`, `2,3`, `2,345`) use `neg_sign && !is_zero` against the scaled value.
    let has_bare_colon_before_dot = dot_idx.is_some_and(|d_i| {
        tokens[..d_i]
            .iter()
            .any(|t| matches!(t, FormatToken::Literal(s) if s.contains(':')))
    });
    let has_unquoted_bare_digit = tokens.iter().any(
        |u| matches!(u, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b))),
    );
    let has_skip_with_bare_digit = int_digit_positions.is_empty()
        && frac_placeholders.is_empty()
        && has_unquoted_bare_digit
        && tokens
            .iter()
            .any(|t| matches!(t, FormatToken::SkipWidth(_)));
    let has_trailing_comma_after_bare_digit = int_digit_positions.is_empty()
        && frac_placeholders.is_empty()
        && tokens.iter().enumerate().any(|(i, t)| {
            matches!(t, FormatToken::GroupingOrScaleComma)
                && tokens[..i].iter().any(|u| {
                    matches!(u, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
                })
        });
    let has_bare_digit_comma_num = int_digit_positions.is_empty()
        && frac_placeholders.is_empty()
        && (scale_commas > 0
            || has_grouping
            || has_bare_digit_grouping
            || has_skip_with_bare_digit
            || has_trailing_comma_after_bare_digit)
        && has_unquoted_bare_digit;
    let has_pure_dot_num = int_digit_positions.is_empty()
        && frac_placeholders.is_empty()
        && dot_idx.is_some()
        && !has_bare_colon_before_dot
        && sec.calendar_prefix.is_none();
    let suppress_dot_int_and_sign = has_pure_dot_num
        && has_bare_digit_comma_num
        && dot_idx.is_some_and(|di| {
            let tail = &tokens[di + 1..];
            let has_comma_dot_seq = tail.windows(2).any(|w| {
                matches!(w[0], FormatToken::GroupingOrScaleComma)
                    && matches!(w[1], FormatToken::DecimalPoint)
            });
            let first_comma = tail
                .iter()
                .position(|t| matches!(t, FormatToken::GroupingOrScaleComma));
            first_comma.is_some_and(|fc| {
                let between = &tail[..fc];
                let clean_between = !between.iter().any(|t| {
                    matches!(
                        t,
                        FormatToken::SkipWidth(_)
                            | FormatToken::QuotedLiteral(_)
                            | FormatToken::FillRepeat(_)
                    )
                });
                let extra_dot_before_comma = between
                    .iter()
                    .any(|t| matches!(t, FormatToken::DecimalPoint));
                (di == 0 && (extra_dot_before_comma || (clean_between && scale_commas == 0)))
                    || (has_comma_dot_seq
                        && tail[fc + 1..]
                            .iter()
                            .filter(|t| matches!(t, FormatToken::DecimalPoint))
                            .count()
                            >= 2)
            })
        });
    let suppress_int_ph_dot_comma = frac_placeholders.is_empty()
        && !int_digit_positions.is_empty()
        && scale_commas == 0
        && dot_idx.is_some_and(|di| {
            let tail = &tokens[di + 1..];
            let has_comma_dot_seq = tail.windows(2).any(|w| {
                matches!(w[0], FormatToken::GroupingOrScaleComma)
                    && matches!(w[1], FormatToken::DecimalPoint)
            });
            has_comma_dot_seq
                && tail
                    .iter()
                    .position(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    .is_some_and(|fc| {
                        fc > 0
                            && tail[fc + 1..]
                                .iter()
                                .filter(|t| matches!(t, FormatToken::DecimalPoint))
                                .count()
                                >= 2
                    })
        });
    if suppress_int_ph_dot_comma {
        let mut parts: Vec<RenderedPart> = Vec::new();
        for (idx, tok) in tokens.iter().enumerate() {
            match tok {
                FormatToken::DigitZero => parts.push(RenderedPart::Text("0".to_string())),
                FormatToken::DigitQuestion => parts.push(RenderedPart::Text(" ".to_string())),
                FormatToken::DigitHash => {}
                FormatToken::DecimalPoint => parts.push(RenderedPart::Text(".".to_string())),
                _ => emit_non_digit_token(tok, comma_is_literal[idx], &mut parts),
            }
        }
        return Ok(FormattedDisplay {
            text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
            color_rgb: sec.color_rgb,
        });
    }
    let show_minus = if int_digit_positions.is_empty() && frac_placeholders.is_empty() {
        if suppress_dot_int_and_sign {
            false
        } else if has_pure_dot_num || has_bare_digit_comma_num {
            neg_sign && !is_zero
        } else {
            auto_negative
        }
    } else {
        neg_sign && !is_zero
    };

    let mut parts: Vec<RenderedPart> = Vec::new();
    let mut minus_inserted = !show_minus;

    if int_digit_positions.is_empty() && frac_placeholders.is_empty() {
        // Pure literal/symbol section (e.g., `"-"`, `"Zero"`, `-`, `.`, `:.`, `1.2`, or standalone `B1`/`B2`).
        let cal_lit = sec.calendar_prefix.is_some();
        let mut emitted_dot_int = false;
        let dot_scale_1000 = has_pure_dot_num
            && has_bare_digit_comma_num
            && !suppress_dot_int_and_sign
            && dot_idx == Some(0)
            && scale_commas == 0;
        let (dot_int_s, dot_is_zero) = if dot_scale_1000 {
            let (di, _, dz) = split_rounded_decimal(abs_val / 1000.0, 0);
            (di, dz)
        } else {
            (int_digits.clone(), is_zero)
        };
        for (idx, tok) in tokens.iter().enumerate() {
            if !minus_inserted {
                parts.push(RenderedPart::Text("-".to_string()));
                minus_inserted = true;
            }
            if cal_lit {
                match tok {
                    FormatToken::Slash => {
                        parts.push(RenderedPart::Text("/".to_string()));
                        continue;
                    }
                    FormatToken::DecimalPoint => {
                        parts.push(RenderedPart::Text(".".to_string()));
                        continue;
                    }
                    _ => {}
                }
            } else if matches!(tok, FormatToken::DecimalPoint) {
                if !emitted_dot_int {
                    if !suppress_dot_int_and_sign
                        && !has_bare_colon_before_dot
                        && !dot_is_zero
                        && !dot_int_s.is_empty()
                    {
                        let out_int = if has_grouping {
                            insert_thousands_commas(&dot_int_s)
                        } else {
                            dot_int_s.clone()
                        };
                        parts.push(RenderedPart::Text(out_int));
                    }
                    emitted_dot_int = true;
                }
                parts.push(RenderedPart::Text(".".to_string()));
                continue;
            }
            emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
        }
        if !minus_inserted {
            parts.push(RenderedPart::Text("-".to_string()));
        }
        return Ok(FormattedDisplay {
            text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
            color_rgb: sec.color_rgb,
        });
    }

    let first_num_tok = int_digit_positions
        .first()
        .copied()
        .or(dot_idx)
        .unwrap_or(tokens.len());
    let last_int_tok = int_digit_positions.last().copied();

    // Prefix tokens before number starts
    for (idx, tok) in tokens[..first_num_tok].iter().enumerate() {
        if !minus_inserted {
            parts.push(RenderedPart::Text("-".to_string()));
            minus_inserted = true;
        }
        emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
    }
    if !minus_inserted {
        parts.push(RenderedPart::Text("-".to_string()));
    }

    // Integer part
    if let Some(last_int_idx) = last_int_tok {
        let has_interleaved_non_comma_literal =
            tokens[first_num_tok..=last_int_idx].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::Literal(_)
                        | FormatToken::QuotedLiteral(_)
                        | FormatToken::SkipWidth(_)
                        | FormatToken::FillRepeat(_)
                        | FormatToken::Percent
                )
            }) || comma_is_literal[first_num_tok..=last_int_idx]
                .iter()
                .any(|&b| b);

        if has_interleaved_non_comma_literal {
            format_interleaved_integer(
                &tokens[first_num_tok..=last_int_idx],
                &comma_is_literal[first_num_tok..=last_int_idx],
                &int_digits,
                has_grouping,
                &mut parts,
            );
        } else {
            let placeholders: Vec<FormatToken> = int_digit_positions
                .iter()
                .map(|&idx| tokens[idx].clone())
                .collect();
            let rendered_int = format_plain_integer(&placeholders, &int_digits, has_grouping);
            if !rendered_int.is_empty() {
                parts.push(RenderedPart::Text(rendered_int));
            }
        }

        // Trailing tokens between last int placeholder and decimal point (e.g. `"K"` or `%` or scaling commas)
        for (offset, tok) in tokens[last_int_idx + 1..int_end].iter().enumerate() {
            let idx = last_int_idx + 1 + offset;
            emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
        }
    } else if !int_digits.is_empty() {
        let rendered_int = if has_grouping {
            insert_thousands_commas(&int_digits)
        } else {
            int_digits.clone()
        };
        parts.push(RenderedPart::Text(rendered_int));
    }

    // Decimal + fractional part + suffix
    // P28-T23: Only the first `.` acts as decimal point; any subsequent `.` tokens are emitted
    // literally in-place within or after the fractional digit stream (`0.0.0`, `0..0`).
    if let Some(d_idx) = dot_idx {
        parts.push(RenderedPart::Text(".".to_string()));
        let last_frac_idx = tokens[d_idx + 1..]
            .iter()
            .rposition(is_digit_placeholder)
            .map(|p| d_idx + 1 + p)
            .unwrap_or(d_idx);
        if !frac_placeholders.is_empty() {
            let rendered_chars = format_fraction_digit_slots(&frac_placeholders, &frac_digits);
            let mut slot_idx = 0usize;
            for (offset, tok) in tokens[d_idx + 1..=last_frac_idx].iter().enumerate() {
                let idx = d_idx + 1 + offset;
                if is_digit_placeholder(tok) {
                    if let Some(ch) = rendered_chars.get(slot_idx).copied().flatten() {
                        parts.push(RenderedPart::Text(ch.to_string()));
                    }
                    slot_idx += 1;
                } else if matches!(tok, FormatToken::DecimalPoint) {
                    parts.push(RenderedPart::Text(".".to_string()));
                } else {
                    emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
                }
            }
        }
        for (offset, tok) in tokens[last_frac_idx + 1..].iter().enumerate() {
            let idx = last_frac_idx + 1 + offset;
            if matches!(tok, FormatToken::DecimalPoint) {
                parts.push(RenderedPart::Text(".".to_string()));
            } else {
                emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
            }
        }
    }

    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
        color_rgb: sec.color_rgb,
    })
}

fn emit_non_digit_token(tok: &FormatToken, comma_literal: bool, parts: &mut Vec<RenderedPart>) {
    match tok {
        FormatToken::Literal(lit) => {
            let mut prev = false;
            parts.push(RenderedPart::Literal(collapse_bare_colons(lit, &mut prev)));
        }
        FormatToken::QuotedLiteral(lit) => {
            parts.push(RenderedPart::Literal(lit.clone()));
        }
        FormatToken::SkipWidth(_) => parts.push(RenderedPart::Text(" ".to_string())),
        FormatToken::FillRepeat(ch) => parts.push(RenderedPart::Fill(*ch)),
        FormatToken::Percent => parts.push(RenderedPart::Text("%".to_string())),
        FormatToken::Slash => parts.push(RenderedPart::Text("/".to_string())),
        FormatToken::GroupingOrScaleComma if comma_literal => {
            parts.push(RenderedPart::Text(",".to_string()));
        }
        _ => {}
    }
}

fn split_rounded_decimal(abs_val: f64, decimals: usize) -> (String, String, bool) {
    // Exact EXCEL.EXE 15-significant-digit decimal conversion (`0x006391fe` -> `0x00797774` ->
    // `0x00797d73`) followed by exact base-10 half-away-from-zero rounding to `decimals` places:
    // matches `TEXT(1.005,"0.00") == "1.01"`, `TEXT(35.855,"0.00") == "35.86"`,
    // `TEXT(0.145,"0.00") == "0.15"`, and `TEXT(100000000000001.5,"0") == "100000000000001"`.
    if !abs_val.is_finite() || abs_val <= 0.0 {
        return (String::new(), "0".repeat(decimals), true);
    }
    let Some((digits, mut dec_exp)) =
        crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_val)
    else {
        return (String::new(), "0".repeat(decimals), true);
    };

    let dec_i32 = decimals.min(1000) as i32;
    let keep = dec_exp + dec_i32;
    if keep < 0 {
        return (String::new(), "0".repeat(decimals), true);
    }
    let mut rounded_digits: Vec<u8> = if keep == 0 {
        if digits[0] >= 5 {
            dec_exp += 1;
            vec![1u8]
        } else {
            return (String::new(), "0".repeat(decimals), true);
        }
    } else if (keep as usize) < 15 {
        let k = keep as usize;
        let mut buf = digits[..k].to_vec();
        if digits[k] >= 5 {
            let mut carry = 1u8;
            for d in buf.iter_mut().rev() {
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                    break;
                }
            }
            if carry > 0 {
                buf.insert(0, 1);
                dec_exp += 1;
            }
        }
        buf
    } else {
        digits.to_vec()
    };

    if rounded_digits.iter().all(|&d| d == 0) {
        return (String::new(), "0".repeat(decimals), true);
    }

    let int_part = if dec_exp <= 0 {
        String::new()
    } else {
        let int_len = dec_exp as usize;
        let mut s = String::with_capacity(int_len);
        for i in 0..int_len {
            let d = rounded_digits.get(i).copied().unwrap_or(0);
            s.push((b'0' + d) as char);
        }
        let trimmed = s.trim_start_matches('0');
        trimmed.to_string()
    };

    let frac_part = if decimals == 0 {
        String::new()
    } else {
        let mut s = String::with_capacity(decimals);
        if dec_exp < 0 {
            let lead_zeros = ((-dec_exp) as usize).min(decimals);
            for _ in 0..lead_zeros {
                s.push('0');
            }
            let rem = decimals - lead_zeros;
            for i in 0..rem {
                let d = rounded_digits.get(i).copied().unwrap_or(0);
                s.push((b'0' + d) as char);
            }
        } else {
            let start = dec_exp as usize;
            // Ensure `rounded_digits` indexing never panics
            let _ = &mut rounded_digits;
            for i in 0..decimals {
                let d = rounded_digits.get(start + i).copied().unwrap_or(0);
                s.push((b'0' + d) as char);
            }
        }
        s
    };

    let zero = int_part.is_empty() && frac_part.bytes().all(|b| b == b'0');
    (int_part, frac_part, zero)
}

fn format_plain_integer(
    placeholders: &[FormatToken],
    int_digits: &str,
    has_grouping: bool,
) -> String {
    let digit_chars: Vec<char> = int_digits.chars().collect();
    let mut d_idx = digit_chars.len();
    let mut slot_pos = 0usize;
    let mut rev_chars: Vec<char> = Vec::with_capacity(placeholders.len().max(d_idx) + 8);

    // P60-T05D & P61-T05B: Walk placeholders right-to-left incrementing `slot_pos` on EVERY digit
    // placeholder (`0`, `#`, `?`) without propagating `0` into `#`/`?` to its right. Each emitted
    // slot at `slot_pos > 0 && slot_pos % 3 == 0` emits `,` (for a real digit or `0`) or `' '`
    // (for a space-padded `?`), matching Excel 16 (`0,???` on 7 -> `"0,  7"`, `0,###` -> `"0,7"`,
    // `?,###0` on 614 -> `" 614"`, `?,##0` on 614 -> `"  614"`).
    for tok in placeholders.iter().rev() {
        match tok {
            FormatToken::DigitZero => {
                if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                    rev_chars.push(',');
                }
                if d_idx > 0 {
                    d_idx -= 1;
                    rev_chars.push(digit_chars[d_idx]);
                } else {
                    rev_chars.push('0');
                }
                slot_pos += 1;
            }
            FormatToken::DigitHash => {
                if d_idx > 0 {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_chars.push(',');
                    }
                    d_idx -= 1;
                    rev_chars.push(digit_chars[d_idx]);
                }
                slot_pos += 1;
            }
            FormatToken::DigitQuestion => {
                if d_idx > 0 {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_chars.push(',');
                    }
                    d_idx -= 1;
                    rev_chars.push(digit_chars[d_idx]);
                } else {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_chars.push(' ');
                    }
                    rev_chars.push(' ');
                }
                slot_pos += 1;
            }
            _ => {}
        }
    }

    while d_idx > 0 {
        if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
            rev_chars.push(',');
        }
        d_idx -= 1;
        rev_chars.push(digit_chars[d_idx]);
        slot_pos += 1;
    }

    rev_chars.into_iter().rev().collect()
}

fn format_interleaved_integer(
    tokens: &[FormatToken],
    comma_is_literal: &[bool],
    int_digits: &str,
    has_grouping: bool,
    out_parts: &mut Vec<RenderedPart>,
) {
    // P59-T05B, P60-T05D/5E & P61-T05B: Walk tokens right-to-left incrementing `slot_pos` on EVERY
    // digit placeholder (`0`, `#`, `?`) without propagating `0` into `#`/`?` to its right
    // (`0,###"-"0` on 7 -> `"0-7"`, on 6148 -> `"06,14-8"`, `0,??"-"0` on 7 -> `"0,  -7"`,
    // `?,###"-"0` on 614 -> `" 61-4"`), and emit literal commas flagged in `comma_is_literal`.
    let digit_chars: Vec<char> = int_digits.chars().collect();
    let mut d_idx = digit_chars.len();
    let mut slot_pos = 0usize;
    let mut rev_parts: Vec<RenderedPart> = Vec::new();

    for (i, tok) in tokens.iter().enumerate().rev() {
        match tok {
            FormatToken::DigitZero => {
                if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                    rev_parts.push(RenderedPart::Text(",".to_string()));
                }
                if d_idx > 0 {
                    d_idx -= 1;
                    rev_parts.push(RenderedPart::Text(digit_chars[d_idx].to_string()));
                } else {
                    rev_parts.push(RenderedPart::Text("0".to_string()));
                }
                slot_pos += 1;
            }
            FormatToken::DigitHash => {
                if d_idx > 0 {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_parts.push(RenderedPart::Text(",".to_string()));
                    }
                    d_idx -= 1;
                    rev_parts.push(RenderedPart::Text(digit_chars[d_idx].to_string()));
                }
                slot_pos += 1;
            }
            FormatToken::DigitQuestion => {
                if d_idx > 0 {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_parts.push(RenderedPart::Text(",".to_string()));
                    }
                    d_idx -= 1;
                    rev_parts.push(RenderedPart::Text(digit_chars[d_idx].to_string()));
                } else {
                    if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
                        rev_parts.push(RenderedPart::Text(" ".to_string()));
                    }
                    rev_parts.push(RenderedPart::Text(" ".to_string()));
                }
                slot_pos += 1;
            }
            FormatToken::GroupingOrScaleComma => {
                if comma_is_literal.get(i).copied().unwrap_or(false) {
                    rev_parts.push(RenderedPart::Literal(",".to_string()));
                }
            }
            FormatToken::Literal(lit) => {
                let mut prev = false;
                rev_parts.push(RenderedPart::Literal(collapse_bare_colons(lit, &mut prev)));
            }
            FormatToken::QuotedLiteral(lit) => {
                rev_parts.push(RenderedPart::Literal(lit.clone()));
            }
            FormatToken::SkipWidth(_) => rev_parts.push(RenderedPart::Text(" ".to_string())),
            FormatToken::FillRepeat(ch) => rev_parts.push(RenderedPart::Fill(*ch)),
            FormatToken::Percent => rev_parts.push(RenderedPart::Text("%".to_string())),
            FormatToken::DecimalPoint => rev_parts.push(RenderedPart::Literal(".".to_string())),
            _ => {}
        }
    }

    while d_idx > 0 {
        if has_grouping && slot_pos > 0 && slot_pos.is_multiple_of(3) {
            rev_parts.push(RenderedPart::Text(",".to_string()));
        }
        d_idx -= 1;
        rev_parts.push(RenderedPart::Text(digit_chars[d_idx].to_string()));
        slot_pos += 1;
    }

    out_parts.extend(rev_parts.into_iter().rev());
}

fn format_fraction_digit_slots(
    placeholders: &[&FormatToken],
    frac_digits: &str,
) -> Vec<Option<char>> {
    let fbytes = frac_digits.as_bytes();
    let mut out = vec![None; placeholders.len()];
    let mut keep_zeros = false;

    for i in (0..placeholders.len()).rev() {
        let ch = fbytes.get(i).copied().unwrap_or(b'0') as char;
        match placeholders[i] {
            FormatToken::DigitZero => {
                // P62-T06B: A `0` placeholder always renders its own digit `ch`, but ONLY turns
                // `keep_zeros = true` for `#`/`?` to its left when `ch != '0'` (`TEXT(7,"0.#0")` ->
                // `"7.0"`, `TEXT(7.05,"0.#0")` -> `"7.05"`, `TEXT(7,"0.?0")` -> `"7. 0"`).
                if ch != '0' {
                    keep_zeros = true;
                }
                out[i] = Some(ch);
            }
            FormatToken::DigitHash => {
                if ch != '0' || keep_zeros {
                    keep_zeros = true;
                    out[i] = Some(ch);
                }
            }
            FormatToken::DigitQuestion => {
                if ch != '0' || keep_zeros {
                    keep_zeros = true;
                    out[i] = Some(ch);
                } else {
                    out[i] = Some(' ');
                }
            }
            _ => {}
        }
    }
    out
}

fn insert_thousands_commas(digits: &str) -> String {
    let len = digits.len();
    if len <= 3 {
        return digits.to_string();
    }
    let mut out = String::with_capacity(len + len / 3);
    for (idx, ch) in digits.chars().enumerate() {
        if idx > 0 && (len - idx).is_multiple_of(3) {
            out.push(',');
        }
        out.push(ch);
    }
    out
}

fn format_scientific_section(
    val: f64,
    auto_negative: bool,
    orig_neg: bool,
    sec: &FormatSection,
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    let tokens = &sec.tokens;
    let Some((exp_idx, exp_char, exp_always_plus)) =
        tokens.iter().enumerate().find_map(|(i, t)| match *t {
            FormatToken::Exponent {
                exp_char,
                always_plus,
            } => Some((i, exp_char, always_plus)),
            _ => None,
        })
    else {
        return Err(FormatError::InvalidValue);
    };

    let dot_idx = tokens[..exp_idx]
        .iter()
        .position(|t| matches!(t, FormatToken::DecimalPoint));
    let int_end = dot_idx.unwrap_or(exp_idx);

    let int_digit_positions: Vec<usize> = tokens[..int_end]
        .iter()
        .enumerate()
        .filter_map(|(i, t)| is_digit_placeholder(t).then_some(i))
        .collect();
    let int_placeholders: Vec<FormatToken> = int_digit_positions
        .iter()
        .map(|&i| tokens[i].clone())
        .collect();
    // P62-T06A & P90-T06: Detect thousands `,` grouping and literal commas inside the scientific
    // integer mantissa (including bare ASCII digits `1..=9` alongside placeholders: `0,3E+0`,
    // `3,0E+0`, `3,4E+0`, `3,4.5E+0`, `3,4.,5E+0`, `1,2,3.4E+0`, `0,###E+00`, `#,##0.00E+00`),
    // while ignoring trailing commas before `E+` (no `/1000` scaling).
    let tok_ends_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().last().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    let tok_contains_bare_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
    };
    let tok_starts_with_digit = |t: &FormatToken| {
        is_digit_placeholder(t)
            || matches!(t, FormatToken::Literal(s) if s.bytes().next().is_some_and(|b| (b'1'..=b'9').contains(&b)))
    };
    // P93-T04a & P96-T02c: Reject scientific sections whose mantissa contains neither a digit
    // placeholder, a bare ASCII digit `1..=9`, nor a `DecimalPoint` (`.E+0`, `.,E+0` are valid;
    // `"3",E+0`, `"3""x",E+0`, `"3","4",E+0` -> `#VALUE!`).
    if !tokens[..exp_idx]
        .iter()
        .any(|t| tok_contains_bare_digit(t) || matches!(t, FormatToken::DecimalPoint))
    {
        return Err(FormatError::InvalidValue);
    }
    let mut has_int_grouping = false;
    let mut comma_is_literal = vec![false; exp_idx];
    for (idx, tok) in tokens[..exp_idx].iter().enumerate() {
        if !matches!(tok, FormatToken::GroupingOrScaleComma) {
            continue;
        }
        if idx < int_end {
            let prev_digit = tokens[..idx].iter().rposition(tok_contains_bare_digit);
            let next_digit = tokens[idx + 1..int_end]
                .iter()
                .position(tok_starts_with_digit)
                .map(|p| idx + 1 + p);
            if let (Some(pd), Some(nd)) = (prev_digit, next_digit) {
                if tokens[pd + 1..nd]
                    .iter()
                    .all(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    && tok_ends_with_digit(&tokens[pd])
                {
                    has_int_grouping = true;
                } else if idx > 0
                    && !tok_ends_with_digit(&tokens[idx - 1])
                    && !matches!(tokens[idx - 1], FormatToken::GroupingOrScaleComma)
                {
                    comma_is_literal[idx] = true;
                }
            } else if prev_digit.is_none()
                && (next_digit.is_some() || (next_digit.is_none() && dot_idx.is_some()))
                && (idx == 0 || !matches!(tokens[idx - 1], FormatToken::GroupingOrScaleComma))
            {
                comma_is_literal[idx] = true;
            } else if prev_digit.is_some()
                && next_digit.is_none()
                && idx > 0
                && !tok_ends_with_digit(&tokens[idx - 1])
                && !matches!(tokens[idx - 1], FormatToken::GroupingOrScaleComma)
            {
                // P92-T04 & P93-T04b: Preserve `,` after a quoted/non-digit literal or trailing
                // space (`3"x",E+0`, `3 ,E+0`, `3 ,,E+0`, `3 ,"x",E+0`) before `E+0`, while keeping
                // bare `3,E+0 -> "3E+0"` swallowed.
                comma_is_literal[idx] = true;
            }
        } else {
            // P91-T05a: Swallow post-decimal commas directly after `.` OR after a bare ASCII digit
            // when followed by a bare digit/placeholder (`0,3.4,5E+0`, `3,4.5,6E+0`).
            let prev_is_dot_or_digit = idx > 0
                && (matches!(tokens[idx - 1], FormatToken::DecimalPoint)
                    || tok_ends_with_digit(&tokens[idx - 1]));
            let next_is_digit = idx + 1 < exp_idx && tok_starts_with_digit(&tokens[idx + 1]);
            if !(prev_is_dot_or_digit && next_is_digit) {
                comma_is_literal[idx] = true;
            }
        }
    }
    let frac_placeholders: Vec<&FormatToken> = match dot_idx {
        Some(d_idx) => tokens[d_idx + 1..exp_idx]
            .iter()
            .filter(|t| is_digit_placeholder(t))
            .collect(),
        None => Vec::new(),
    };
    // P28-T19 & P97-T03: Excel requires at least one exponent digit placeholder or `.` after `E+`/`E-`.
    let exp_dot_tok = tokens[exp_idx + 1..]
        .iter()
        .position(|t| matches!(t, FormatToken::DecimalPoint))
        .map(|p| exp_idx + 1 + p);
    let first_exp_tok = match tokens[exp_idx + 1..]
        .iter()
        .position(is_digit_placeholder)
        .map(|p| exp_idx + 1 + p)
    {
        Some(p) => p,
        None if exp_dot_tok.is_some() => tokens.len(),
        None => return Err(FormatError::InvalidValue),
    };

    let first_mant_tok = tokens[..exp_idx]
        .iter()
        .position(|t| is_digit_placeholder(t) || matches!(t, FormatToken::DecimalPoint))
        .unwrap_or(exp_idx);
    let exp_span_end = exp_dot_tok.unwrap_or(tokens.len());
    let last_exp_tok = tokens[exp_idx + 1..exp_span_end]
        .iter()
        .rposition(is_digit_placeholder)
        .map(|p| exp_idx + 1 + p)
        .unwrap_or(first_exp_tok);

    let neg_sign = auto_negative || val < 0.0;
    let abs_val = val.abs();
    // P90-T06: Bare-digit grouping scientific formats with `.` (`3,4.5E+0`, `1,2,3.4E+0`) are NOT
    // leading-dot formats (`.00E+0`); they align exponents to multiples of `4` and emit integer
    // digits immediately before `.`.
    let no_int_placeholders = int_placeholders.is_empty() && dot_idx.is_some() && !has_int_grouping;
    // P91-T05b: Scientific formats with NO digit placeholders in the mantissa and NO active
    // adjacent bare-digit grouping (`3E+0`, `3"x"E+0`, `3,"a"4E+0`, `3,"a"4,"b"5E+0`,
    // `3,"a"4.5E+0`, `3"a",4E+0`, `3, 4E+0`) emit fixed exponent `E+1` for every nonzero value
    // (`E+0` for zero).
    let fixed_bare_sci_exp1 =
        int_placeholders.is_empty() && frac_placeholders.is_empty() && !has_int_grouping;
    let int_count = int_placeholders.len().max(1);
    let frac_len = frac_placeholders.len();

    let (int_digits, frac_digits, exp_val, is_zero) = if abs_val == 0.0 {
        // P28-T19, P88-T08 & P90-T06: For zero in scientific format, Excel fills every
        // integer-part placeholder (`0`, `#`, `?`) with `'0'`, or `"0000"` (`"0,000E+0"`) when
        // `has_int_grouping && int_count < 4` and placeholders or `.` are present (empty for
        // bare-digit-only `3,4E+0`).
        let z_int = if has_int_grouping && int_count < 4 {
            if !int_placeholders.is_empty() || dot_idx.is_some() {
                "0000".to_string()
            } else {
                String::new()
            }
        } else {
            "0".repeat(int_placeholders.len())
        };
        (z_int, "0".repeat(frac_len), 0i32, true)
    } else if fixed_bare_sci_exp1 {
        let exp = match crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_val) {
            Some((digits, dec_exp)) if digits[0] >= 5 => dec_exp + 1,
            _ => 1i32,
        };
        (String::new(), String::new(), exp, false)
    } else if let Some((digits, dec_exp)) =
        crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_val).or_else(|| {
            // P35-T13 + P39-T07 + P40-T08: Excel's scientific formatter tests the high 16 bits of
            // the original signed IEEE-754 double (`(signed_bits >> 48) != 0`), BEFORE `use_abs`
            // strips sign for 2-/3-section negative branches, so ALL negative subnormals
            // (`orig_neg || neg_sign`) and positive subnormals `>= 2^-1026` take `([0; 15], 0)`
            // (`0.00E-01` / `N:0.00E-01` / `-0.00E-01`).
            let abs_bits = abs_val.to_bits();
            ((abs_bits >> 52) == 0 && (orig_neg || neg_sign || (abs_bits >> 48) != 0))
                .then_some(([0u8; 15], 0i32))
        })
    {
        if no_int_placeholders {
            // P27-TXT-04: Leading-dot scientific format (`.00E+0`): keep 0 integer digits,
            // shift all significant digits after decimal (`1234 -> .12E+4`, `999.96 -> .10E+4`).
            let mut exp = dec_exp;
            let keep = frac_len;
            let mut buf: Vec<u8> = if keep <= 15 {
                digits[..keep].to_vec()
            } else {
                let mut v = Vec::with_capacity(keep);
                v.extend_from_slice(&digits);
                v.resize(keep, 0);
                v
            };
            let mut carry = if keep < 15 && digits[keep] >= 5 {
                1u8
            } else {
                0u8
            };
            for d in buf.iter_mut().rev() {
                if carry == 0 {
                    break;
                }
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                }
            }
            if carry != 0 {
                exp += 1;
                let mut frac_s = String::with_capacity(frac_len);
                if frac_len > 0 {
                    frac_s.push('1');
                    for _ in 1..frac_len {
                        frac_s.push('0');
                    }
                }
                (String::new(), frac_s, exp, false)
            } else {
                let frac_s: String = buf.iter().map(|&d| (b'0' + d) as char).collect();
                (String::new(), frac_s, exp, false)
            }
        } else {
            let mut raw_exp = dec_exp - 1;
            // P88-T08: Scientific formats with integer grouping comma and `< 4` integer
            // placeholders (`0,0E+0`, `0,00E+0`, `0,0,0E+0`, `0,0.0E+0`, `#,0E+0`, `?,0E+0`)
            // align exponents to multiples of `4` and insert a thousands comma when `n_int == 4`.
            let exp_period = if has_int_grouping && int_count < 4 {
                4i32
            } else {
                int_count as i32
            };
            let mut exp = if exp_period > 1 {
                raw_exp.div_euclid(exp_period) * exp_period
            } else {
                raw_exp
            };
            let mut n_int = (raw_exp - exp + 1).max(1) as usize;
            let keep = n_int + frac_len;
            let mut buf: Vec<u8> = if keep <= 15 {
                digits[..keep].to_vec()
            } else {
                let mut v = Vec::with_capacity(keep);
                v.extend_from_slice(&digits);
                v.resize(keep, 0);
                v
            };
            let mut carry = if keep < 15 && digits[keep] >= 5 {
                1u8
            } else {
                0u8
            };
            for d in buf.iter_mut().rev() {
                if carry == 0 {
                    break;
                }
                let s = *d + carry;
                if s >= 10 {
                    *d = s - 10;
                    carry = 1;
                } else {
                    *d = s;
                    carry = 0;
                }
            }
            if carry != 0 {
                raw_exp += 1;
                exp = if exp_period > 1 {
                    raw_exp.div_euclid(exp_period) * exp_period
                } else {
                    raw_exp
                };
                n_int = (raw_exp - exp + 1).max(1) as usize;
                let mut int_s = String::with_capacity(n_int);
                int_s.push('1');
                for _ in 1..n_int {
                    int_s.push('0');
                }
                (int_s, "0".repeat(frac_len), exp, false)
            } else {
                let int_s: String = buf[..n_int].iter().map(|&d| (b'0' + d) as char).collect();
                let frac_s: String = buf[n_int..].iter().map(|&d| (b'0' + d) as char).collect();
                (int_s, frac_s, exp, false)
            }
        }
    } else {
        // P28-T19, P88-T08 & P90-T06: For zero in scientific format, Excel fills every
        // integer-part placeholder (`0`, `#`, `?`) with `'0'`, or `"0000"` (`"0,000E+0"`) when
        // `has_int_grouping && int_count < 4` and placeholders or `.` are present (empty for
        // bare-digit-only `3,4E+0`).
        let z_int = if has_int_grouping && int_count < 4 {
            if !int_placeholders.is_empty() || dot_idx.is_some() {
                "0000".to_string()
            } else {
                String::new()
            }
        } else {
            "0".repeat(int_placeholders.len())
        };
        (z_int, "0".repeat(frac_len), 0i32, true)
    };

    let show_minus = neg_sign && !is_zero;

    let mut parts = Vec::new();
    let mut minus_inserted = !show_minus;
    for (idx, tok) in tokens[..first_mant_tok].iter().enumerate() {
        if !minus_inserted {
            parts.push(RenderedPart::Text("-".to_string()));
            minus_inserted = true;
        }
        emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
    }
    if !minus_inserted {
        parts.push(RenderedPart::Text("-".to_string()));
    }

    if let Some(&last_int_idx) = int_digit_positions.last() {
        let first_int_idx = int_digit_positions[0];
        let has_interleaved_non_comma_literal =
            tokens[first_int_idx..=last_int_idx].iter().any(|t| {
                matches!(
                    t,
                    FormatToken::Literal(_)
                        | FormatToken::QuotedLiteral(_)
                        | FormatToken::SkipWidth(_)
                        | FormatToken::FillRepeat(_)
                        | FormatToken::Percent
                )
            }) || comma_is_literal[first_int_idx..=last_int_idx]
                .iter()
                .any(|&b| b);
        if has_interleaved_non_comma_literal {
            format_interleaved_integer(
                &tokens[first_int_idx..=last_int_idx],
                &comma_is_literal[first_int_idx..=last_int_idx],
                &int_digits,
                has_int_grouping,
                &mut parts,
            );
        } else if has_int_grouping && int_count < 4 && (is_zero || int_digits.len() >= 4) {
            parts.push(RenderedPart::Text(insert_thousands_commas(&int_digits)));
        } else {
            let rendered_int =
                format_plain_integer(&int_placeholders, &int_digits, has_int_grouping);
            if !rendered_int.is_empty() {
                parts.push(RenderedPart::Text(rendered_int));
            }
        }
        for (offset, tok) in tokens[last_int_idx + 1..int_end].iter().enumerate() {
            let idx = last_int_idx + 1 + offset;
            emit_non_digit_token(tok, comma_is_literal[idx], &mut parts);
        }
    } else if !int_digits.is_empty() && dot_idx.is_some() {
        let rendered_int = if has_int_grouping {
            insert_thousands_commas(&int_digits)
        } else {
            int_digits.clone()
        };
        parts.push(RenderedPart::Text(rendered_int));
    }
    if let Some(d_idx) = dot_idx {
        parts.push(RenderedPart::Text(".".to_string()));
        // P63-T06 & P64-T06: Walk raw fraction tokens preserving interleaved literals/escapes/
        // skip-widths/fill-repeats, and emit a single literal `,` when `GroupingOrScaleComma`
        // immediately follows a non-digit, non-comma token (`0.0"a",0E+00` -> `6.4a,5E+06`,
        // `0.0"a",,0E+00` -> `6.4a,5E+06`, while `0.0,0E+00` / `0.0,"a"0E+00` suppress `,`).
        let slots = format_fraction_digit_slots(&frac_placeholders, &frac_digits);
        let mut slot_i = 0usize;
        let mut prev_frac_was_digit = true;
        let mut prev_frac_comma = false;
        for tok in &tokens[d_idx + 1..exp_idx] {
            if is_digit_placeholder(tok) {
                if let Some(Some(ch)) = slots.get(slot_i) {
                    parts.push(RenderedPart::Text(ch.to_string()));
                }
                slot_i += 1;
                prev_frac_was_digit = true;
                prev_frac_comma = false;
            } else if matches!(tok, FormatToken::GroupingOrScaleComma) {
                if !prev_frac_was_digit && !prev_frac_comma {
                    parts.push(RenderedPart::Literal(",".to_string()));
                }
                prev_frac_comma = true;
            } else if matches!(tok, FormatToken::DecimalPoint) {
                parts.push(RenderedPart::Literal(".".to_string()));
                prev_frac_was_digit = true;
                prev_frac_comma = false;
            } else if let FormatToken::Literal(l) = tok {
                prev_frac_was_digit = l.bytes().last().is_some_and(|b| b.is_ascii_digit());
                prev_frac_comma = false;
                let mut prev_c = false;
                parts.push(RenderedPart::Literal(collapse_bare_colons(l, &mut prev_c)));
            } else {
                prev_frac_was_digit = false;
                prev_frac_comma = false;
                emit_non_digit_token(tok, false, &mut parts);
            }
        }
    }

    let exp_sign = if exp_val < 0 {
        "-"
    } else if exp_always_plus {
        "+"
    } else {
        ""
    };
    // P27-TXT-05 & P63-T06: Emit `exp_char`, then any pre-digit tokens (collapsing consecutive `,`
    // into a single literal `,` before `exp_sign`: `0.0E+,00` -> `1.2E,+06`, `0.0E+"x"00` ->
    // `1.2Ex+06`), then `exp_sign`, then interleaved exponent digits (`0.0E+0"x"0` -> `1.2E+0x6`,
    // `0.0E+0"a",0` -> `1.2E+0a,6`, while `0.0E+0,0` -> `1.2E+06`). Always emit `'0'` for zero.
    parts.push(RenderedPart::Text(exp_char.to_string()));
    let pre_exp_end = exp_dot_tok.map_or(first_exp_tok, |d| d.min(first_exp_tok));
    let mut prev_pre_exp_comma = false;
    for tok in &tokens[exp_idx + 1..pre_exp_end] {
        if matches!(tok, FormatToken::GroupingOrScaleComma) {
            if !prev_pre_exp_comma {
                parts.push(RenderedPart::Literal(",".to_string()));
                prev_pre_exp_comma = true;
            }
        } else {
            prev_pre_exp_comma = false;
            emit_non_digit_token(tok, true, &mut parts);
        }
    }
    if !exp_sign.is_empty() {
        parts.push(RenderedPart::Text(exp_sign.to_string()));
    }
    let exp_digits = exp_val.unsigned_abs().to_string();
    let trail_start = if exp_dot_tok.is_some_and(|d| d < first_exp_tok) {
        parts.push(RenderedPart::Text(exp_digits));
        exp_dot_tok.unwrap_or(first_exp_tok)
    } else {
        let exp_span = &tokens[first_exp_tok..=last_exp_tok];
        let mut exp_comma_lit = vec![false; exp_span.len()];
        for i in 1..exp_span.len() {
            if matches!(exp_span[i], FormatToken::GroupingOrScaleComma)
                && !is_digit_placeholder(&exp_span[i - 1])
                && !matches!(exp_span[i - 1], FormatToken::GroupingOrScaleComma)
            {
                exp_comma_lit[i] = true;
            }
        }
        format_interleaved_integer(exp_span, &exp_comma_lit, &exp_digits, false, &mut parts);
        last_exp_tok + 1
    };

    let mut trail_after_digit = true;
    let mut prev_trail_comma = false;
    for tok in &tokens[trail_start..] {
        match tok {
            FormatToken::GroupingOrScaleComma => {
                if !trail_after_digit && !prev_trail_comma {
                    parts.push(RenderedPart::Literal(",".to_string()));
                }
                prev_trail_comma = true;
            }
            FormatToken::DecimalPoint => {
                trail_after_digit = true;
                prev_trail_comma = false;
                parts.push(RenderedPart::Literal(".".to_string()));
            }
            FormatToken::DigitZero => {
                trail_after_digit = true;
                prev_trail_comma = false;
                parts.push(RenderedPart::Text("0".to_string()));
            }
            FormatToken::DigitQuestion => {
                trail_after_digit = true;
                prev_trail_comma = false;
                parts.push(RenderedPart::Text(" ".to_string()));
            }
            FormatToken::DigitHash => {
                trail_after_digit = true;
                prev_trail_comma = false;
            }
            _ => {
                trail_after_digit = false;
                prev_trail_comma = false;
                emit_non_digit_token(tok, true, &mut parts);
            }
        }
    }

    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
        color_rgb: sec.color_rgb,
    })
}

fn format_fraction_section(
    val: f64,
    auto_negative: bool,
    sec: &FormatSection,
    col_width_chars: usize,
) -> Result<FormattedDisplay, FormatError> {
    let tokens = &sec.tokens;
    // P28-T18: Reject multiple `/` tokens in a fraction section (`?/?/?` -> `#VALUE!`).
    let slash_count = tokens
        .iter()
        .filter(|t| matches!(t, FormatToken::Slash))
        .count();
    if slash_count != 1 {
        return Err(FormatError::InvalidValue);
    }
    let Some(slash_idx) = tokens.iter().position(|t| matches!(t, FormatToken::Slash)) else {
        return Err(FormatError::InvalidValue);
    };

    // P64-T05, P76-T04 & P78-T04: Allow non-digit, non-comma tokens (e.g. `%`, literals, spaces in
    // `?%/?`, `?"x"/?`, `?% /?`) between the numerator placeholders and `/`. Also handle Excel's
    // literal-numerator fixed-denominator form (`#"",1/16`, `0"a"\t,2/16`, `#"a"x,2/16`,
    // `0"p"q,r,2/8`, `0x,2/16`) where at least one non-comma, non-date literal/escape token precedes
    // `,` and ASCII digits before `/`: walk past the literal comma(s) and keep those tokens in
    // `num_tail` (`has_lit_numerator = true`).
    let mut num_end = slash_idx;
    while num_end > 0
        && !is_digit_placeholder(&tokens[num_end - 1])
        && !matches!(tokens[num_end - 1], FormatToken::GroupingOrScaleComma)
    {
        num_end -= 1;
    }
    let mut has_lit_numerator = false;
    if num_end >= 1 {
        let mut scan_sep = num_end;
        let mut saw_comma = false;
        let mut saw_non_comma_before_comma = false;
        let mut invalid_tok = false;
        while scan_sep > 0 {
            match &tokens[scan_sep - 1] {
                FormatToken::GroupingOrScaleComma => {
                    saw_comma = true;
                    scan_sep -= 1;
                }
                FormatToken::Literal(_)
                | FormatToken::QuotedLiteral(_)
                | FormatToken::SkipWidth(_)
                | FormatToken::FillRepeat(_)
                | FormatToken::Percent
                | FormatToken::DecimalPoint => {
                    if saw_comma {
                        saw_non_comma_before_comma = true;
                    }
                    scan_sep -= 1;
                }
                t if is_digit_placeholder(t) => break,
                _ => {
                    invalid_tok = true;
                    break;
                }
            }
        }
        if !invalid_tok && saw_comma && scan_sep > 0 && is_digit_placeholder(&tokens[scan_sep - 1])
        {
            let has_bare_num_digit = tokens[num_end..slash_idx].iter().any(
                |t| matches!(t, FormatToken::Literal(l) if l.bytes().any(|b| b.is_ascii_digit())),
            );
            if has_bare_num_digit {
                // P89-T04 & P89-T06a: Accept `0,"x"3/16`, `0,a3/16`, and `0, 3/5` (where a
                // non-comma token sits after `,` before the bare digit numerator); `0,3/16` is
                // already rejected eagerly at parse time.
                let has_non_comma_after_comma = tokens[num_end..slash_idx]
                    .iter()
                    .find(|t| !matches!(t, FormatToken::GroupingOrScaleComma))
                    .is_some_and(|t| match t {
                        FormatToken::Literal(l) => {
                            l.bytes().next().is_some_and(|b| !b.is_ascii_digit())
                        }
                        FormatToken::QuotedLiteral(_)
                        | FormatToken::SkipWidth(_)
                        | FormatToken::FillRepeat(_)
                        | FormatToken::Percent
                        | FormatToken::DecimalPoint => true,
                        _ => false,
                    });
                if saw_non_comma_before_comma || has_non_comma_after_comma {
                    num_end = scan_sep;
                    has_lit_numerator = true;
                }
            } else {
                // P79-T04a: Without bare unquoted ASCII digits before `/`, Excel parses
                // `0"x","2"/8`, `0,"x","2"/8`, `0,"2"/16`, and `0"x","y"/8` as improper fractions
                // with `num_tail` carrying the intervening literals/commas.
                num_end = scan_sep;
            }
        } else if !invalid_tok
            && !saw_comma
            && scan_sep > 0
            && is_digit_placeholder(&tokens[scan_sep - 1])
            && num_end < slash_idx
            && tokens[num_end..slash_idx]
                .iter()
                .any(|t| matches!(t, FormatToken::Literal(l) if l.bytes().any(|b| (b'1'..=b'9').contains(&b))))
        {
            // P88-T07b & P89-T06a/b: Mixed integer + bare-digit literal numerator fraction
            // (`0 2/3`, `# 2/3`, `? 2/3`, `00 2/3`, `0 "x" 2/3`, `0,0 3/5`, `#,##0 3/5`,
            // `0. 3/5`, `0 2/3"x"`).
            num_end = scan_sep;
            has_lit_numerator = true;
        }
    }
    let mut num_start = num_end;
    while num_start > 0 && is_digit_placeholder(&tokens[num_start - 1]) {
        num_start -= 1;
    }
    let num_placeholders = &tokens[num_start..num_end];
    let num_tail = &tokens[num_end..slash_idx];
    // P28-T18, P87-T06, P89-T03 & P89-T05: Require at least one numerator placeholder (`"/4"` ->
    // `#VALUE!`), EXCEPT pure-literal-digit fractions (`1/2`, `2/3,`, `3/5,%%`, `3/5"x",`, `3/0`,
    // `3/00`, `3/05`) which have bare ASCII digits `1..=9` on the numerator side.
    if num_placeholders.is_empty() {
        let has_any_placeholder = tokens[..slash_idx].iter().any(is_digit_placeholder);
        let has_any_comma = tokens[..slash_idx]
            .iter()
            .any(|t| matches!(t, FormatToken::GroupingOrScaleComma));
        let has_bare_num_digit = tokens[..slash_idx].iter().any(|t| {
            matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b)))
        });
        if has_any_placeholder || has_any_comma || !has_bare_num_digit {
            return Err(FormatError::InvalidValue);
        }
        let parsed_lit_den = parse_fraction_denominator(&tokens[slash_idx + 1..], slash_idx + 1)?;
        let pct_count = tokens
            .iter()
            .filter(|t| matches!(t, FormatToken::Percent))
            .count();
        let trailing_after = &tokens[parsed_lit_den.den_end..];
        // P89-T03a, P89-T03b, P91-T03e & P92-T03f: Only contiguous bare commas immediately
        // following the final denominator digit run (`last_den_tok_end`) scale via Excel's
        // `u8`-wrapped exponent `(2*pct_count - 3*comma_count) as u8`, and those exact trailing
        // commas are suppressed from output. For `3/5"a".,` / `3/5"a".,a` (a `DecimalPoint`
        // followed by bare comma(s) and NOT followed immediately by a digit/placeholder/literal
        // digit), those comma(s) also scale by `10^253` while remaining swallowed.
        let (bare_trailing_comma_count, scale_comma_start, scale_comma_end) = {
            let direct_cnt = if parsed_lit_den.ends_with_digit {
                tokens[parsed_lit_den.last_den_tok_end..]
                    .iter()
                    .take_while(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    .count()
            } else {
                0
            };
            if direct_cnt > 0 {
                let s = parsed_lit_den
                    .last_den_tok_end
                    .saturating_sub(parsed_lit_den.den_end);
                (direct_cnt, s, s.saturating_add(direct_cnt))
            } else if let Some(dot_rel) = trailing_after
                .iter()
                .position(|t| matches!(t, FormatToken::DecimalPoint))
                .filter(|&p| {
                    trailing_after[..p]
                        .iter()
                        .all(|t| matches!(t, FormatToken::QuotedLiteral(_)))
                })
            {
                let comma_cnt = trailing_after[dot_rel + 1..]
                    .iter()
                    .take_while(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    .count();
                // P93-T03f: Only scale `3/5"a".,` / `3/5"a".,a` when NOT followed by any
                // digit, placeholder, or literal containing a digit (`3/5"a".,a0` is unscaled).
                let next_has_digit_or_ph = comma_cnt > 0
                    && trailing_after[dot_rel + 1 + comma_cnt..].iter().any(|t| {
                        is_digit_placeholder(t)
                            || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| b.is_ascii_digit()))
                    });
                if comma_cnt > 0 && !next_has_digit_or_ph {
                    (comma_cnt, dot_rel + 1, dot_rel + 1 + comma_cnt)
                } else {
                    (0, 0, 0)
                }
            } else {
                (0, 0, 0)
            }
        };
        let scale_exp = i32::from(
            ((pct_count.saturating_mul(2)) as u8)
                .wrapping_sub(((bare_trailing_comma_count.saturating_mul(3)) & 0xFF) as u8),
        );
        let abs_v = if val == 0.0 {
            0.0
        } else {
            val.abs() * 10f64.powi(scale_exp)
        };
        if !abs_v.is_finite() {
            return Err(FormatError::InvalidValue);
        }
        let (rounds_to_zero, den_display) = if parsed_lit_den.force_zero_den_err {
            if abs_v != 0.0 {
                return Err(FormatError::InvalidValue);
            }
            (
                true,
                parsed_lit_den.fixed_den_raw.clone().unwrap_or_default(),
            )
        } else if let Some(den) = parsed_lit_den.fixed_den {
            // P90-T03a, P92-T03e, P92-T03h & P92-T05: Pass `den` through `u16` low bits
            // `d16 = (den & 0xFFFF) as u16`:
            // - `1..=32_768` stays fixed (overflow `#VALUE!` when `(abs_v * d16).round() > 32767`).
            // - `0` or `32_769..=65_535` (including `3/32769..=3/99999`, `3/5"a",123456`,
            //   `3/5"a",32769`, `3/5"a".`) falls back to continued-fraction approximation with
            //   `max_den_limit = 10^((65536 - d16).min(7))` (`0 -> 10^7`, `65535 -> 10`).
            //   Keep `raw` chars truncated to `q_str.len()` when `q_str.len() <= raw.len()`, or
            //   append `&q_str[raw.len()..]` when `q_str.len() > raw.len()`.
            let d16 = (den & 0xFFFF) as u16;
            if d16 == 0 || d16 > 32_768 {
                let exp = if d16 == 0 {
                    7u32
                } else {
                    (65_536u32 - u32::from(d16)).min(7)
                };
                let max_den_limit = 10u32.pow(exp);
                let (total_n, q) = excel_continued_fraction(abs_v, max_den_limit)?;
                let r0 = total_n == 0;
                let q_str = q.to_string();
                let raw_disp = match &parsed_lit_den.fixed_den_raw {
                    Some(raw) if q_str.len() > raw.len() => {
                        format!("{raw}{}", &q_str[raw.len()..])
                    }
                    Some(raw) => raw[..q_str.len().min(raw.len())].to_string(),
                    None => q_str,
                };
                (r0, raw_disp)
            } else {
                let den_f = f64::from(d16);
                if (abs_v * den_f).round() > 32_767.0 {
                    return Err(FormatError::InvalidValue);
                }
                let r0 = (abs_v * den_f).round() == 0.0;
                // P89-T05, P90-T04 & P91-T03c: Excel 16 writes `den_str.len()` chars from
                // `fixed_den_raw` (truncating leading-zero `3/05 -> "3/0"`, `3/016 -> "3/01"`,
                // `3/0016 -> "3/00"`) and appends `&den_str[raw.len()..]` when a subsequent
                // literal denominator run overwrote `den` with more digits (`3/5"a",16 ->
                // "3/56a,16"`, `3/5"a",123 -> "3/523a,123"`, `3/12"a",345 -> "3/125a,345"`).
                let d_str = d16.to_string();
                let raw_disp = match &parsed_lit_den.fixed_den_raw {
                    Some(raw) if d_str.len() > raw.len() => {
                        format!("{raw}{}", &d_str[raw.len()..])
                    }
                    Some(raw) => raw[..d_str.len().min(raw.len())].to_string(),
                    None => d_str,
                };
                (r0, raw_disp)
            }
        } else {
            // P89-T05: All-zero denominator (`3/0`, `3/00`, `3/000`, `3/0000`) evaluates via
            // continued-fraction approximation with `max_den_limit = 10^den_digits`.
            if parsed_lit_den.den_tokens.is_empty()
                || !parsed_lit_den
                    .den_tokens
                    .iter()
                    .all(|t| matches!(t, FormatToken::DigitZero))
            {
                return Err(FormatError::InvalidValue);
            }
            let max_den_limit = 10u32.pow(parsed_lit_den.den_tokens.len().clamp(1, 6) as u32);
            let (total_n, q) = excel_continued_fraction(abs_v, max_den_limit)?;
            let r0 = total_n == 0;
            let disp = format_fraction_den_tokens(&parsed_lit_den.den_tokens, q);
            (r0, disp)
        };
        let mut parts = Vec::new();
        // P88-T07a: Suppress `'-'` when the fraction rounds to `0` (`-0.1`, `-2^-1022` with `2/3`).
        if (auto_negative || val < 0.0) && !rounds_to_zero {
            parts.push(RenderedPart::Text("-".to_string()));
        }
        for tok in &tokens[..slash_idx] {
            emit_non_digit_token(tok, true, &mut parts);
        }
        parts.push(RenderedPart::Text("/".to_string()));
        for tok in &parsed_lit_den.fixed_den_prefix {
            emit_non_digit_token(tok, true, &mut parts);
        }
        // P90-T08: Emit denominator digits as `Text` so `[DBNum1..3]` / native digit substitution
        // applies (e.g. `[DBNum3][$-411]3/5"x", -> "3/５x,"`).
        parts.push(RenderedPart::Text(den_display));
        if let Some(tail) = &parsed_lit_den.trailing_den_lit {
            parts.push(RenderedPart::Literal(tail.clone()));
        }
        let mut prev_tail_comma = false;
        let mut prev_tail_was_digit = parsed_lit_den.trailing_den_lit.is_none();
        let mut prev_tail_was_dot = false;
        let mut in_tail_frac = false;
        // P92-T03c: Pre-dot state machine (`rem_0h` incremented on `0`/`#`, decremented on `?`
        // emitting `'0'` + `extra += 1`, flushed on next `0`/`#` with `pre_rem += pre_extra`).
        let mut pre_rem: usize = 0;
        let mut pre_extra: usize = 0;
        // P92-T03b & P93-T03c: Post-dot `sim_post_dot` state machine (`147/147` exact match with
        // Excel 16, including `#^r 0^z #` balance rule `|r - z|` and pre-to-post dot transition).
        let mut post_rem: usize = 0;
        let mut post_seen_non0 = false;
        let mut post_prev: Option<u8> = None;
        let mut post_ph_run: usize = 0;
        let mut post_after_ph_z: usize = 0;
        // Pre-dot effective token count for `pre -> post` carryover (verified 14/14 on Excel 16):
        // `0`->1, `00`->2, `000`->3, `0?`->2, `0??`->1, `0?0`->2, `0??0`->3, `0???0`->4, `0#0`->3,
        // `00?0`->3, `00??0`->3, `0a0`->2, `0a00`->3, `#?`->2.
        let mut pre_dot_carry: usize = 0;
        let mut pre_q_seen = false;
        let mut pre_q_run: usize = 0;
        let mut pre_had_ph = false;
        for (ti, tok) in trailing_after.iter().enumerate() {
            if ti >= scale_comma_start && ti < scale_comma_end {
                continue;
            }
            if in_tail_frac && post_after_ph_z > 0 && !matches!(tok, FormatToken::DigitZero) {
                let diff = post_ph_run.abs_diff(post_after_ph_z);
                if diff != 0 {
                    post_rem = diff;
                }
                post_prev = None;
                post_ph_run = 0;
                post_after_ph_z = 0;
            }
            match tok {
                FormatToken::GroupingOrScaleComma => {
                    // P91-T03b, P92-T03f & P93-T03d: Swallow ALL contiguous commas directly
                    // following `.` (`3/5"a".,0`, `3/5"a".,,0`, `3/5"a".,,,0`, `3/5"a",16.,,0`)
                    // OR trailing digit/placeholder (`3/5"q",0,0 -> "3/5q,00"`), while collapsing
                    // post-literal commas (`3/5"a",0 -> "3/5a,0"`, `3/5"p",#0 -> "3/5p,00"`).
                    if !prev_tail_was_digit && !prev_tail_comma && !prev_tail_was_dot {
                        parts.push(RenderedPart::Literal(",".to_string()));
                        prev_tail_comma = true;
                    }
                }
                FormatToken::DigitZero => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = true;
                    prev_tail_was_dot = false;
                    if in_tail_frac {
                        parts.push(RenderedPart::Text("0".to_string()));
                        if post_rem > 0 && post_seen_non0 {
                            post_rem -= 1;
                            if post_rem == 0 {
                                post_prev = None;
                            }
                        } else if !post_seen_non0 || post_prev.is_none() {
                            post_rem += 1;
                            post_prev = Some(b'0');
                            post_seen_non0 = false;
                        } else if matches!(post_prev, Some(b'#') | Some(b'?')) {
                            post_after_ph_z += 1;
                        } else {
                            post_prev = None;
                        }
                    } else {
                        if pre_extra > 0 {
                            parts.push(RenderedPart::Text("0".repeat(pre_extra)));
                            pre_rem += pre_extra;
                            pre_extra = 0;
                        }
                        parts.push(RenderedPart::Text("0".to_string()));
                        pre_rem += 1;
                        if pre_q_seen && pre_q_run > 0 {
                            pre_dot_carry = pre_dot_carry.max(pre_q_run + 1);
                            if pre_q_run == 1 && pre_dot_carry <= 2 {
                                pre_dot_carry = 2;
                            }
                            pre_q_run = 0;
                        } else {
                            pre_dot_carry += 1;
                        }
                        pre_had_ph = true;
                    }
                }
                FormatToken::DigitHash => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = true;
                    prev_tail_was_dot = false;
                    if in_tail_frac {
                        post_seen_non0 = true;
                        if post_rem > 0 {
                            post_rem -= 1;
                            parts.push(RenderedPart::Text("0".to_string()));
                            post_prev = None;
                            post_ph_run = 0;
                        } else if post_prev.is_some_and(|p| p != b'#') {
                            parts.push(RenderedPart::Text("0".to_string()));
                            post_prev = None;
                            post_ph_run = 0;
                        } else {
                            post_ph_run = if post_prev == Some(b'#') {
                                post_ph_run + 1
                            } else {
                                1
                            };
                            post_prev = Some(b'#');
                        }
                    } else {
                        if pre_extra > 0 {
                            parts.push(RenderedPart::Text("0".repeat(pre_extra)));
                            pre_rem += pre_extra;
                            pre_extra = 0;
                        }
                        parts.push(RenderedPart::Text("0".to_string()));
                        pre_rem += 1;
                        pre_dot_carry += 1;
                        pre_had_ph = true;
                    }
                }
                FormatToken::DigitQuestion => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = true;
                    prev_tail_was_dot = false;
                    if in_tail_frac {
                        post_seen_non0 = true;
                        if post_rem > 0 {
                            post_rem -= 1;
                            parts.push(RenderedPart::Text("0".to_string()));
                            post_prev = None;
                            post_ph_run = 0;
                        } else if post_prev.is_some_and(|p| p != b'?') {
                            parts.push(RenderedPart::Text("0".to_string()));
                            post_prev = None;
                            post_ph_run = 0;
                        } else {
                            parts.push(RenderedPart::Text(" ".to_string()));
                            post_ph_run = if post_prev == Some(b'?') {
                                post_ph_run + 1
                            } else {
                                1
                            };
                            post_prev = Some(b'?');
                        }
                    } else if pre_rem > 0 {
                        parts.push(RenderedPart::Text("0".to_string()));
                        pre_extra += 1;
                        pre_rem -= 1;
                        pre_q_seen = true;
                        pre_q_run += 1;
                        if pre_q_run == 1 {
                            pre_dot_carry += 1;
                        } else {
                            pre_dot_carry = pre_dot_carry.saturating_sub(1);
                        }
                        pre_had_ph = true;
                    } else {
                        parts.push(RenderedPart::Text(" ".to_string()));
                        pre_q_seen = true;
                        pre_q_run += 1;
                        pre_dot_carry = pre_dot_carry.saturating_sub(1);
                        pre_had_ph = true;
                    }
                }
                FormatToken::DecimalPoint => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = false;
                    prev_tail_was_dot = true;
                    if in_tail_frac {
                        post_seen_non0 = true;
                        if post_prev.is_some() {
                            post_prev = Some(b'l');
                        }
                    } else {
                        in_tail_frac = true;
                        if pre_had_ph && pre_dot_carry == 1 {
                            post_rem = 0;
                            post_seen_non0 = true;
                            post_prev = Some(b'#');
                        } else if pre_had_ph {
                            post_rem = pre_dot_carry.saturating_sub(2);
                            post_seen_non0 = false;
                            post_prev = None;
                        } else {
                            post_rem = 0;
                            post_seen_non0 = false;
                            post_prev = None;
                        }
                        post_ph_run = 0;
                        post_after_ph_z = 0;
                    }
                    parts.push(RenderedPart::Literal(".".to_string()));
                }
                FormatToken::Literal(lit) => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = lit.bytes().last().is_some_and(|b| b.is_ascii_digit());
                    prev_tail_was_dot = false;
                    if in_tail_frac {
                        post_seen_non0 = true;
                        if post_prev.is_some() {
                            post_prev = Some(b'l');
                        }
                    }
                    let mut prev_c = false;
                    let collapsed = collapse_bare_colons(lit, &mut prev_c);
                    parts.push(RenderedPart::Literal(collapsed));
                }
                FormatToken::QuotedLiteral(lit) => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = false;
                    prev_tail_was_dot = false;
                    if in_tail_frac {
                        post_seen_non0 = true;
                        if post_prev.is_some() {
                            post_prev = Some(b'l');
                        }
                    }
                    parts.push(RenderedPart::Literal(lit.clone()));
                }
                other => {
                    prev_tail_comma = false;
                    prev_tail_was_digit = false;
                    prev_tail_was_dot = false;
                    emit_non_digit_token(other, true, &mut parts);
                }
            }
        }
        return Ok(FormattedDisplay {
            text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
            color_rgb: sec.color_rgb,
        });
    }

    // Denominator: either fixed integer digits (with optional prefix/leading zeros/interleaved
    // literal segments) or variable placeholders (`?`, `#`, `0`).
    let parsed_den = parse_fraction_denominator(&tokens[slash_idx + 1..], slash_idx + 1)?;
    if parsed_den.fixed_den.is_none() && parsed_den.den_tokens.is_empty() {
        return Err(FormatError::InvalidValue);
    }
    let fixed_den = parsed_den.fixed_den;
    let fixed_den_prefix = parsed_den.fixed_den_prefix;
    let fixed_den_raw = parsed_den.fixed_den_raw;
    let den_tokens = parsed_den.den_tokens;
    let den_end = parsed_den.den_end;
    let last_den_tok_end = parsed_den.last_den_tok_end;
    let trailing_den_lit = parsed_den.trailing_den_lit;
    let after_sep_extra = parsed_den.after_sep_extra;

    // Check if there are integer placeholders before `num_start`
    let int_digit_positions: Vec<usize> = if has_lit_numerator {
        tokens[..num_end]
            .iter()
            .enumerate()
            .filter_map(|(i, t)| is_digit_placeholder(t).then_some(i))
            .collect()
    } else {
        tokens[..num_start]
            .iter()
            .enumerate()
            .filter_map(|(i, t)| is_digit_placeholder(t).then_some(i))
            .collect()
    };
    // P28-T17 & P64-T04: Require non-comma separator between integer part and numerator
    // (`"#,##0,?/?` -> `#VALUE!`). Enable thousands grouping ONLY when a `,` sits directly between
    // two digit placeholders (`#,##0` -> true; `0"x",0` / `0,"x"0` -> false), and emit a single
    // literal `,` inside `whole_span` when `,` follows a non-digit, non-comma token (`0"x",0`).
    let (has_int_grouping, invalid_comma_only_sep) = if let (Some(&first_i), Some(&last_i)) =
        (int_digit_positions.first(), int_digit_positions.last())
    {
        let span = &tokens[first_i..=last_i];
        let mut grp = false;
        for i in 1..span.len().saturating_sub(1) {
            if matches!(span[i], FormatToken::GroupingOrScaleComma) {
                let left_digit = span[..i]
                    .iter()
                    .rev()
                    .find(|t| !matches!(t, FormatToken::GroupingOrScaleComma))
                    .is_some_and(is_digit_placeholder);
                let right_digit = span[i + 1..]
                    .iter()
                    .find(|t| !matches!(t, FormatToken::GroupingOrScaleComma))
                    .is_some_and(is_digit_placeholder);
                if left_digit && right_digit {
                    grp = true;
                    break;
                }
            }
        }
        let sep = if has_lit_numerator || last_i + 1 > num_start {
            &[][..]
        } else {
            &tokens[last_i + 1..num_start]
        };
        let only_commas = !sep.is_empty()
            && sep
                .iter()
                .all(|t| matches!(t, FormatToken::GroupingOrScaleComma));
        (grp, only_commas)
    } else {
        (false, false)
    };
    if invalid_comma_only_sep {
        return Err(FormatError::InvalidValue);
    }

    // P64-T05, P65-T05, P66-T05D & P90-T05: Every `%` scales by `10^2`, and `k` bare trailing
    // commas directly following the FINAL denominator digit run (`last_den_tok_end`) subtract `3*k`
    // in Excel's 8-bit scale counter (`((2*pct_count) as u8).wrapping_sub(((3*k) & 0xFF) as u8)`),
    // so e.g. `0,0 3/5,%%` scales by `10^(4-3) = 10^1` and `0. 3/5,` scales by `10^253`.
    let pct_count = tokens
        .iter()
        .filter(|t| matches!(t, FormatToken::Percent))
        .count();
    let (bare_trailing_comma_count, wrap_scale_comma_count) = if parsed_den.ends_with_digit {
        let direct_cnt = tokens[last_den_tok_end..]
            .iter()
            .take_while(|t| matches!(t, FormatToken::GroupingOrScaleComma))
            .count();
        // P98-T03a & P100-T06: In mixed fractions with a `.` in `tokens[den_end..]`, accumulate
        // EVERY comma run immediately before a subsequent `.` OR at end-of-section (e.g.
        // `0 3/5"a".16,.,` -> 2, `.16,.,,` -> 3, `.16,.,,,` -> 4, `.16,.,0,.,` -> 3), even when
        // `direct_cnt > 0` (which only sees the first run).
        let mut post_dot_wrap_commas = 0usize;
        if !int_digit_positions.is_empty() && fixed_den.is_some() {
            let mut seen_d = false;
            let mut ti = den_end;
            while ti < tokens.len() {
                match &tokens[ti] {
                    FormatToken::DecimalPoint => {
                        seen_d = true;
                        ti += 1;
                    }
                    FormatToken::GroupingOrScaleComma if seen_d => {
                        let prev_is_sep = ti > 0
                            && matches!(
                                tokens[ti - 1],
                                FormatToken::SkipWidth(_) | FormatToken::FillRepeat(_)
                            );
                        let start = ti;
                        while ti < tokens.len()
                            && matches!(tokens[ti], FormatToken::GroupingOrScaleComma)
                        {
                            ti += 1;
                        }
                        if !prev_is_sep
                            && (ti == tokens.len()
                                || matches!(tokens[ti], FormatToken::DecimalPoint))
                        {
                            post_dot_wrap_commas += ti - start;
                        }
                    }
                    _ => ti += 1,
                }
            }
        }
        (direct_cnt, direct_cnt.max(post_dot_wrap_commas))
    } else {
        (0, 0)
    };
    let lit_tail_has_dot_early = has_lit_numerator
        && num_tail
            .iter()
            .any(|t| matches!(t, FormatToken::DecimalPoint));
    let mut scaled_val = if pct_count > 0 && wrap_scale_comma_count == 0 {
        val * 100f64.powi(pct_count as i32)
    } else {
        val
    };
    let mut pct_overflowed = !scaled_val.is_finite();
    let neg_sign = auto_negative || scaled_val < 0.0;
    if pct_overflowed {
        scaled_val = 0.0;
    }
    let mut abs_val = scaled_val.abs();

    let has_int_part = !int_digit_positions.is_empty();
    let mut large_whole_digits: Option<String> = None;

    if wrap_scale_comma_count > 0 && abs_val != 0.0 {
        let scale_exp = i32::from(
            ((pct_count.saturating_mul(2)) as u8)
                .wrapping_sub(((wrap_scale_comma_count.saturating_mul(3)) & 0xFF) as u8),
        );
        let scaled_comma = abs_val * 10f64.powi(scale_exp);
        let fixed_d16_overflow = !has_int_part
            && fixed_den.is_some_and(|d| {
                let d16 = (d & 0xFFFF) as u16;
                d16 <= 32_768 && !(scaled_comma * f64::from(d16) * 2.0).is_finite()
            });
        if !scaled_comma.is_finite() || fixed_d16_overflow {
            if has_int_part {
                // P81-T02b: Mixed fractions with trailing scaling commas reset magnitude to 0.0
                // while preserving `neg_sign` when `abs_val * 10^scale_exp` overflows f64.
                abs_val = 0.0;
                pct_overflowed = true;
            } else {
                // P82-T04: Improper fractions that reach `format_fraction_section` (e.g. `[<0]`
                // or default `sec[1]`) and overflow `f64::MAX` reset magnitude to 0.0 (`"0/8"`,
                // `"0/32768"`, `"0/3"`, `"0/6"`).
                abs_val = 0.0;
            }
        } else if let Some((digits, dec_exp)) =
            crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_val)
        {
            let eff_dec_exp = dec_exp.saturating_add(scale_exp);
            if eff_dec_exp > 260 {
                return Err(FormatError::InvalidValue);
            }
            if eff_dec_exp > 15 {
                if !has_int_part {
                    return Err(FormatError::NumericOverflow);
                }
                let int_len = eff_dec_exp as usize;
                // P81-T02c & P90-T05: Excel 16 reserves `[sign] + int_len + frac_slot_w <= 255`.
                // For mixed literal fractions with a `.` in `num_tail` (`0. 3/5,`, `0. 3/5,,`,
                // `0. 3/5,%`), `frac_slot_w` is `pct_count.max(1)`; otherwise include numerator
                // digit slot (`usize::from(has_lit_numerator)`).
                let den_display_w = if let Some(d) = fixed_den {
                    let d16 = (d & 0xFFFF) as u16;
                    if (1..=32_768).contains(&d16) {
                        d16.to_string().len()
                    } else {
                        den_tokens.len().max(1)
                    }
                } else {
                    den_tokens.len()
                };
                let frac_slot_w = if lit_tail_has_dot_early {
                    // P91-T04: Include literal/escape/skip-width characters preceding the first `.`
                    // inside `num_tail` (`0\a.3/5,` -> `1 + 1 = 2`, `0 "a".3/5,` -> `2 + 1 = 3`,
                    // `0. 3/5,` -> `0 + 1 = 1`) in Excel 16's 255-char reservation check.
                    let prefix_w: usize = num_tail
                        .iter()
                        .take_while(|t| !matches!(t, FormatToken::DecimalPoint))
                        .map(|t| match t {
                            FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                l.chars().count()
                            }
                            FormatToken::SkipWidth(_) | FormatToken::Percent => 1,
                            _ => 0,
                        })
                        .sum();
                    prefix_w.saturating_add(pct_count.max(1))
                } else if wrap_scale_comma_count > 0
                    && (bare_trailing_comma_count == 0
                        || tokens[den_end..last_den_tok_end]
                            .iter()
                            .any(|t| matches!(t, FormatToken::DecimalPoint)))
                {
                    // P98-T03a: Post-dot comma wrap scaling (`0 3/5"a".,`, `.,,`, `.16,.#`,
                    // `.,.?`, `.0,,`) allows up to `int_len <= 251` and checks rendered UTF-16
                    // length `<= 255` at `eval.rs:4449` (so `0.001` passes `251..255`, `0.05` fails).
                    if usize::from(neg_sign).saturating_add(int_len) > 251 {
                        return Err(FormatError::InvalidValue);
                    }
                    0usize
                } else {
                    1usize
                        .saturating_add(num_placeholders.len() + usize::from(has_lit_numerator))
                        .saturating_add(1)
                        .saturating_add(den_display_w)
                };
                let total_reserved = usize::from(neg_sign)
                    .saturating_add(int_len)
                    .saturating_add(frac_slot_w);
                if total_reserved > 255 {
                    return Err(FormatError::InvalidValue);
                }
                let mut s = String::with_capacity(int_len);
                for i in 0..int_len {
                    let d = digits.get(i).copied().unwrap_or(0);
                    s.push((b'0' + d) as char);
                }
                large_whole_digits = Some(s);
            } else {
                abs_val = scaled_comma;
            }
        }
    } else if has_int_part && abs_val >= 1e15 {
        // P65-T05: Mixed fractions with `|val| >= 1e15` (`1E+20`, `1E+50`, `1E+200`) have exact
        // integer value (`frac == 0`) and format their whole part via `excel_f64_to_dec15`
        // (never truncating via `as u64`).
        if let Some((digits, dec_exp)) =
            crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(abs_val)
        {
            if dec_exp > 260 {
                return Err(FormatError::InvalidValue);
            }
            if dec_exp > 15 {
                let int_len = dec_exp as usize;
                let mut s = String::with_capacity(int_len);
                for i in 0..int_len {
                    let d = digits.get(i).copied().unwrap_or(0);
                    s.push((b'0' + d) as char);
                }
                large_whole_digits = Some(s);
            }
        }
    }

    if !has_int_part
        && bare_trailing_comma_count == 0
        && fixed_den.is_some_and(|d| {
            let d16 = (d & 0xFFFF) as u16;
            d16 <= 32_768 && !(abs_val * f64::from(d16) * 2.0).is_finite()
        })
    {
        abs_val = 0.0;
    }

    let (mut whole, frac) = if large_whole_digits.is_some() {
        (0u64, 0.0f64)
    } else {
        let w = abs_val.trunc();
        if !has_int_part && w >= (i32::MAX as f64) {
            return Err(FormatError::NumericOverflow);
        }
        let wu = w as u64;
        (wu, abs_val - w)
    };

    // P28-T18, P63-T05, P64-T03, P65-T05 & P66-T04:
    // - Fixed denominators `d` wrap through 16 bits (`d16 = (d & 0xFFFF) as u16`):
    //   - `1..=32768`: fixed denominator `d_eff = d16` with signed 16-bit numerator cap `<= 32767`
    //     (`NumericOverflow` -> `#VALUE!` in `TEXT()`, `"#".repeat(col_width)` in cell `.Text`).
    //   - `0` (e.g. `?/65536` or `?/16"x"0`) or `32769..=65535`: variable denominator with
    //     `max_den_limit = 10^((65536 - d16).min(7))` (`10_000_000` for `d16 == 0`).
    // - Variable denominators delegate directly to `excel_continued_fraction` (exact port of
    //   `EXCEL.EXE 20468 0x00ccb8b7`: `MulDiv(p1, a, 1)` signed-i32 overflow guard with unsigned
    //   32-bit `p2 = p0 + MulDiv(p1, a, 1)` allowing improper numerators up to `4_294_967_293`).
    let (num, den) = if (parsed_den.force_zero_den_err && wrap_scale_comma_count == 0)
        || parsed_den.force_quoted_dot_comma_err
    {
        if abs_val != 0.0 {
            return Err(FormatError::NumericOverflow);
        }
        (0, 1)
    } else if let Some(d) = fixed_den {
        let d16 = (d & 0xFFFF) as u16;
        if (1..=32_768).contains(&d16) {
            let d_eff = u64::from(d16);
            if large_whole_digits.is_some() {
                if !has_int_part {
                    return Err(FormatError::NumericOverflow);
                }
                (0, d_eff)
            } else {
                let raw_n = (frac * (d_eff as f64)).round() as u64;
                if raw_n > 32_767 {
                    return Err(FormatError::NumericOverflow);
                }
                let mut n = raw_n;
                if n >= d_eff {
                    whole = whole.saturating_add(n / d_eff);
                    n %= d_eff;
                }
                if !has_int_part {
                    let total_num = whole.saturating_mul(d_eff).saturating_add(n);
                    if total_num > 32_767 {
                        return Err(FormatError::NumericOverflow);
                    }
                }
                (n, d_eff)
            }
        } else if large_whole_digits.is_some() {
            (0, 1)
        } else {
            let dig = if d16 == 0 {
                7u32
            } else {
                (65_536u32 - u32::from(d16)).min(7)
            };
            let max_den_limit = 10u32.pow(dig);
            if has_int_part {
                let (n, q) = excel_continued_fraction(frac, max_den_limit)?;
                if n == q {
                    whole = whole.saturating_add(1);
                    (0, 1)
                } else {
                    (n, q)
                }
            } else {
                let (total_n, q) = excel_continued_fraction(abs_val, max_den_limit)?;
                whole = 0;
                (total_n, q)
            }
        }
    } else if large_whole_digits.is_some() {
        (0, 1)
    } else {
        let primary_den_count =
            den_tokens
                .iter()
                .position(is_digit_placeholder)
                .map_or(0, |first_d| {
                    den_tokens[first_d..]
                        .iter()
                        .take_while(|t| is_digit_placeholder(t))
                        .count()
                });
        let max_den_limit = 10u32.pow(primary_den_count.clamp(1, 6) as u32);
        if has_int_part {
            let (n, d) = excel_continued_fraction(frac, max_den_limit)?;
            if n == d {
                whole = whole.saturating_add(1);
                (0, 1)
            } else {
                (n, d)
            }
        } else {
            let (total_n, d) = excel_continued_fraction(abs_val, max_den_limit)?;
            whole = 0;
            (total_n, d)
        }
    };

    let num_has_question = num_placeholders
        .iter()
        .any(|t| matches!(t, FormatToken::DigitQuestion));
    let whole_has_question_early = int_digit_positions
        .iter()
        .any(|&idx| matches!(tokens[idx], FormatToken::DigitQuestion));
    let has_any_question = whole_has_question_early || num_has_question;

    let sep_has_dot_any = lit_tail_has_dot_early
        || (!has_lit_numerator
            && int_digit_positions.last().is_some_and(|&li| {
                tokens[li + 1..num_start]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DecimalPoint))
            }));

    let emit_den_parts = |den_val: u64, out_parts: &mut Vec<RenderedPart>| {
        if let Some(raw_lit) = &fixed_den_raw {
            for tok in &fixed_den_prefix {
                emit_non_digit_token(tok, true, out_parts);
            }
            let dlen = den_val.to_string().len().min(raw_lit.len());
            let mut s = raw_lit[..dlen].to_string();
            // P74-T04 & P74-T06: Fixed-denominator trailing space padding only applies when a
            // `?` placeholder is present in the whole or numerator part (`# ?/99999"end"` ->
            // `" 5/99   end"`, `?/16"a"00` -> `"0/1 a00"`, whereas `# #/99999"end"` -> `"5/99end"`,
            // `#/16"a"00` -> `"0/1a00"`).
            if has_any_question && raw_lit.len() > dlen {
                s.push_str(&" ".repeat(raw_lit.len() - dlen));
            }
            out_parts.push(RenderedPart::Text(s));
            if !has_any_question {
                if let Some(ref extra) = after_sep_extra {
                    if !extra.is_empty() {
                        out_parts.push(RenderedPart::Text(extra.clone()));
                    }
                }
            }
        } else if sep_has_dot_any
            && !den_tokens.is_empty()
            && den_tokens
                .iter()
                .all(|t| matches!(t, FormatToken::DigitZero))
        {
            // P90-T05: When a bare `.` precedes the numerator (`0. 3/00`, `0. 3/000`, `0. 0/00`),
            // Excel left-aligns all-zero denominator digits and pads trailing `'0'`s (`2 -> "20"`).
            let mut s = den_val.to_string();
            while s.len() < den_tokens.len() {
                s.push('0');
            }
            out_parts.push(RenderedPart::Text(s));
        } else {
            out_parts.push(RenderedPart::Text(format_fraction_den_tokens(
                &den_tokens,
                den_val,
            )));
        }
    };

    let show_minus = neg_sign
        && if has_int_part {
            abs_val != 0.0 || large_whole_digits.is_some() || pct_overflowed
        } else {
            whole > 0 || num > 0
        };
    let mut parts = Vec::new();
    let mut hide_fraction_tail_until = den_end;
    let mut skip_trailing_den_lit = false;
    let mut frac_emitted = false;

    if let (Some(&first_int_tok), Some(&last_int_tok)) =
        (int_digit_positions.first(), int_digit_positions.last())
    {
        let mut minus_inserted = !show_minus;
        let mut prev_was_comma = false;

        for tok in &tokens[..first_int_tok] {
            if !minus_inserted {
                parts.push(RenderedPart::Text("-".to_string()));
                minus_inserted = true;
            }
            if matches!(tok, FormatToken::GroupingOrScaleComma) {
                if !prev_was_comma {
                    parts.push(RenderedPart::Text(",".to_string()));
                    prev_was_comma = true;
                }
            } else {
                prev_was_comma = false;
                emit_non_digit_token(tok, true, &mut parts);
            }
        }
        if !minus_inserted {
            parts.push(RenderedPart::Text("-".to_string()));
        }

        let int_placeholders: Vec<FormatToken> = int_digit_positions
            .iter()
            .map(|&idx| tokens[idx].clone())
            .collect();
        let whole_has_zero = int_placeholders
            .iter()
            .any(|t| matches!(t, FormatToken::DigitZero));
        let whole_has_question = int_placeholders
            .iter()
            .any(|t| matches!(t, FormatToken::DigitQuestion));
        let num_has_zero = !has_lit_numerator
            && num_placeholders
                .iter()
                .any(|t| matches!(t, FormatToken::DigitZero));
        let show_frac = num > 0 || num_has_zero;
        // P60-T05A: When `whole == 0 && num == 0 && show_frac`, suppress the whole `"0"` ONLY when
        // the whole part has no `0`/`?` AND the first numerator placeholder is `DigitZero`
        // (`# 0/8` -> `"0/8"`, while `# #0/8` -> `"0 0/8"`, `? 0/8` -> `"0 0/8"`).
        let sep_slice = if has_lit_numerator {
            &[][..]
        } else {
            &tokens[last_int_tok + 1..num_start]
        };
        let sep_has_dot = sep_slice
            .iter()
            .any(|t| matches!(t, FormatToken::DecimalPoint));
        if (sep_has_dot || lit_tail_has_dot_early)
            && whole == 0
            && large_whole_digits.is_none()
            && (matches!(tokens[last_int_tok], FormatToken::DigitHash)
                || (matches!(tokens[last_int_tok], FormatToken::DigitQuestion) && num > 0))
        {
            return Err(FormatError::InvalidValue);
        }
        let suppress_zero_whole = !sep_has_dot
            && large_whole_digits.is_none()
            && whole == 0
            && show_frac
            && (num > 0
                || (!whole_has_zero
                    && !whole_has_question
                    && matches!(num_placeholders.first(), Some(FormatToken::DigitZero))));
        let whole_digits = if let Some(big) = &large_whole_digits {
            big.clone()
        } else if suppress_zero_whole {
            String::new()
        } else {
            whole.to_string()
        };
        // P63-T05B & P64-T04: Preserve interleaved spaces/literals and post-literal commas inside
        // the whole-part integer span (`0"x",0 ?/??` -> `"126x,4 5/8 "`, `0,"x"0 ?/??` -> `"126x4 5/8 "`).
        let whole_span = &tokens[first_int_tok..=last_int_tok];
        let mut whole_comma_lit = vec![false; whole_span.len()];
        for i in 1..whole_span.len() {
            if matches!(whole_span[i], FormatToken::GroupingOrScaleComma)
                && !is_digit_placeholder(&whole_span[i - 1])
                && !matches!(whole_span[i - 1], FormatToken::GroupingOrScaleComma)
            {
                whole_comma_lit[i] = true;
            }
        }
        let has_interleaved_whole = whole_span.iter().any(|t| {
            matches!(
                t,
                FormatToken::Literal(_)
                    | FormatToken::QuotedLiteral(_)
                    | FormatToken::SkipWidth(_)
                    | FormatToken::FillRepeat(_)
                    | FormatToken::Percent
            )
        }) || whole_comma_lit.iter().any(|&b| b);
        let parts_before_whole = parts.len();
        if has_interleaved_whole {
            format_interleaved_integer(
                whole_span,
                &whole_comma_lit,
                &whole_digits,
                has_int_grouping,
                &mut parts,
            );
        } else {
            let rendered_whole =
                format_plain_integer(&int_placeholders, &whole_digits, has_int_grouping);
            if !rendered_whole.is_empty() {
                parts.push(RenderedPart::Text(rendered_whole));
            }
        }
        let rendered_whole_empty = parts.len() == parts_before_whole;
        let whole_suppressed = whole_digits.is_empty();

        let mut sep_comma_lit = vec![false; sep_slice.len()];
        for i in 1..sep_slice.len() {
            if matches!(sep_slice[i], FormatToken::GroupingOrScaleComma)
                && !is_digit_placeholder(&sep_slice[i - 1])
                && !matches!(sep_slice[i - 1], FormatToken::GroupingOrScaleComma)
            {
                sep_comma_lit[i] = true;
            }
        }

        if !show_frac {
            // P59-T05A, P60-T05B, P63-T05, P66-T05A & P68-T02: Suppress 0/1 fraction; pad with
            // spaces when ANY of whole, numerator, or denominator placeholders contains `?`. When
            // a fixed-denominator format has ANY trailing `0`/`?`/`#` placeholder (`0 ?/16"x"000`,
            // `0 ?/16"x"?`, `0 ?/16"x"#`, `0 ?/1"x"6?%`, `0 ?/1"a"2"b"#`), blank the tail through
            // the final placeholder using the exact character width of the tail state machine.
            let mut overwritten_tail_w = 0usize;
            let mut tail_only_pad_w: Option<usize> = None;
            if fixed_den.is_some() {
                if let Some(last_ph) = tokens[den_end..].iter().rposition(|t| {
                    matches!(
                        t,
                        FormatToken::DigitZero
                            | FormatToken::DigitQuestion
                            | FormatToken::DigitHash
                    )
                }) {
                    let den_w_str = den.to_string();
                    let raw_len = fixed_den_raw.as_ref().map_or(0, String::len);
                    // P77-T02: Excel only applies fixed-denominator deficit consumption when
                    // whole/numerator contains `?`; otherwise all tail placeholders run with
                    // `deficit = 0` (`0/10`, `0/100`, `0/1000` produce identical tails).
                    let mut deficit = if has_any_question {
                        raw_len.saturating_sub(den_w_str.len())
                    } else {
                        0
                    };
                    let extra_bytes = if den_w_str.len() > raw_len {
                        &den_w_str.as_bytes()[raw_len..]
                    } else {
                        b""
                    };
                    let mut extra_pos = 0usize;
                    let mut q_cnt = 0usize;
                    let mut q_sp = 0usize;
                    let mut pending_q_zeros = 0usize;
                    let mut prev_w_digit = trailing_den_lit.is_none();
                    let mut prev_w_comma = false;
                    let mut seen_first_q = false;
                    let mut anchor_w = 0usize;
                    let mut prev_w_dot = false;
                    let mut in_w_tail_frac = false;
                    let mut mw_pre_rem = 0usize;
                    let mut mw_pre_extra = 0usize;
                    let mut mw_pre_q_sp = 0usize;
                    let mut mw_rem = 0usize;
                    let mut mw_seen_non0 = false;
                    let mut mw_prev: Option<u8> = None;
                    let mut mw_ph_run = 0usize;
                    let mut mw_after_ph_z = 0usize;
                    if let Some(tlit) = &trailing_den_lit {
                        overwritten_tail_w +=
                            crate::formula::excel_formula_xll_calc::excel_str_to_utf16(tlit).len();
                        prev_w_digit = tlit.bytes().last().is_some_and(|b| b.is_ascii_digit());
                    }
                    for tok in &tokens[den_end..=den_end + last_ph] {
                        if in_w_tail_frac
                            && mw_after_ph_z > 0
                            && !matches!(tok, FormatToken::DigitZero)
                        {
                            let diff = mw_ph_run.abs_diff(mw_after_ph_z);
                            if diff != 0 {
                                mw_rem = diff;
                            }
                            mw_prev = None;
                            mw_ph_run = 0;
                            mw_after_ph_z = 0;
                        }
                        match tok {
                            FormatToken::DigitZero if in_w_tail_frac => {
                                overwritten_tail_w += 1;
                                if mw_rem > 0 && mw_seen_non0 {
                                    mw_rem -= 1;
                                    if mw_rem == 0 {
                                        mw_prev = None;
                                    }
                                } else if !mw_seen_non0 || mw_prev.is_none() {
                                    mw_rem += 1;
                                    mw_prev = Some(b'0');
                                    mw_seen_non0 = false;
                                } else if matches!(mw_prev, Some(b'#') | Some(b'?')) {
                                    mw_after_ph_z += 1;
                                } else {
                                    mw_prev = None;
                                }
                                if !seen_first_q {
                                    anchor_w = overwritten_tail_w;
                                }
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DigitHash if in_w_tail_frac => {
                                mw_seen_non0 = true;
                                if mw_rem > 0 {
                                    mw_rem -= 1;
                                    overwritten_tail_w += 1;
                                    mw_prev = None;
                                    mw_ph_run = 0;
                                } else if mw_prev.is_some_and(|p| p != b'#') {
                                    overwritten_tail_w += 1;
                                    mw_prev = None;
                                    mw_ph_run = 0;
                                } else {
                                    mw_ph_run = if mw_prev == Some(b'#') {
                                        mw_ph_run + 1
                                    } else {
                                        1
                                    };
                                    mw_prev = Some(b'#');
                                }
                                if !seen_first_q {
                                    anchor_w = overwritten_tail_w;
                                }
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DigitQuestion if in_w_tail_frac => {
                                seen_first_q = true;
                                mw_seen_non0 = true;
                                if mw_rem > 0 {
                                    mw_rem -= 1;
                                    overwritten_tail_w += 1;
                                    mw_prev = None;
                                    mw_ph_run = 0;
                                } else if mw_prev.is_some_and(|p| p != b'?') {
                                    overwritten_tail_w += 1;
                                    mw_prev = None;
                                    mw_ph_run = 0;
                                } else {
                                    overwritten_tail_w += 1;
                                    mw_ph_run = if mw_prev == Some(b'?') {
                                        mw_ph_run + 1
                                    } else {
                                        1
                                    };
                                    mw_prev = Some(b'?');
                                }
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DigitZero => {
                                if deficit > 0 {
                                    deficit -= 1;
                                    overwritten_tail_w += 1;
                                } else {
                                    overwritten_tail_w +=
                                        (extra_bytes.len() - extra_pos) + 1 + q_cnt;
                                    extra_pos = extra_bytes.len();
                                }
                                if !seen_first_q {
                                    anchor_w = overwritten_tail_w;
                                }
                                pending_q_zeros += 1 + q_cnt + q_sp;
                                q_cnt = 0;
                                q_sp = 0;
                                if mw_pre_extra > 0 {
                                    mw_pre_rem += mw_pre_extra;
                                    mw_pre_extra = 0;
                                }
                                mw_pre_rem += 1;
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DigitHash => {
                                if deficit > 0 {
                                    deficit -= 1;
                                } else {
                                    overwritten_tail_w +=
                                        (extra_bytes.len() - extra_pos) + 1 + q_cnt;
                                    extra_pos = extra_bytes.len();
                                }
                                if !seen_first_q {
                                    anchor_w = overwritten_tail_w;
                                }
                                pending_q_zeros += 1 + q_cnt + q_sp;
                                q_cnt = 0;
                                q_sp = 0;
                                if mw_pre_extra > 0 {
                                    mw_pre_rem += mw_pre_extra;
                                    mw_pre_extra = 0;
                                }
                                mw_pre_rem += 1;
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DigitQuestion => {
                                seen_first_q = true;
                                if deficit > 0 {
                                    deficit -= 1;
                                    overwritten_tail_w += 1;
                                } else if extra_pos < extra_bytes.len() {
                                    extra_pos += 1;
                                    q_cnt += 1;
                                    overwritten_tail_w += 1;
                                } else if pending_q_zeros > 0 {
                                    pending_q_zeros -= 1;
                                    q_cnt += 1;
                                    overwritten_tail_w += 1;
                                } else {
                                    q_sp += 1;
                                    overwritten_tail_w += 1;
                                }
                                if mw_pre_rem > 0 {
                                    mw_pre_rem -= 1;
                                    mw_pre_extra += 1;
                                } else {
                                    mw_pre_q_sp += 1;
                                }
                                prev_w_digit = true;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            FormatToken::DecimalPoint => {
                                overwritten_tail_w += 1;
                                prev_w_digit = false;
                                prev_w_comma = false;
                                prev_w_dot = true;
                                if in_w_tail_frac {
                                    mw_seen_non0 = true;
                                    if mw_prev.is_some() {
                                        mw_prev = Some(b'l');
                                    }
                                } else {
                                    in_w_tail_frac = true;
                                    if mw_pre_rem > 0 {
                                        mw_rem = mw_pre_rem;
                                        mw_seen_non0 = true;
                                        mw_prev = None;
                                    } else if mw_pre_q_sp > 0 {
                                        mw_rem = 1;
                                        mw_seen_non0 = true;
                                        mw_prev = None;
                                    } else if deficit > 0 {
                                        mw_rem = deficit;
                                        mw_seen_non0 = true;
                                        mw_prev = None;
                                    } else {
                                        mw_rem = 0;
                                        mw_seen_non0 = false;
                                        mw_prev = None;
                                    }
                                    mw_ph_run = 0;
                                    mw_after_ph_z = 0;
                                }
                            }
                            FormatToken::GroupingOrScaleComma => {
                                if !prev_w_digit && !prev_w_comma && !prev_w_dot {
                                    overwritten_tail_w += 1;
                                    prev_w_comma = true;
                                }
                            }
                            FormatToken::Literal(l) => {
                                overwritten_tail_w +=
                                    crate::formula::excel_formula_xll_calc::excel_str_to_utf16(l)
                                        .len();
                                prev_w_digit = l.bytes().last().is_some_and(|b| b.is_ascii_digit());
                                prev_w_comma = false;
                                prev_w_dot = false;
                                if in_w_tail_frac {
                                    mw_seen_non0 = true;
                                    if mw_prev.is_some() {
                                        mw_prev = Some(b'l');
                                    }
                                }
                            }
                            FormatToken::QuotedLiteral(l) => {
                                overwritten_tail_w +=
                                    crate::formula::excel_formula_xll_calc::excel_str_to_utf16(l)
                                        .len();
                                prev_w_digit = false;
                                prev_w_comma = false;
                                prev_w_dot = false;
                                if in_w_tail_frac {
                                    mw_seen_non0 = true;
                                    if mw_prev.is_some() {
                                        mw_prev = Some(b'l');
                                    }
                                }
                            }
                            FormatToken::SkipWidth(_) | FormatToken::Percent => {
                                overwritten_tail_w += 1;
                                prev_w_digit = false;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                            _ => {
                                prev_w_digit = false;
                                prev_w_comma = false;
                                prev_w_dot = false;
                            }
                        }
                    }
                    if !has_any_question && seen_first_q {
                        // P93-T03b: When mixed `0 3/5"a".*` hides the tail and contains `?`,
                        // Excel emits all rendered tail bytes starting after the last `0`/`#`
                        // before the first `?` (or from the start of the tail if none preceded `?`).
                        tail_only_pad_w = Some(overwritten_tail_w.saturating_sub(anchor_w));
                    }
                    // P96-T04: Preserve `FillRepeat` tokens inside the hidden denominator tail when
                    // `show_frac == false` (`0 3/5"a"*🚀00?.#` at `v=0` -> `"0 \ud83d...  "`).
                    hide_fraction_tail_until = den_end + last_ph + 1;
                    skip_trailing_den_lit = true;
                } else if has_any_question && after_sep_extra.is_some() {
                    // P103-T02: `? 4/7"z".\a,1,2` at `v=0` has no tail placeholders, yet Excel
                    // blanks pre-dot literals (`"z"` -> `" "`) inside the hidden fraction width.
                    if let Some(dot_rel) = tokens[den_end..]
                        .iter()
                        .position(|t| matches!(t, FormatToken::DecimalPoint))
                    {
                        for tok in &tokens[den_end..den_end + dot_rel] {
                            match tok {
                                FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                    overwritten_tail_w +=
                                        crate::formula::excel_formula_xll_calc::excel_str_to_utf16(
                                            l,
                                        )
                                        .len();
                                }
                                FormatToken::SkipWidth(_) | FormatToken::Percent => {
                                    overwritten_tail_w += 1;
                                }
                                _ => {}
                            }
                        }
                        hide_fraction_tail_until = den_end + dot_rel;
                        skip_trailing_den_lit = true;
                    }
                }
            } else if let Some(last_ph) = tokens[den_end..].iter().rposition(|t| {
                matches!(
                    t,
                    FormatToken::DigitZero | FormatToken::DigitQuestion | FormatToken::DigitHash
                )
            }) {
                let tail_seg = &tokens[den_end..=den_end + last_ph];
                let has_comma_and_dot = tokens[den_end..]
                    .iter()
                    .any(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                    && tail_seg
                        .iter()
                        .any(|t| matches!(t, FormatToken::DecimalPoint));
                if has_comma_and_dot {
                    // P99-T06 & P105-T03: `0 ?/?"a",1,2.3,4,0`, `# #/#"w".0,1,2,3%`, and
                    // `? ?/?"t".00,1,.2,.3` hide the entire tail through the final placeholder
                    // (including pre-comma quoted literals + `.0` runs) when `show_frac == false`.
                    let mut w = 0usize;
                    let mut prev_c = false;
                    let mut prev_d = false;
                    for t in tail_seg {
                        match t {
                            FormatToken::GroupingOrScaleComma => {
                                if !prev_c && !prev_d {
                                    w += 1;
                                    prev_c = true;
                                }
                            }
                            FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                w += crate::formula::excel_formula_xll_calc::excel_str_to_utf16(l)
                                    .len();
                                prev_c = false;
                                prev_d = matches!(
                                    t,
                                    FormatToken::Literal(s)
                                        if s.bytes().last().is_some_and(|b| b.is_ascii_digit())
                                );
                            }
                            FormatToken::DecimalPoint
                            | FormatToken::DigitZero
                            | FormatToken::DigitQuestion
                            | FormatToken::DigitHash
                            | FormatToken::SkipWidth(_)
                            | FormatToken::Percent => {
                                w += 1;
                                prev_c = false;
                                prev_d = matches!(
                                    t,
                                    FormatToken::DigitZero
                                        | FormatToken::DigitQuestion
                                        | FormatToken::DigitHash
                                );
                            }
                            _ => {
                                prev_c = false;
                                prev_d = false;
                            }
                        }
                    }
                    overwritten_tail_w = w;
                    hide_fraction_tail_until = den_end + last_ph + 1;
                    skip_trailing_den_lit = true;
                }
            }
            if has_lit_numerator {
                // P80-T04b: In explicit-width cell display (`col_width_chars > 0`), Excel overflows
                // to `#`-fill when ANY non-empty token precedes `*<ch>` inside `num_tail` at `val=0`
                // (`0"a"*p,2/16`, `0,x*p,2/16`, `0 *p,2/16`, `0\a*p,2/16`, `0_a*p,2/16` -> `###`),
                // whereas `0*p,2/16`, `0""*p,2/16`, `0*p"a",2/16` render `0ppp...`.
                let mut seen_non_empty_before_fill = false;
                let mut has_non_empty_before_fill = false;
                for tok in num_tail {
                    match tok {
                        FormatToken::FillRepeat(ch) => {
                            if seen_non_empty_before_fill {
                                has_non_empty_before_fill = true;
                            }
                            parts.push(RenderedPart::Fill(*ch));
                        }
                        FormatToken::QuotedLiteral(l) | FormatToken::Literal(l) => {
                            if !l.is_empty() {
                                seen_non_empty_before_fill = true;
                            }
                        }
                        FormatToken::GroupingOrScaleComma => {}
                        _ => seen_non_empty_before_fill = true,
                    }
                }
                if has_non_empty_before_fill && col_width_chars > 0 {
                    return Err(FormatError::NumericOverflow);
                }
            }
            let num_has_question = num_placeholders
                .iter()
                .any(|t| matches!(t, FormatToken::DigitQuestion));
            let den_has_question = den_tokens
                .iter()
                .any(|t| matches!(t, FormatToken::DigitQuestion));
            let has_frac_pad = (whole_has_question
                && !(has_lit_numerator && matches!(tokens[last_int_tok], FormatToken::DigitHash))
                && !(sep_has_dot
                    && matches!(
                        tokens[last_int_tok],
                        FormatToken::DigitZero | FormatToken::DigitHash
                    )))
                || num_has_question
                || den_has_question;
            let has_hidden_tail_fill = col_width_chars > 0
                && tokens[den_end..hide_fraction_tail_until]
                    .iter()
                    .any(|t| matches!(t, FormatToken::FillRepeat(_)));
            if has_hidden_tail_fill {
                let tail_slice = &tokens[den_end..hide_fraction_tail_until];
                let first_fill_rel = tail_slice
                    .iter()
                    .position(|t| matches!(t, FormatToken::FillRepeat(_)))
                    .unwrap_or(0);
                let has_zero_or_hash_after_fill = tail_slice[first_fill_rel + 1..]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DigitZero | FormatToken::DigitHash));
                // P97-T04 & P98-T04: Hidden-tail `FillRepeat` followed by `0`/`#` (even when `?`
                // follows, e.g. `.*x0`, `.*x#`, `.*x0?`, `.*x#?`, `.*🚀0?`, `.*😀0?`) overflows to
                // `'#'*w` once `zero_px + first_fill_px <= avail_px` (with `+space_px` if `?` exists).
                if (!has_frac_pad && tail_only_pad_w.is_none()) || has_zero_or_hash_after_fill {
                    let avail_px = effective_avail_px(col_width_chars);
                    let zero_px = crate::win_locale::measure_calibri11_text_px("0").unwrap_or(7);
                    let sp_extra = if has_frac_pad || tail_only_pad_w.is_some() {
                        crate::win_locale::measure_calibri11_text_px(" ").unwrap_or(3)
                    } else {
                        0
                    };
                    let first_fill_px = tail_slice
                        .iter()
                        .rev()
                        .find_map(|t| match t {
                            FormatToken::FillRepeat(ch) => Some(
                                if matches!(*ch, 0xD83D | 0xD840 | 0xD841 | 0xD801 | 0xD835) {
                                    8u32
                                } else {
                                    let fs =
                                        crate::formula::excel_formula_xll_calc::excel_utf16_to_str(
                                            &[*ch],
                                        );
                                    crate::win_locale::measure_calibri11_text_px(&fs)
                                        .unwrap_or(7)
                                        .max(1)
                                },
                            ),
                            _ => None,
                        })
                        .unwrap_or(7);
                    let has_dot_after_tail = tail_slice[first_fill_rel + 1..]
                        .iter()
                        .any(|t| matches!(t, FormatToken::DecimalPoint));
                    let dot_before_fill = tail_slice[..first_fill_rel]
                        .iter()
                        .any(|t| matches!(t, FormatToken::DecimalPoint));
                    let has_quoted_before_fill = tail_slice[..first_fill_rel]
                        .iter()
                        .any(|t| matches!(t, FormatToken::QuotedLiteral(_)));
                    let pre_fill_u16_len: usize = tail_slice[..first_fill_rel]
                        .iter()
                        .map(|t| match t {
                            FormatToken::QuotedLiteral(l) => {
                                crate::formula::excel_formula_xll_calc::excel_str_to_utf16(l).len()
                            }
                            FormatToken::SkipWidth(_) => 1,
                            _ => 0,
                        })
                        .sum();
                    let lit_before_fill_ovf =
                        (!has_frac_pad && tail_only_pad_w.is_none() && has_quoted_before_fill)
                            || (has_quoted_before_fill
                                && (pre_fill_u16_len >= 2 || sec.locale_id.is_some())
                                && matches!(
                                    tail_slice.get(first_fill_rel + 1),
                                    Some(FormatToken::DecimalPoint)
                                ));
                    let pct_cnt = tokens[den_end..]
                        .iter()
                        .filter(|t| matches!(t, FormatToken::Percent))
                        .count();
                    let has_pct_in_tail = pct_cnt > 0;
                    if has_pct_in_tail {
                        let pct_str = format!("{}{}", abs_val.round() as u64, "%".repeat(pct_cnt));
                        let total_len = usize::from(neg_sign) + pct_str.len();
                        if pct_cnt == 1 {
                            let base_s = if neg_sign {
                                format!("-{pct_str}")
                            } else {
                                pct_str
                            };
                            let text_px = crate::win_locale::measure_calibri11_text_px(&base_s)
                                .unwrap_or_else(|| (total_len as u32).saturating_mul(7));
                            // P101-T05: Verified 45/45 across v in {-12.5,-1.5,0,1.5,12.5} x w=3..7.43:
                            // Excel 16 emits `base_s` iff `1 <= avail_px - text_px <= 6`
                            // (with GDI Calibri 11 `text_px` = 44 for `-1250%`, 37 for `-150%`, 39 for `1250%`, 32 for `150%`, 18 for `0%`).
                            if avail_px > text_px && avail_px <= text_px.saturating_add(6) {
                                return Ok(FormattedDisplay {
                                    text: base_s,
                                    color_rgb: sec.color_rgb,
                                });
                            }
                            return Err(FormatError::NumericOverflow);
                        }
                        if col_width_chars > total_len {
                            let fill_ch = tail_slice
                                .iter()
                                .rev()
                                .find_map(|t| match t {
                                    FormatToken::FillRepeat(ch) => Some(*ch),
                                    _ => None,
                                })
                                .unwrap_or(b' ' as u16);
                            let fill_s =
                                crate::formula::excel_formula_xll_calc::excel_utf16_to_str(&[
                                    fill_ch,
                                ]);
                            // P101-T05: Reconstruct the exact post-digit tail starting at the first
                            // `%` token; Excel splits `*fill` after the 2nd UTF-16 char (`%%` ->
                            // `0%%|fill`, `%%%` -> `0%%|fill|%`, `%%%%` -> `0%%|fill|%%`,
                            // `%a%` -> `0%a|fill|%`).
                            let mut pct_tail_chars = String::new();
                            let first_pct_rel = tokens[den_end..]
                                .iter()
                                .position(|t| matches!(t, FormatToken::Percent))
                                .unwrap_or(0);
                            for t in &tokens[den_end + first_pct_rel..] {
                                match t {
                                    FormatToken::Percent => pct_tail_chars.push('%'),
                                    FormatToken::Literal(s) | FormatToken::QuotedLiteral(s) => {
                                        pct_tail_chars.push_str(s);
                                    }
                                    _ => {}
                                }
                            }
                            let int_part = format!("{}", abs_val.round() as u64);
                            let base_s = if neg_sign {
                                format!("-{int_part}{pct_tail_chars}")
                            } else {
                                format!("{int_part}{pct_tail_chars}")
                            };
                            let base_px = crate::win_locale::measure_calibri11_text_px(&base_s)
                                .unwrap_or_else(|| (total_len as u32).saturating_mul(7));
                            let fill_px = crate::win_locale::measure_calibri11_text_px(&fill_s)
                                .unwrap_or(7)
                                .max(1);
                            if base_px > avail_px {
                                return Err(FormatError::NumericOverflow);
                            }
                            let fill_n = (avail_px.saturating_sub(base_px) / fill_px) as usize;
                            let mut split_at = pct_tail_chars.len();
                            for (seen_chars, (bi, _)) in pct_tail_chars.char_indices().enumerate() {
                                if seen_chars == 2 {
                                    split_at = bi;
                                    break;
                                }
                            }
                            let (pre_fill, post_fill) = pct_tail_chars.split_at(split_at);
                            let sign_s = if neg_sign { "-" } else { "" };
                            let text = format!(
                                "{sign_s}{int_part}{pre_fill}{}{post_fill}",
                                fill_s.repeat(fill_n)
                            );
                            return Ok(FormattedDisplay {
                                text,
                                color_rgb: sec.color_rgb,
                            });
                        }
                        return Err(FormatError::NumericOverflow);
                    }
                    if has_zero_or_hash_after_fill
                        && (!has_dot_after_tail || lit_before_fill_ovf)
                        && !has_pct_in_tail
                        && avail_px > 0
                        && zero_px
                            .saturating_add(sp_extra)
                            .saturating_add(first_fill_px)
                            <= avail_px
                        && ((!has_frac_pad && tail_only_pad_w.is_none())
                            || dot_before_fill
                            || lit_before_fill_ovf)
                    {
                        return Err(FormatError::NumericOverflow);
                    }
                    if has_zero_or_hash_after_fill
                        && (!has_dot_after_tail || lit_before_fill_ovf)
                        && !has_pct_in_tail
                        && (dot_before_fill || lit_before_fill_ovf)
                    {
                        if col_width_chars <= 1 && (has_frac_pad || tail_only_pad_w.is_some()) {
                            return Err(FormatError::NumericOverflow);
                        }
                        if has_frac_pad || tail_only_pad_w.is_some() {
                            parts.push(RenderedPart::Text(" ".to_string()));
                        }
                        return Ok(FormattedDisplay {
                            text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
                            color_rgb: sec.color_rgb,
                        });
                    }
                    if !has_frac_pad
                        && tail_only_pad_w.is_none()
                        && (!has_dot_after_tail || lit_before_fill_ovf)
                        && !has_pct_in_tail
                        && avail_px > 0
                        && zero_px.saturating_add(first_fill_px) <= avail_px
                    {
                        return Err(FormatError::NumericOverflow);
                    }
                }
                let dot_before_fill = tail_slice[..first_fill_rel]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DecimalPoint));
                let lit_before_fill = tail_slice[..first_fill_rel]
                    .iter()
                    .any(|t| matches!(t, FormatToken::Literal(_) | FormatToken::QuotedLiteral(_)));
                let pre_fill_sp = if col_width_chars <= 1 {
                    0
                } else if dot_before_fill {
                    2
                } else if lit_before_fill {
                    1
                } else {
                    0
                };
                if pre_fill_sp > 0 {
                    parts.push(RenderedPart::Text(" ".repeat(pre_fill_sp)));
                }
                for tok in tail_slice {
                    if let FormatToken::FillRepeat(ch) = tok {
                        parts.push(RenderedPart::Fill(*ch));
                    }
                }
                if let Some(sp) = tail_only_pad_w {
                    if !has_frac_pad {
                        let rem_sp = sp.saturating_sub(pre_fill_sp);
                        if rem_sp > 0 {
                            parts.push(RenderedPart::Text(" ".repeat(rem_sp)));
                        }
                    }
                }
            } else if let Some(sp) = tail_only_pad_w {
                if !has_frac_pad && sp > 0 {
                    parts.push(RenderedPart::Text(" ".repeat(sp)));
                }
            }
            if has_frac_pad {
                // P61-T05A, P63-T05, P64-T03, P66-T05A & P68-T02: Zero-fraction denominator pad
                // width equals the exact character width of `1` formatted against `den_tokens`
                // (or fixed-den prefix + first fixed-den digit run + overwritten placeholder tail).
                let den_width = if let Some(raw_lit) = &fixed_den_raw {
                    let pfx_w: usize = fixed_den_prefix
                        .iter()
                        .map(|t| match t {
                            FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                l.chars().count()
                            }
                            FormatToken::SkipWidth(_) | FormatToken::Percent => 1,
                            _ => 0,
                        })
                        .sum();
                    let extra_den_w = if after_sep_extra.is_some()
                        || (whole_has_question
                            && fixed_den.is_some_and(|d| (10..32_769).contains(&d)))
                    {
                        fixed_den
                            .map(|d| d.to_string().len().saturating_sub(raw_lit.len()))
                            .unwrap_or(0)
                    } else {
                        0
                    };
                    pfx_w + raw_lit.len() + overwritten_tail_w + extra_den_w
                } else {
                    format_fraction_den_tokens(&den_tokens, 1).chars().count() + overwritten_tail_w
                };
                let rightmost_num_is_hash =
                    matches!(num_placeholders.last(), Some(FormatToken::DigitHash));
                let sep_w: usize = sep_slice
                    .iter()
                    .enumerate()
                    .map(|(i, t)| match t {
                        FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                            l.chars().count()
                        }
                        FormatToken::GroupingOrScaleComma => usize::from(sep_comma_lit[i]),
                        FormatToken::DigitHash | FormatToken::FillRepeat(_) => 0,
                        _ => 1,
                    })
                    .sum();
                let num_and_slash_w: usize = if has_lit_numerator {
                    let mut seen_non_comma = false;
                    let mut prev_comma = false;
                    let mut w = 0usize;
                    for t in num_tail {
                        match t {
                            FormatToken::QuotedLiteral(l) => {
                                seen_non_comma = true;
                                prev_comma = false;
                                w += l.chars().count();
                            }
                            FormatToken::Literal(l) => {
                                if !l.is_empty() {
                                    seen_non_comma = true;
                                    prev_comma = false;
                                }
                                w += l.chars().count();
                            }
                            FormatToken::GroupingOrScaleComma => {
                                if seen_non_comma && !prev_comma {
                                    w += 1;
                                    prev_comma = true;
                                }
                            }
                            FormatToken::FillRepeat(_) => {
                                seen_non_comma = true;
                                prev_comma = false;
                            }
                            _ => {
                                seen_non_comma = true;
                                prev_comma = false;
                                w += 1;
                            }
                        }
                    }
                    w + 1
                } else if sep_has_dot {
                    let tmpl_w = format_sep_dot_num_template(num_placeholders).len();
                    let tail_w: usize = tokens[num_end..=slash_idx]
                        .iter()
                        .map(|t| match t {
                            FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                l.chars().count()
                            }
                            FormatToken::GroupingOrScaleComma | FormatToken::DigitHash => 0,
                            _ => 1,
                        })
                        .sum();
                    tmpl_w + tail_w
                } else {
                    tokens[num_start..=slash_idx]
                        .iter()
                        .map(|t| match t {
                            FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                l.chars().count()
                            }
                            FormatToken::GroupingOrScaleComma | FormatToken::DigitHash => 0,
                            _ => 1,
                        })
                        .sum()
                };
                parts.push(RenderedPart::Text(" ".repeat(
                    sep_w
                        + num_and_slash_w
                        + if has_lit_numerator {
                            usize::from(lit_tail_has_dot_early)
                        } else if sep_has_dot {
                            1
                        } else {
                            usize::from(rightmost_num_is_hash)
                        }
                        + den_width,
                )));
            }
        } else {
            frac_emitted = true;
            if sep_has_dot {
                // P74-T07, P79-T02a/b & P80-T02: When a bare `.` precedes the numerator (`0. 0/8`,
                // `000. 00/16`, `000. 0?0/16`), Excel shifts the unpadded numerator digits right
                // after the whole part, emits `sep_slice` (including `.`), and renders the
                // numerator template via `format_sep_dot_num_template` (`91/91` live COM).
                parts.push(RenderedPart::Text(num.to_string()));
                for (i, tok) in sep_slice.iter().enumerate() {
                    match tok {
                        FormatToken::DecimalPoint => {
                            parts.push(RenderedPart::Literal(".".to_string()));
                        }
                        _ => emit_non_digit_token(tok, sep_comma_lit[i], &mut parts),
                    }
                }
                parts.push(RenderedPart::Text(format_sep_dot_num_template(
                    num_placeholders,
                )));
                for tok in num_tail {
                    emit_non_digit_token(tok, false, &mut parts);
                }
                parts.push(RenderedPart::Text("/".to_string()));
                emit_den_parts(den, &mut parts);
            } else {
                // P27-TXT-03, P58-T07, P59-T05A, P60-T05C & P63-T05: When `whole == 0 &&
                // !last_whole_is_zero && num > 0`, emit the separator (with literal chars and
                // literal commas blanked to `' '`, P74-T08) iff `last_whole_is_question ||
                // first_num_is_question`.
                let last_whole_is_zero = matches!(tokens[last_int_tok], FormatToken::DigitZero);
                let last_whole_is_question =
                    matches!(tokens[last_int_tok], FormatToken::DigitQuestion);
                let first_num_is_question =
                    matches!(num_placeholders.first(), Some(FormatToken::DigitQuestion));
                if large_whole_digits.is_none() && whole == 0 && !last_whole_is_zero && num > 0 {
                    if last_whole_is_question || first_num_is_question {
                        for (i, tok) in sep_slice.iter().enumerate() {
                            match tok {
                                FormatToken::Literal(l) | FormatToken::QuotedLiteral(l) => {
                                    parts.push(RenderedPart::Text(" ".repeat(l.chars().count())));
                                }
                                FormatToken::GroupingOrScaleComma if sep_comma_lit[i] => {
                                    parts.push(RenderedPart::Text(" ".to_string()));
                                }
                                _ => emit_non_digit_token(tok, sep_comma_lit[i], &mut parts),
                            }
                        }
                    }
                } else if !(rendered_whole_empty && (num == 0 || !first_num_is_question)) {
                    for (i, tok) in sep_slice.iter().enumerate() {
                        if matches!(tok, FormatToken::GroupingOrScaleComma)
                            && sep_comma_lit[i]
                            && whole_suppressed
                            && !whole_has_zero
                        {
                            continue;
                        }
                        emit_non_digit_token(tok, sep_comma_lit[i], &mut parts);
                    }
                }
                if !has_lit_numerator {
                    let num_str = format_fraction_num(num_placeholders, num);
                    parts.push(RenderedPart::Text(num_str));
                    for tok in num_tail {
                        emit_non_digit_token(tok, false, &mut parts);
                    }
                } else {
                    // P89-T06c & P90-T05: When a bare `.` sits inside `num_tail` of a mixed literal
                    // fraction (`0. 3/5`, `0 "a".3/5`, `0. 3,4/5`), emit the rounded numerator digit
                    // immediately before the first `.` (`0.5 -> "0 a3.3/5"`, `1.25 -> "1 a1.3/5"`)
                    // and swallow commas directly after bare digits (`0. 3,4/5 -> "03. 34/5"`).
                    let lit_tail_has_dot = num_tail
                        .iter()
                        .any(|t| matches!(t, FormatToken::DecimalPoint));
                    let mut emitted_lit_num = false;
                    let mut seen_non_comma = false;
                    let mut prev_comma = false;
                    let mut prev_bare_digit = false;
                    for tok in num_tail {
                        match tok {
                            FormatToken::DecimalPoint => {
                                if lit_tail_has_dot && !emitted_lit_num {
                                    parts.push(RenderedPart::Text(num.to_string()));
                                    emitted_lit_num = true;
                                }
                                seen_non_comma = true;
                                prev_comma = false;
                                prev_bare_digit = false;
                                parts.push(RenderedPart::Literal(".".to_string()));
                            }
                            FormatToken::GroupingOrScaleComma => {
                                if seen_non_comma
                                    && !prev_comma
                                    && !(lit_tail_has_dot && prev_bare_digit)
                                {
                                    parts.push(RenderedPart::Literal(",".to_string()));
                                    prev_comma = true;
                                }
                            }
                            FormatToken::QuotedLiteral(l) => {
                                seen_non_comma = true;
                                prev_comma = false;
                                prev_bare_digit = false;
                                if !l.is_empty() {
                                    parts.push(RenderedPart::Literal(l.clone()));
                                }
                            }
                            FormatToken::Literal(l) => {
                                if !l.is_empty() {
                                    seen_non_comma = true;
                                    prev_comma = false;
                                    prev_bare_digit =
                                        l.bytes().last().is_some_and(|b| b.is_ascii_digit());
                                    let mut prev_c = false;
                                    parts.push(RenderedPart::Literal(collapse_bare_colons(
                                        l,
                                        &mut prev_c,
                                    )));
                                }
                            }
                            other => {
                                seen_non_comma = true;
                                prev_comma = false;
                                prev_bare_digit = false;
                                emit_non_digit_token(other, false, &mut parts);
                            }
                        }
                    }
                }
                parts.push(RenderedPart::Text("/".to_string()));
                emit_den_parts(den, &mut parts);
            }
        }
    } else {
        frac_emitted = true;
        let total_num = whole.saturating_mul(den).saturating_add(num);
        let mut minus_inserted = !show_minus;
        let mut prev_was_comma = false;
        for tok in &tokens[..num_start] {
            if !minus_inserted {
                parts.push(RenderedPart::Text("-".to_string()));
                minus_inserted = true;
            }
            if matches!(tok, FormatToken::GroupingOrScaleComma) {
                if !prev_was_comma {
                    parts.push(RenderedPart::Text(",".to_string()));
                    prev_was_comma = true;
                }
            } else {
                prev_was_comma = false;
                emit_non_digit_token(tok, true, &mut parts);
            }
        }
        if !minus_inserted {
            parts.push(RenderedPart::Text("-".to_string()));
        }
        let num_str = format_fraction_num(num_placeholders, total_num);
        parts.push(RenderedPart::Text(num_str));
        let mut seen_non_comma = false;
        let mut prev_comma = false;
        for tok in num_tail {
            match tok {
                FormatToken::GroupingOrScaleComma => {
                    if seen_non_comma && !prev_comma {
                        parts.push(RenderedPart::Literal(",".to_string()));
                        prev_comma = true;
                    }
                }
                FormatToken::QuotedLiteral(l) => {
                    seen_non_comma = true;
                    prev_comma = false;
                    if !l.is_empty() {
                        parts.push(RenderedPart::Literal(l.clone()));
                    }
                }
                FormatToken::Literal(l) => {
                    if !l.is_empty() {
                        seen_non_comma = true;
                        prev_comma = false;
                        let mut prev_c = false;
                        parts.push(RenderedPart::Literal(collapse_bare_colons(l, &mut prev_c)));
                    }
                }
                other => {
                    seen_non_comma = true;
                    prev_comma = false;
                    emit_non_digit_token(other, false, &mut parts);
                }
            }
        }
        parts.push(RenderedPart::Text("/".to_string()));
        emit_den_parts(den, &mut parts);
    }

    // P66-T05B, P68-T02, P69-T02 & P70-T02: Exact fixed-denominator tail placeholder state machine
    // (`0`, `#`, `?`) tracking digit deficit (`raw_lit.len() - den_str.len()`), unconsumed overflow
    // digits (`&den_str[raw_lit.len() + extra_pos..]`), the number of `?` tokens that emitted a digit
    // since the last `0`/`#` (`q_cnt`), and the counted post-`0`/`#` zero fill (`pending_q_zeros`).
    let den_str = den.to_string();
    let raw_len = fixed_den_raw.as_ref().map_or(0, String::len);
    // P77-T02: Fixed-den `deficit` only applies when whole/numerator contains `?`; otherwise all
    // tail placeholders run with `deficit = 0` (`0/10`, `0/100`, `0/1000` match identically).
    let mut deficit = if has_any_question {
        raw_len.saturating_sub(den_str.len())
    } else {
        0
    };
    let extra_bytes: &[u8] = if fixed_den_raw.is_some() && den_str.len() > raw_len {
        &den_str.as_bytes()[raw_len..]
    } else {
        b""
    };
    let mut extra_pos = 0usize;
    let mut q_cnt = 0usize;
    let mut q_sp = 0usize;
    let mut pending_q_zeros = 0usize;
    let mut prev_tail_was_digit = trailing_den_lit.is_none();
    let mut prev_tail_was_comma = false;
    let mut prev_tail_was_dot = false;
    let mut in_mixed_tail_frac = false;
    let mut mp_pre_rem = 0usize;
    let mut mp_pre_extra = 0usize;
    let mut mp_pre_q_sp = 0usize;
    let mut mp_rem = 0usize;
    let mut mp_seen_non0 = false;
    let mut mp_prev: Option<u8> = None;
    let mut mp_ph_run = 0usize;
    let mut mp_after_ph_z = 0usize;
    // P73-T05, P74-T04 & P74-T05: When fixed-den overflow digits exist and a fraction was emitted:
    // - If the whole or numerator part contains `?` (`?/1"z"3276700000`, `?/1"q"123`,
    //   `# ?/99999"end"`), Excel holds overflow digits until the tail placeholder state machine
    //   (emitting `"21362/1z32767107200000"`, `"38/1q123"`, `" 1/99999end"`).
    // - If NEITHER whole nor numerator contains `?` (`#/1"q"999000`, `0/1"q"123`, `#/1"q"123`,
    //   `# #/99999"end"`, `#/8"a"00`), Excel ALWAYS emits overflow digits BEFORE `trailing_den_lit`
    //   (`"10973/15960q999000"`, `"38/123q123"`, `"1/999990end"`, `"11/86a00"`).
    let flush_extra_before_tail_lit =
        fixed_den.is_some() && !has_any_question && frac_emitted && after_sep_extra.is_none();
    if !skip_trailing_den_lit {
        if flush_extra_before_tail_lit && extra_pos < extra_bytes.len() {
            if let Ok(rem) = std::str::from_utf8(&extra_bytes[extra_pos..]) {
                if !rem.is_empty() {
                    parts.push(RenderedPart::Text(rem.to_string()));
                }
            }
            extra_pos = extra_bytes.len();
        } else if after_sep_extra.is_some() {
            extra_pos = extra_bytes.len();
        }
        if let Some(tail) = trailing_den_lit {
            prev_tail_was_digit = tail.bytes().last().is_some_and(|b| b.is_ascii_digit());
            if has_any_question && after_sep_extra.is_some() && !frac_emitted {
                parts.push(RenderedPart::Text(" ".repeat(tail.chars().count())));
            } else {
                parts.push(RenderedPart::Literal(tail));
            }
        }
        if has_any_question && frac_emitted {
            if let Some(ref extra) = after_sep_extra {
                if !extra.is_empty() {
                    if let Some(dot_rel) = tokens[hide_fraction_tail_until..]
                        .iter()
                        .position(|t| matches!(t, FormatToken::DecimalPoint))
                    {
                        for tok in
                            &tokens[hide_fraction_tail_until..hide_fraction_tail_until + dot_rel]
                        {
                            emit_non_digit_token(tok, false, &mut parts);
                        }
                        hide_fraction_tail_until += dot_rel;
                    }
                    parts.push(RenderedPart::Text(extra.clone()));
                }
            }
        }
    }
    let scale_comma_end = last_den_tok_end + bare_trailing_comma_count;
    for (abs_idx, tok) in tokens.iter().enumerate().skip(hide_fraction_tail_until) {
        if abs_idx >= last_den_tok_end && abs_idx < scale_comma_end {
            continue;
        }
        if in_mixed_tail_frac && mp_after_ph_z > 0 && !matches!(tok, FormatToken::DigitZero) {
            let diff = mp_ph_run.abs_diff(mp_after_ph_z);
            if diff != 0 {
                mp_rem = diff;
            }
            mp_prev = None;
            mp_ph_run = 0;
            mp_after_ph_z = 0;
        }
        match tok {
            FormatToken::DigitZero if fixed_den.is_some() && in_mixed_tail_frac => {
                parts.push(RenderedPart::Text("0".to_string()));
                if mp_rem > 0 && mp_seen_non0 {
                    mp_rem -= 1;
                    if mp_rem == 0 {
                        mp_prev = None;
                    }
                } else if !mp_seen_non0 || mp_prev.is_none() {
                    mp_rem += 1;
                    mp_prev = Some(b'0');
                    mp_seen_non0 = false;
                } else if matches!(mp_prev, Some(b'#') | Some(b'?')) {
                    mp_after_ph_z += 1;
                } else {
                    mp_prev = None;
                }
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DigitHash if fixed_den.is_some() && in_mixed_tail_frac => {
                mp_seen_non0 = true;
                if mp_rem > 0 {
                    mp_rem -= 1;
                    parts.push(RenderedPart::Text("0".to_string()));
                    mp_prev = None;
                    mp_ph_run = 0;
                } else if mp_prev.is_some_and(|p| p != b'#') {
                    parts.push(RenderedPart::Text("0".to_string()));
                    mp_prev = None;
                    mp_ph_run = 0;
                } else {
                    mp_ph_run = if mp_prev == Some(b'#') {
                        mp_ph_run + 1
                    } else {
                        1
                    };
                    mp_prev = Some(b'#');
                }
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DigitQuestion if fixed_den.is_some() && in_mixed_tail_frac => {
                mp_seen_non0 = true;
                if mp_rem > 0 {
                    mp_rem -= 1;
                    parts.push(RenderedPart::Text("0".to_string()));
                    mp_prev = None;
                    mp_ph_run = 0;
                } else if mp_prev.is_some_and(|p| p != b'?') {
                    parts.push(RenderedPart::Text("0".to_string()));
                    mp_prev = None;
                    mp_ph_run = 0;
                } else {
                    parts.push(RenderedPart::Text(" ".to_string()));
                    mp_ph_run = if mp_prev == Some(b'?') {
                        mp_ph_run + 1
                    } else {
                        1
                    };
                    mp_prev = Some(b'?');
                }
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DigitZero if fixed_den.is_some() => {
                if deficit > 0 {
                    deficit -= 1;
                    parts.push(RenderedPart::Literal("0".to_string()));
                } else {
                    let rem = std::str::from_utf8(&extra_bytes[extra_pos..]).unwrap_or("");
                    let zeros = "0".repeat(1 + q_cnt);
                    if rem.is_empty() {
                        parts.push(RenderedPart::Literal(zeros));
                    } else {
                        parts.push(RenderedPart::Text(format!("{rem}{zeros}")));
                    }
                    extra_pos = extra_bytes.len();
                }
                pending_q_zeros += 1 + q_cnt + q_sp;
                q_cnt = 0;
                q_sp = 0;
                if mp_pre_extra > 0 {
                    mp_pre_rem += mp_pre_extra;
                    mp_pre_extra = 0;
                }
                mp_pre_rem += 1;
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DigitHash if fixed_den.is_some() => {
                if deficit > 0 {
                    deficit -= 1;
                } else {
                    let rem = std::str::from_utf8(&extra_bytes[extra_pos..]).unwrap_or("");
                    let zeros = "0".repeat(1 + q_cnt);
                    if rem.is_empty() {
                        parts.push(RenderedPart::Literal(zeros));
                    } else {
                        parts.push(RenderedPart::Text(format!("{rem}{zeros}")));
                    }
                    extra_pos = extra_bytes.len();
                }
                pending_q_zeros += 1 + q_cnt + q_sp;
                q_cnt = 0;
                q_sp = 0;
                if mp_pre_extra > 0 {
                    mp_pre_rem += mp_pre_extra;
                    mp_pre_extra = 0;
                }
                mp_pre_rem += 1;
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DigitQuestion if fixed_den.is_some() => {
                if deficit > 0 {
                    deficit -= 1;
                    parts.push(RenderedPart::Literal("0".to_string()));
                } else if extra_pos < extra_bytes.len() {
                    let ch = extra_bytes[extra_pos] as char;
                    extra_pos += 1;
                    q_cnt += 1;
                    parts.push(RenderedPart::Text(ch.to_string()));
                } else if pending_q_zeros > 0 {
                    pending_q_zeros -= 1;
                    q_cnt += 1;
                    parts.push(RenderedPart::Literal("0".to_string()));
                } else {
                    q_sp += 1;
                    parts.push(RenderedPart::Literal(" ".to_string()));
                }
                if mp_pre_rem > 0 {
                    mp_pre_rem -= 1;
                    mp_pre_extra += 1;
                } else {
                    mp_pre_q_sp += 1;
                }
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            FormatToken::DecimalPoint => {
                // P92-T03a & P93-T03b: Flush remaining fixed-den overflow digits right before `.`
                // in mixed `? 3/5"a".##` (`"  3/5a0000."`).
                if fixed_den.is_some() && frac_emitted && extra_pos < extra_bytes.len() {
                    if let Ok(rem) = std::str::from_utf8(&extra_bytes[extra_pos..]) {
                        if !rem.is_empty() {
                            parts.push(RenderedPart::Text(rem.to_string()));
                        }
                    }
                    extra_pos = extra_bytes.len();
                }
                prev_tail_was_digit = false;
                prev_tail_was_comma = false;
                prev_tail_was_dot = true;
                if in_mixed_tail_frac {
                    mp_seen_non0 = true;
                    if mp_prev.is_some() {
                        mp_prev = Some(b'l');
                    }
                } else {
                    in_mixed_tail_frac = true;
                    if mp_pre_rem > 0 {
                        mp_rem = mp_pre_rem;
                        mp_seen_non0 = true;
                        mp_prev = None;
                    } else if mp_pre_q_sp > 0 {
                        mp_rem = 1;
                        mp_seen_non0 = true;
                        mp_prev = None;
                    } else if deficit > 0 {
                        mp_rem = deficit;
                        mp_seen_non0 = true;
                        mp_prev = None;
                    } else {
                        mp_rem = 0;
                        mp_seen_non0 = false;
                        mp_prev = None;
                    }
                    mp_ph_run = 0;
                    mp_after_ph_z = 0;
                }
                parts.push(RenderedPart::Literal(".".to_string()));
            }
            FormatToken::GroupingOrScaleComma => {
                // P65-T04, P65-T06 & P93-T03a: Swallow ALL contiguous commas directly after `.`
                // (`0 3/5"a".,0`, `0 3/5"a".,,0`, `0 3/5 .,0`, `0 3/5"a".,#`, `0 3/5"a".,?`),
                // collapse consecutive post-literal commas, and suppress commas directly after a
                // digit.
                if !prev_tail_was_digit && !prev_tail_was_comma && !prev_tail_was_dot {
                    parts.push(RenderedPart::Literal(",".to_string()));
                    prev_tail_was_comma = true;
                }
            }
            FormatToken::Literal(lit) => {
                prev_tail_was_digit = lit.bytes().last().is_some_and(|b| b.is_ascii_digit());
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
                if in_mixed_tail_frac {
                    mp_seen_non0 = true;
                    if mp_prev.is_some() {
                        mp_prev = Some(b'l');
                    }
                }
                let mut prev_c = false;
                parts.push(RenderedPart::Literal(collapse_bare_colons(
                    lit,
                    &mut prev_c,
                )));
            }
            FormatToken::QuotedLiteral(lit) => {
                prev_tail_was_digit = false;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
                if in_mixed_tail_frac {
                    mp_seen_non0 = true;
                    if mp_prev.is_some() {
                        mp_prev = Some(b'l');
                    }
                }
                parts.push(RenderedPart::Literal(lit.clone()));
            }
            FormatToken::DigitZero => {
                parts.push(RenderedPart::Literal("0".to_string()));
                prev_tail_was_digit = true;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
            }
            other => {
                prev_tail_was_digit = false;
                prev_tail_was_comma = false;
                prev_tail_was_dot = false;
                emit_non_digit_token(other, false, &mut parts);
            }
        }
    }

    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
        color_rgb: sec.color_rgb,
    })
}

struct ParsedFractionDen {
    fixed_den: Option<u64>,
    fixed_den_prefix: Vec<FormatToken>,
    fixed_den_raw: Option<String>,
    den_tokens: Vec<FormatToken>,
    den_end: usize,
    last_den_tok_end: usize,
    ends_with_digit: bool,
    trailing_den_lit: Option<String>,
    force_zero_den_err: bool,
    force_quoted_dot_comma_err: bool,
    after_sep_extra: Option<String>,
}

fn parse_fraction_denominator(
    after_slash: &[FormatToken],
    base_idx: usize,
) -> Result<ParsedFractionDen, FormatError> {
    // P65-T04 & P67-T02: Inspect the FIRST contiguous digit/placeholder run after `/`.
    // Reject only when that first run mixes unquoted ASCII digits `1..=9` with `?`/`#`
    // (`?/16?`, `?/?16`, `?/"x"16#`), while accepting quoted-literal-separated tails (`?/1"x"6?`,
    // `?/16"x"?`, `?/?"x"16`) and quoted digits (`?/"1"??`, `?/??"1"`).
    let mut first_started = false;
    let mut first_has_var = false;
    let mut first_has_fixed_nz = false;
    for tok in after_slash {
        match tok {
            FormatToken::DigitHash | FormatToken::DigitQuestion => {
                first_started = true;
                first_has_var = true;
            }
            FormatToken::DigitZero => {
                first_started = true;
            }
            FormatToken::Literal(s) => {
                if !first_started {
                    if let Some(dpos) = s.bytes().position(|b| b.is_ascii_digit()) {
                        first_started = true;
                        let run = &s[dpos..];
                        let dlen = run.bytes().take_while(|b| b.is_ascii_digit()).count();
                        if run[..dlen].bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                            first_has_fixed_nz = true;
                        }
                        if dpos + dlen < s.len() {
                            break;
                        }
                    }
                } else {
                    let dlen = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                    if dlen == 0 {
                        break;
                    }
                    if s[..dlen].bytes().any(|b| (b'1'..=b'9').contains(&b)) {
                        first_has_fixed_nz = true;
                    }
                    if dlen < s.len() {
                        break;
                    }
                }
            }
            _ => {
                if first_started {
                    break;
                }
            }
        }
    }
    if first_has_var && first_has_fixed_nz {
        return Err(FormatError::InvalidValue);
    }

    if !first_has_var && first_has_fixed_nz {
        // P64-T03 & P65-T04: Scan for an optional non-digit prefix (`?/"x"16`, `?/_a16`,
        // `?/,16`, `?/,,16`) followed by the first contiguous unquoted digit run (`?/016`,
        // `?/008`, `?/1"x"6`, `?/16"x"2`, `?/16"x"0`). Quoted literals (`FormatToken::QuotedLiteral`)
        // never contribute fixed-denominator digits.
        let mut prefix_tokens: Vec<FormatToken> = Vec::new();
        let mut first_digits = String::new();
        let mut idx = 0usize;
        let mut trailing_lit: Option<String> = None;
        let mut prev_prefix_comma = false;

        while idx < after_slash.len() {
            if first_digits.is_empty() {
                match &after_slash[idx] {
                    FormatToken::DigitZero => {
                        first_digits.push('0');
                        prev_prefix_comma = false;
                        idx += 1;
                    }
                    FormatToken::Literal(lit) => {
                        if let Some(dpos) = lit.bytes().position(|b| b.is_ascii_digit()) {
                            if dpos > 0 {
                                prefix_tokens.push(FormatToken::Literal(lit[..dpos].to_string()));
                            }
                            let dlen = lit[dpos..]
                                .bytes()
                                .take_while(|b| b.is_ascii_digit())
                                .count();
                            first_digits.push_str(&lit[dpos..dpos + dlen]);
                            idx += 1;
                            if dpos + dlen < lit.len() {
                                let mut prev_c = false;
                                trailing_lit =
                                    Some(collapse_bare_colons(&lit[dpos + dlen..], &mut prev_c));
                                break;
                            }
                        } else {
                            prefix_tokens.push(FormatToken::Literal(lit.clone()));
                            prev_prefix_comma = false;
                            idx += 1;
                        }
                    }
                    FormatToken::GroupingOrScaleComma => {
                        // P65-T04: Collapse consecutive leading commas before the first fixed-den
                        // digit into a single literal `,` (`?/,16`, `?/,,16` -> `5/,16`).
                        if !prev_prefix_comma {
                            prefix_tokens.push(FormatToken::Literal(",".to_string()));
                            prev_prefix_comma = true;
                        }
                        idx += 1;
                    }
                    other => {
                        prefix_tokens.push(other.clone());
                        prev_prefix_comma = false;
                        idx += 1;
                    }
                }
            } else {
                match &after_slash[idx] {
                    FormatToken::DigitZero => {
                        first_digits.push('0');
                        idx += 1;
                    }
                    FormatToken::Literal(lit) => {
                        let dlen = lit.bytes().take_while(|b| b.is_ascii_digit()).count();
                        if dlen == 0 {
                            break;
                        }
                        first_digits.push_str(&lit[..dlen]);
                        idx += 1;
                        if dlen < lit.len() {
                            let mut prev_c = false;
                            trailing_lit = Some(collapse_bare_colons(&lit[dlen..], &mut prev_c));
                            break;
                        }
                    }
                    _ => break,
                }
            }
        }

        if first_digits.chars().any(|c| ('1'..='9').contains(&c)) {
            if first_digits.len() > 5 {
                return Err(FormatError::InvalidValue);
            }
            let mut effective_d = first_digits
                .parse::<u64>()
                .map_err(|_| FormatError::InvalidValue)?;
            if effective_d == 0 || effective_d > 99_999 {
                return Err(FormatError::InvalidValue);
            }

            // P64-T03, P65-T04, P66-T05C, P68-T02 & P69-T02: Any subsequent digit/placeholder run
            // after interleaved literals/spaces overwrites `effective_d`:
            // - A direct comma between `first_digits` and an immediately following ASCII digit
            //   (`?/1,6`, `?/1,0`) rejects with `#VALUE!`; once any non-comma separator has been
            //   seen (`?/1"x"6,2`, `?/1"x"6,0`, `?/1"x"6?,2`, `?/1"x"6#,2`), commas inside a
            //   subsequent digit run simply continue the run.
            // - A pure `?`/`#`/all-zero run (`?/16"x"?`, `?/25"x"#`, `?/16"x"0?`, `?/16"x"0`) OR
            //   a subsequent digit run exceeding 5 digits / `99_999` (`?/1"x"12345?0`,
            //   `?/1"x"123456`) sets `effective_d = 0`, activating variable rational approximation.
            // - Trailing `?`/`#` advance `last_fixed_tok_end` and `ends_with_digit`, so bare
            //   commas AFTER `?`/`#` (`?/1"x"6?,`, `?/16"x"?,`) scale by `1000^k` while commas
            //   BEFORE `?`/`#` (`?/1"x"6,?`, `?/16"x",?`) do not.
            let mut cur_digits = String::new();
            let mut run_active = false;
            let mut prev_was_digit = trailing_lit.is_none();
            let mut saw_non_comma_sep = trailing_lit.is_some();
            let mut saw_comma_after_digit = false;
            let mut direct_comma_between_digits = false;
            let mut last_fixed_tok_end = base_idx + idx;
            let mut ends_with_digit = trailing_lit.is_none();
            let mut seen_dot = false;
            let mut dot_count = 0usize;
            let mut post_dot_had_ph = false;
            let mut post_dot_lead_zeros = 0usize;
            let mut post_dot_seen_sep_after_z = false;
            let mut direct_dot_active = false;
            let mut direct_dot_acc = 0u32;
            let mut direct_dot_lead_zero = false;
            let mut direct_dot_seen_digit = false;
            let mut saw_tail_digit_run = false;
            let mut saw_colon_before_dot = false;
            let mut saw_dot_after_colon = false;
            let mut prev_was_comma_tok = false;
            let mut force_zero_den_err = false;
            let mut force_quoted_dot_comma_err = false;
            let mut sep_tail_acc = 0u32;
            let mut sep_tail_active = false;
            let mut pre_dot_saw_comma_before_run = false;
            let mut locked_pre_dot_comma_d = false;
            let mut after_sep_mode = false;
            let mut after_sep_skipped_first = false;
            let mut after_sep_digits = String::new();
            let flush_run = |cur: &mut String,
                             active: &mut bool,
                             eff: &mut u64,
                             bad_comma: &mut bool|
             -> Result<(), FormatError> {
                if *active {
                    if *bad_comma {
                        return Err(FormatError::InvalidValue);
                    }
                    if cur.is_empty() {
                        *eff = 0;
                    } else {
                        // P70-T02 & P71-T01: `EXCEL.EXE` parses the subsequent fixed-denominator run
                        // into a saturating unsigned 32-bit accumulator (`u32::MAX = 4_294_967_295`),
                        // then passes the low 16 bits `w16 = (acc & 0xFFFF) as u16` directly to the
                        // denominator evaluator: `1..=32_768` stays fixed, while `0` and
                        // `32_769..=65_535` fall back to variable rational with
                        // `max_den_limit = 10^((65536 - d16).min(7))` (`65535 -> 10`, `0 -> 10^7`).
                        // Verified: `32768->32768`, `65535->65535 (max_den=10)`, `65536->0`,
                        // `65537->1`, `2147483648->0`, `3276700000->31072`, `>=4294967295->65535`.
                        let mut acc = 0u32;
                        for b in cur.bytes() {
                            if b.is_ascii_digit() {
                                acc = acc.saturating_mul(10).saturating_add(u32::from(b - b'0'));
                            }
                        }
                        *eff = u64::from((acc & 0xFFFF) as u16);
                    }
                    *bad_comma = false;
                    *active = false;
                    cur.clear();
                }
                Ok(())
            };

            if let Some(rem) = &trailing_lit {
                for b in rem.bytes() {
                    if b == b':' && !seen_dot {
                        saw_colon_before_dot = true;
                    }
                    if b.is_ascii_digit() {
                        if saw_comma_after_digit && !saw_non_comma_sep {
                            direct_comma_between_digits = true;
                        }
                        cur_digits.push(b as char);
                        run_active = true;
                        prev_was_digit = true;
                        saw_comma_after_digit = false;
                        ends_with_digit = true;
                    } else {
                        flush_run(
                            &mut cur_digits,
                            &mut run_active,
                            &mut effective_d,
                            &mut direct_comma_between_digits,
                        )?;
                        prev_was_digit = false;
                        saw_non_comma_sep = true;
                        saw_comma_after_digit = false;
                        direct_comma_between_digits = false;
                        ends_with_digit = false;
                    }
                }
            }
            for (rel_i, tok) in after_slash[idx..].iter().enumerate() {
                let is_comma_this_tok = matches!(tok, FormatToken::GroupingOrScaleComma)
                    || matches!(
                        tok,
                        FormatToken::Literal(s) | FormatToken::QuotedLiteral(s) if s == ","
                    );
                match tok {
                    FormatToken::DigitZero => {
                        if after_sep_mode {
                            if !after_sep_skipped_first {
                                after_sep_skipped_first = true;
                            } else {
                                after_sep_digits.push('0');
                            }
                        } else if !seen_dot {
                            if saw_comma_after_digit && !saw_non_comma_sep {
                                direct_comma_between_digits = true;
                            }
                            cur_digits.push('0');
                            run_active = true;
                            prev_was_digit = true;
                            saw_comma_after_digit = false;
                        } else if !post_dot_had_ph && !direct_dot_seen_digit {
                            post_dot_lead_zeros += 1;
                            if post_dot_lead_zeros == 1 && !post_dot_seen_sep_after_z {
                                direct_dot_lead_zero = true;
                            } else {
                                direct_dot_active = false;
                            }
                        } else {
                            // P97-T02e: `0 3/5"a".1,0"b"2?` has a later non-digit separator before
                            // `?` -> keep `post_dot_had_ph = false` so the trailing `2` still sets `effective_d = 2`.
                            let has_later_sep_and_digit = after_slash[idx + rel_i + 1..]
                                .iter()
                                .any(|t| {
                                    matches!(
                                        t,
                                        FormatToken::QuotedLiteral(_)
                                            | FormatToken::SkipWidth(_)
                                            | FormatToken::FillRepeat(_)
                                    ) || matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| !b.is_ascii_digit()))
                                })
                                && after_slash[idx + rel_i + 1..]
                                    .iter()
                                    .any(|t| matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| (b'1'..=b'9').contains(&b))));
                            if has_later_sep_and_digit {
                                direct_dot_active = false;
                                post_dot_seen_sep_after_z = true;
                            } else {
                                post_dot_had_ph = true;
                                direct_dot_active = false;
                            }
                        }
                        sep_tail_active = false;
                        sep_tail_acc = 0;
                        last_fixed_tok_end = base_idx + idx + rel_i + 1;
                        ends_with_digit = true;
                    }
                    FormatToken::DigitQuestion | FormatToken::DigitHash => {
                        if !seen_dot {
                            if saw_comma_after_digit && !saw_non_comma_sep {
                                direct_comma_between_digits = true;
                            }
                            run_active = true;
                            prev_was_digit = true;
                            saw_comma_after_digit = false;
                        } else {
                            post_dot_had_ph = true;
                            direct_dot_active = false;
                        }
                        sep_tail_active = false;
                        sep_tail_acc = 0;
                        last_fixed_tok_end = base_idx + idx + rel_i + 1;
                        ends_with_digit = true;
                    }
                    FormatToken::Literal(lit) => {
                        let mut saw_d = false;
                        if !seen_dot {
                            if prev_was_comma_tok {
                                pre_dot_saw_comma_before_run = true;
                            }
                            for b in lit.bytes() {
                                if b.is_ascii_digit() {
                                    if saw_comma_after_digit && !saw_non_comma_sep {
                                        direct_comma_between_digits = true;
                                    }
                                    cur_digits.push(b as char);
                                    run_active = true;
                                    prev_was_digit = true;
                                    saw_comma_after_digit = false;
                                    saw_d = true;
                                    saw_tail_digit_run = true;
                                } else {
                                    flush_run(
                                        &mut cur_digits,
                                        &mut run_active,
                                        &mut effective_d,
                                        &mut direct_comma_between_digits,
                                    )?;
                                    prev_was_digit = false;
                                    if b != b',' {
                                        saw_non_comma_sep = true;
                                        pre_dot_saw_comma_before_run = false;
                                    } else {
                                        pre_dot_saw_comma_before_run = true;
                                    }
                                    saw_comma_after_digit = false;
                                    direct_comma_between_digits = false;
                                }
                            }
                            if saw_d {
                                last_fixed_tok_end = base_idx + idx + rel_i + 1;
                                ends_with_digit =
                                    lit.bytes().last().is_some_and(|b| b.is_ascii_digit());
                            }
                        } else if after_sep_mode && lit.bytes().all(|b| b.is_ascii_digit()) {
                            if !after_sep_skipped_first {
                                after_sep_skipped_first = true;
                            } else {
                                after_sep_digits.push_str(lit);
                            }
                            last_fixed_tok_end = base_idx + idx + rel_i + 1;
                            ends_with_digit = true;
                        } else if lit.bytes().any(|b| b.is_ascii_digit()) {
                            // P93-T03e, P94-T02a, P95-T02a/b, P96-T01c/d & P97-T02d/e:
                            // - Post-dot direct digit runs accumulate their digit sum across `.`
                            //   AND `,` (`0 3/5"a".12,34? -> 10`, `.12.34,5? -> 15`, `.1,2? -> 3`,
                            //   `0 3/5"a",1.2,0 -> 3`).
                            // - Non-digit-prefixed/separated runs (`.a12?`, `.01"b"2?`, `.01 2?`,
                            //   `.01 2,3? -> 23`, `.001"b"20 -> 20`, `.01_x2?`, `.01*x2?`,
                            //   `.01.23.4?` with leading zero and multiple dots) use the trailing
                            //   base-10 digit run immediately before a placeholder (`0`/`#`/`?`),
                            //   continuing across `,` and trailing `DigitZero`.
                            let all_digits = lit.bytes().all(|b| b.is_ascii_digit());
                            let next_is_ph = after_slash[idx + rel_i + 1..]
                                .iter()
                                .find(|nt| {
                                    !matches!(
                                        nt,
                                        FormatToken::GroupingOrScaleComma
                                            | FormatToken::DecimalPoint
                                    )
                                })
                                .is_some_and(|nt| {
                                    matches!(
                                        nt,
                                        FormatToken::DigitZero
                                            | FormatToken::DigitQuestion
                                            | FormatToken::DigitHash
                                    )
                                });
                            let has_later_ph = after_slash[idx + rel_i + 1..].iter().any(|nt| {
                                matches!(
                                    nt,
                                    FormatToken::DigitZero
                                        | FormatToken::DigitQuestion
                                        | FormatToken::DigitHash
                                )
                            });
                            if !post_dot_had_ph && !has_later_ph {
                                // P92-T03f: Standalone trailing digit literal (`3/5"a".,1`,
                                // `3/5"a".16`) with NO following placeholder keeps fixed `den = 5`.
                                saw_tail_digit_run = true;
                            }
                            if direct_dot_active && all_digits {
                                if !direct_dot_seen_digit {
                                    direct_dot_seen_digit = true;
                                    if post_dot_lead_zeros == 0 {
                                        direct_dot_lead_zero =
                                            lit.as_bytes().first() == Some(&b'0');
                                    }
                                }
                                let has_comma_after_dot_now = after_slash[idx..idx + rel_i]
                                    .iter()
                                    .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                                    .any(|t| {
                                        matches!(t, FormatToken::GroupingOrScaleComma)
                                            || matches!(
                                                t,
                                                FormatToken::Literal(s)
                                                    | FormatToken::QuotedLiteral(s)
                                                    if s == ","
                                            )
                                    });
                                if post_dot_lead_zeros == 0 || !has_comma_after_dot_now {
                                    for b in lit.bytes() {
                                        direct_dot_acc =
                                            direct_dot_acc.saturating_add(u32::from(b - b'0'));
                                    }
                                }
                                sep_tail_active = false;
                                sep_tail_acc = 0;
                            } else {
                                direct_dot_active = false;
                                if !all_digits {
                                    post_dot_seen_sep_after_z = true;
                                }
                                let tail_d_len =
                                    lit.bytes().rev().take_while(|b| b.is_ascii_digit()).count();
                                let tail_d = &lit.as_bytes()[lit.len() - tail_d_len..];
                                if sep_tail_active && prev_was_comma_tok && all_digits {
                                    for &b in tail_d {
                                        sep_tail_acc = sep_tail_acc
                                            .saturating_mul(10)
                                            .saturating_add(u32::from(b - b'0'));
                                    }
                                } else {
                                    let mut acc = 0u32;
                                    for &b in tail_d {
                                        acc = acc
                                            .saturating_mul(10)
                                            .saturating_add(u32::from(b - b'0'));
                                    }
                                    sep_tail_acc = acc;
                                    sep_tail_active = tail_d_len > 0;
                                }
                            }
                            if !post_dot_had_ph && next_is_ph {
                                let single_dot_lead_zero =
                                    dot_count == 1 && direct_dot_active && direct_dot_lead_zero;
                                let multi_dot_lead_zero =
                                    dot_count >= 2 && direct_dot_active && direct_dot_lead_zero;
                                if direct_dot_active
                                    && !multi_dot_lead_zero
                                    && !single_dot_lead_zero
                                    && direct_dot_acc > 0
                                {
                                    effective_d = u64::from((direct_dot_acc & 0xFFFF) as u16);
                                    saw_tail_digit_run = true;
                                } else if multi_dot_lead_zero && direct_dot_acc >= 10 {
                                    effective_d = 1;
                                    saw_tail_digit_run = true;
                                } else if !direct_dot_active
                                    && !locked_pre_dot_comma_d
                                    && (post_dot_seen_sep_after_z || post_dot_lead_zeros == 0)
                                    && sep_tail_active
                                    && sep_tail_acc > 0
                                {
                                    // P97-T02e: Fold immediately trailing `DigitZero` tokens (`20` in `.001"b"20`).
                                    let mut acc = sep_tail_acc;
                                    for nt in &after_slash[idx + rel_i + 1..] {
                                        if matches!(nt, FormatToken::DigitZero) {
                                            acc = acc.saturating_mul(10);
                                        } else {
                                            break;
                                        }
                                    }
                                    effective_d = u64::from((acc & 0xFFFF) as u16);
                                    saw_tail_digit_run = true;
                                }
                            }
                            last_fixed_tok_end = base_idx + idx + rel_i + 1;
                            ends_with_digit =
                                lit.bytes().last().is_some_and(|b| b.is_ascii_digit());
                        } else if !lit.is_empty() {
                            direct_dot_active = false;
                            sep_tail_active = false;
                            sep_tail_acc = 0;
                        }
                    }
                    FormatToken::GroupingOrScaleComma => {
                        if seen_dot
                            && after_slash[idx..idx + rel_i]
                                .iter()
                                .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                                .skip(1)
                                .any(|t| {
                                    matches!(
                                        t,
                                        FormatToken::DigitZero
                                            | FormatToken::DigitQuestion
                                            | FormatToken::DigitHash
                                    ) || matches!(
                                        t,
                                        FormatToken::Literal(s)
                                            if s.bytes().any(|b| b.is_ascii_digit())
                                    )
                                })
                            && !after_sep_mode
                            && !prefix_tokens
                                .iter()
                                .any(|t| matches!(t, FormatToken::QuotedLiteral(_)))
                            && !after_slash[idx..].iter().any(is_digit_placeholder)
                            && !after_slash[idx..idx + rel_i].iter().any(|t| {
                                matches!(
                                    t,
                                    FormatToken::QuotedLiteral(_)
                                        | FormatToken::SkipWidth(_)
                                        | FormatToken::FillRepeat(_)
                                )
                            })
                        {
                            // P101-T04: `0 1/2.3,4"a",5` / `0 1/2.3,4` (unquoted direct `.` + `,`
                            // after a fixed denominator) fails with `#VALUE!` for every input.
                            return Err(FormatError::InvalidValue);
                        }
                        if prev_was_digit {
                            saw_comma_after_digit = true;
                        }
                    }
                    FormatToken::DecimalPoint => {
                        // P92-T03d & P92-T03h: Flush any preceding digit run (`3/5"a",16.#` keeps
                        // `16`), then mark `seen_dot` so trailing `.0`/`.#`/`.?` placeholders do not
                        // clobber `effective_d`.
                        if seen_dot && prev_was_comma_tok {
                            // P97-T02b: `,` immediately before `.` after `seen_dot` (`.16,.0`)
                            // fails with `#VALUE!` / `###` for every non-zero value.
                            force_zero_den_err = true;
                        }
                        // P98-T03b: Preserve full pre-dot comma-grouped integer (`cur_digits`) into
                        // `direct_dot_acc` before `flush_run` clears it (`,1.2->1+2=3`,
                        // `,1,2.3->12+3=15`, `1,2.3,4->12+3+4=19`, `1,2,3.4->123+4=127`).
                        let pre_dot_dot_acc = if !seen_dot
                            && (pre_dot_saw_comma_before_run
                                || direct_comma_between_digits
                                || after_slash[idx + rel_i + 1..]
                                    .iter()
                                    .any(|t| matches!(t, FormatToken::GroupingOrScaleComma)))
                            && !cur_digits.is_empty()
                        {
                            cur_digits.parse::<u32>().unwrap_or(0)
                        } else {
                            0
                        };
                        flush_run(
                            &mut cur_digits,
                            &mut run_active,
                            &mut effective_d,
                            &mut direct_comma_between_digits,
                        )?;
                        if !seen_dot {
                            direct_dot_active = true;
                            direct_dot_acc = pre_dot_dot_acc;
                            direct_dot_lead_zero = false;
                            direct_dot_seen_digit = false;
                            post_dot_lead_zeros = 0;
                            post_dot_seen_sep_after_z = false;
                        }
                        seen_dot = true;
                        dot_count += 1;
                        if saw_colon_before_dot {
                            saw_dot_after_colon = true;
                        }
                        prev_was_digit = false;
                        saw_non_comma_sep = true;
                        saw_comma_after_digit = false;
                        direct_comma_between_digits = false;
                        sep_tail_active = false;
                        sep_tail_acc = 0;
                    }
                    FormatToken::Percent => {}
                    _ => {
                        if !seen_dot && matches!(tok, FormatToken::QuotedLiteral(s) if s == ",") {
                            pre_dot_saw_comma_before_run = true;
                        }
                        if seen_dot {
                            let has_comma_after_dot = {
                                let after_dot = after_slash[idx..idx + rel_i]
                                    .iter()
                                    .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                                    .skip(1);
                                let mut saw_d_after_dot = false;
                                let mut saw_c_after_d = false;
                                for t in after_dot {
                                    if matches!(
                                        t,
                                        FormatToken::DigitZero
                                            | FormatToken::DigitQuestion
                                            | FormatToken::DigitHash
                                    ) || matches!(
                                        t,
                                        FormatToken::Literal(s)
                                            if s.bytes().any(|b| b.is_ascii_digit())
                                    ) {
                                        saw_d_after_dot = true;
                                    } else if saw_d_after_dot
                                        && (matches!(t, FormatToken::GroupingOrScaleComma)
                                            || matches!(
                                                t,
                                                FormatToken::Literal(s)
                                                    | FormatToken::QuotedLiteral(s)
                                                    if s == ","
                                            ))
                                    {
                                        saw_c_after_d = true;
                                        break;
                                    }
                                }
                                saw_c_after_d
                            };
                            let is_sep_tok = matches!(
                                tok,
                                FormatToken::SkipWidth(_)
                                    | FormatToken::FillRepeat(_)
                                    | FormatToken::QuotedLiteral(_)
                            );
                            let has_comma_after_tok =
                                after_slash[idx + rel_i + 1..].iter().any(|t| {
                                    matches!(t, FormatToken::GroupingOrScaleComma)
                                        || matches!(
                                            t,
                                            FormatToken::Literal(s) | FormatToken::QuotedLiteral(s)
                                                if s == ","
                                        )
                                });
                            let has_later_ph_after_tok = after_slash[idx + rel_i + 1..]
                                .iter()
                                .any(is_digit_placeholder);
                            let is_direct_post_dot_sep = is_sep_tok
                                && !has_later_ph_after_tok
                                && has_comma_after_tok
                                && matches!(
                                    after_slash[idx..idx + rel_i].last(),
                                    Some(FormatToken::DecimalPoint)
                                );
                            if (direct_dot_active
                                && (pre_dot_saw_comma_before_run || direct_comma_between_digits))
                                || (has_comma_after_dot && is_sep_tok && has_comma_after_tok)
                                || is_direct_post_dot_sep
                            {
                                // P99-T06, P100-T07 & P101-T04: After `_x`/`*x`/`_a`/`"b"` following
                                // comma + `.`, skip the FIRST digit run and collect subsequent digits
                                // (for `0 3/5"a".0,1,2_x,3,4` -> `4`, `0 3/5"a".1,2"b"3,4` -> `4`,
                                // `0 1/2"m",1,2.3_x,4,5,6` -> `56`, `0 1/2"m",1,2.3_x,4,0,0` -> `00`).
                                after_sep_mode = true;
                                after_sep_skipped_first = false;
                                after_sep_digits.clear();
                                locked_pre_dot_comma_d = true;
                            }
                            direct_dot_active = false;
                            post_dot_seen_sep_after_z = true;
                        }
                        sep_tail_active = false;
                        sep_tail_acc = 0;
                        flush_run(
                            &mut cur_digits,
                            &mut run_active,
                            &mut effective_d,
                            &mut direct_comma_between_digits,
                        )?;
                        prev_was_digit = false;
                        saw_non_comma_sep = true;
                        saw_comma_after_digit = false;
                        direct_comma_between_digits = false;
                    }
                }
                prev_was_comma_tok = is_comma_this_tok;
            }
            flush_run(
                &mut cur_digits,
                &mut run_active,
                &mut effective_d,
                &mut direct_comma_between_digits,
            )?;
            if !post_dot_had_ph
                && after_slash[idx..].windows(3).any(|w| {
                    matches!(w[0], FormatToken::DecimalPoint)
                        && matches!(
                            &w[1],
                            FormatToken::QuotedLiteral(s)
                                if !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit())
                        )
                        && matches!(w[2], FormatToken::GroupingOrScaleComma)
                })
            {
                if trailing_lit.is_none()
                    && !prefix_tokens
                        .iter()
                        .any(|t| matches!(t, FormatToken::QuotedLiteral(_)))
                {
                    // P104-T04: `0 1/2."3",.4,.5` (no quoted literal before `.`) is invalid for
                    // every value including `0` (Excel returns `#VALUE!` and rejects NumberFormat).
                    return Err(FormatError::InvalidValue);
                }
                if !saw_tail_digit_run && post_dot_lead_zeros == 0 {
                    // P103-T02: `0 1/2"q"."2",.3,.4` fails with `#VALUE!`/`###` for `v!=0`
                    // even when trailing dot/comma runs set `wrap_scale_comma_count > 0`.
                    force_quoted_dot_comma_err = true;
                }
            }
            if seen_dot
                && !saw_tail_digit_run
                && !post_dot_had_ph
                && post_dot_lead_zeros == 0
                && prev_was_comma_tok
            {
                // P97-T02f: `0 3/5"a".,` succeeds at `v=0` and fails with `#VALUE!`/`###` for `v!=0`.
                force_zero_den_err = true;
            }
            if after_sep_mode {
                if after_sep_digits.is_empty() {
                    // P101-T04: Keep original fixed denominator (`0 1/2"m",1,2.3_x,4`:
                    // `0.001 -> 0m,12.3 ,4`, `12.5 -> 12 1/2m,12.3 ,4`).
                    saw_tail_digit_run = true;
                } else if after_sep_digits.bytes().all(|b| b == b'0') {
                    effective_d = 10u64.saturating_pow((after_sep_digits.len() as u32).min(4));
                    saw_tail_digit_run = true;
                } else {
                    let mut acc = 0u32;
                    for b in first_digits.bytes().chain(after_sep_digits.bytes()) {
                        acc = acc.saturating_mul(10).saturating_add(u32::from(b - b'0'));
                    }
                    effective_d = u64::from((acc & 0xFFFF) as u16);
                    saw_tail_digit_run = true;
                }
            } else if seen_dot
                && direct_dot_active
                && direct_dot_acc > 0
                && !post_dot_had_ph
                && (pre_dot_saw_comma_before_run
                    || direct_comma_between_digits
                    || after_slash[idx..]
                        .iter()
                        .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                        .any(|t| matches!(t, FormatToken::GroupingOrScaleComma)))
            {
                // P99-T06: Multi-comma denominators without a trailing placeholder
                // (`0 3/5"a",1,2,3,4,5.6`, `.5,6`, `,1,2,3.4,5,6`, `.4,5%`) still apply
                // the accumulated `pre_dot + sum(post_dot_digits)` suffix.
                effective_d = u64::from((direct_dot_acc & 0xFFFF) as u16);
                saw_tail_digit_run = true;
            } else if seen_dot
                && post_dot_lead_zeros >= 1
                && !post_dot_had_ph
                && (direct_dot_active || !post_dot_seen_sep_after_z)
                && after_slash[idx..]
                    .iter()
                    .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                    .any(|t| matches!(t, FormatToken::GroupingOrScaleComma))
                && (direct_dot_acc > 0
                    || after_slash[idx..]
                        .iter()
                        .skip_while(|t| !matches!(t, FormatToken::DecimalPoint))
                        .any(|t| matches!(t, FormatToken::Literal(s) if s.bytes().any(|b| b.is_ascii_digit()))))
            {
                let has_pct_tail = after_slash[idx..]
                    .iter()
                    .any(|t| matches!(t, FormatToken::Percent));
                // P100-T07, P101-T04 & P102-T05:
                // - `0 3/5"a".0,1,2%` / `.00,1,2%` -> `effective_d = 10` (`50a.0012%`).
                // - `0 3/5"a".0,1,2` / `.00,1,2` (no `%`) -> `effective_d = 65533` (variable rational
                //   with `max_den_limit = 10^3 = 1000`, so `0.2/0.25/0.5 -> 5`, `0.1/0.3/0.7/0.9 -> 50`,
                //   `0.001/0.567 -> 5000`).
                // P103-T02: `.0,1,2` / `.00,1,2` / `.000,1,2` (no `%`) use `d16 = 0`
                // (`max_den_limit = 10^7`, exact rational, e.g. `0.0005 -> 1/2000`, `0.4321 -> 1/20000`).
                effective_d = if has_pct_tail {
                    if !after_slash[..].iter().any(|t| {
                        matches!(
                            t,
                            FormatToken::QuotedLiteral(_)
                                | FormatToken::SkipWidth(_)
                                | FormatToken::FillRepeat(_)
                        )
                    }) {
                        if post_dot_lead_zeros >= 2 { 100 } else { 10 }
                    } else {
                        0
                    }
                } else {
                    0
                };
                saw_tail_digit_run = true;
            }
            if seen_dot && !saw_tail_digit_run && !saw_dot_after_colon && !after_sep_mode {
                effective_d = 0;
            }

            return Ok(ParsedFractionDen {
                fixed_den: Some(effective_d),
                fixed_den_prefix: prefix_tokens,
                fixed_den_raw: Some(first_digits),
                den_tokens: Vec::new(),
                den_end: base_idx + idx,
                last_den_tok_end: last_fixed_tok_end,
                ends_with_digit,
                trailing_den_lit: trailing_lit,
                force_zero_den_err,
                force_quoted_dot_comma_err,
                after_sep_extra: if after_sep_mode {
                    Some(after_sep_digits)
                } else {
                    None
                },
            });
        }
    }

    // P63-T05: Scan up to the final denominator digit placeholder, preserving interleaved literals
    // and spaces inside `den_tokens` and rejecting commas inside the denominator span (`#VALUE!`).
    let raw_last_den_digit = after_slash.iter().rposition(is_digit_placeholder);
    let last_den_digit = match raw_last_den_digit {
        Some(mut ld) => {
            // P99-T06 & P105-T03: `0 ?/?"a",1,2.3,4,0` / `# #/#"w".0,1,2,3%` — stop denominator
            // scan before a comma that follows a quoted literal or decimal point so trailing
            // placeholders/digits stay in the tail instead of failing the intra-denominator comma check.
            if let Some(c_pos) = after_slash[..=ld]
                .iter()
                .position(|t| matches!(t, FormatToken::GroupingOrScaleComma))
            {
                let has_quote_or_dot_before = after_slash[..c_pos].iter().any(|t| {
                    matches!(t, FormatToken::QuotedLiteral(_) | FormatToken::DecimalPoint)
                });
                if has_quote_or_dot_before {
                    if let Some(prev_d) =
                        after_slash[..c_pos].iter().rposition(is_digit_placeholder)
                    {
                        ld = prev_d;
                    }
                }
            }
            if let Some(q_pos) = after_slash[..=ld]
                .iter()
                .position(|t| matches!(t, FormatToken::QuotedLiteral(_)))
            {
                if after_slash[q_pos..=ld]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DecimalPoint))
                {
                    if let Some(prev_d) =
                        after_slash[..q_pos].iter().rposition(is_digit_placeholder)
                    {
                        ld = prev_d;
                    }
                }
            }
            ld
        }
        None => {
            return Ok(ParsedFractionDen {
                fixed_den: None,
                fixed_den_prefix: Vec::new(),
                fixed_den_raw: None,
                den_tokens: Vec::new(),
                den_end: base_idx,
                last_den_tok_end: base_idx,
                ends_with_digit: false,
                trailing_den_lit: None,
                force_zero_den_err: false,
                force_quoted_dot_comma_err: false,
                after_sep_extra: None,
            });
        }
    };
    let den_span = &after_slash[..=last_den_digit];
    if den_span
        .iter()
        .any(|t| matches!(t, FormatToken::GroupingOrScaleComma))
    {
        return Err(FormatError::InvalidValue);
    }
    Ok(ParsedFractionDen {
        fixed_den: None,
        fixed_den_prefix: Vec::new(),
        fixed_den_raw: None,
        den_tokens: den_span.to_vec(),
        den_end: base_idx + last_den_digit + 1,
        last_den_tok_end: base_idx + last_den_digit + 1,
        ends_with_digit: true,
        trailing_den_lit: None,
        force_zero_den_err: false,
        force_quoted_dot_comma_err: false,
        after_sep_extra: None,
    })
}

fn format_fraction_num(placeholders: &[FormatToken], num: u64) -> String {
    let digits = num.to_string();
    if digits.len() >= placeholders.len() {
        return digits;
    }
    let pad = placeholders.len() - digits.len();
    let mut out = String::with_capacity(placeholders.len());
    for tok in &placeholders[..pad] {
        match tok {
            FormatToken::DigitZero => out.push('0'),
            FormatToken::DigitQuestion => out.push(' '),
            FormatToken::DigitHash => {}
            _ => {}
        }
    }
    out.push_str(&digits);
    out
}

fn format_fraction_den_tokens(den_tokens: &[FormatToken], den: u64) -> String {
    // P61-T05A, P62-T05 & P63-T05: Exact variable denominator slot machine verified 521/521 on
    // contiguous `{#, 0, ?}` masks and 100/100 on interleaved-literal denominator masks
    // (`?"x"?`, `0"a"0`, `? ?`, `??"-"?`, `??"x"0?`, `??"x"##`, `??"x"?"y"??`, `"x"??`):
    // 1. Non-digit prefix before the first digit placeholder emits literally.
    // 2. The first contiguous digit run consumes `den`'s digits using `(d_idx, sp, pend0)`.
    // 3. After the primary run, interleaved literals transfer `pend0 += sp; sp = 0`; tail `#`
    //    suppresses its `'0'` while primary `?` spaces `prim_sp > 0` remain, else emits `'0'`;
    //    tail `0`/`#` set `tail_q = 1` causing the next `?` to emit `'0'`.
    let Some(first_d) = den_tokens.iter().position(is_digit_placeholder) else {
        return String::new();
    };
    let mut run_end = first_d;
    while run_end < den_tokens.len() && is_digit_placeholder(&den_tokens[run_end]) {
        run_end += 1;
    }

    let mut out = String::with_capacity(den_tokens.len() + 4);
    for tok in &den_tokens[..first_d] {
        match tok {
            FormatToken::Literal(l) => {
                let mut prev_c = false;
                out.push_str(&collapse_bare_colons(l, &mut prev_c));
            }
            FormatToken::QuotedLiteral(l) => out.push_str(l),
            FormatToken::SkipWidth(_) => out.push(' '),
            FormatToken::Percent => out.push('%'),
            _ => {}
        }
    }

    let primary = &den_tokens[first_d..run_end];
    let digits: Vec<char> = den.to_string().chars().collect();
    let k = digits.len();
    let n = primary.len();
    let mut d_idx = 0usize;
    let mut sp = 0usize;
    let mut pend0 = 0usize;
    if k >= n {
        for &ch in &digits {
            out.push(ch);
        }
    } else {
        for (i, tok) in primary.iter().enumerate() {
            let rem = n - i;
            let d_left = k - d_idx;
            match tok {
                FormatToken::DigitHash => {
                    if d_left >= rem && d_idx < k {
                        out.push(digits[d_idx]);
                        d_idx += 1;
                    } else {
                        pend0 += sp;
                        sp = 0;
                    }
                }
                FormatToken::DigitZero => {
                    if d_left >= rem && d_idx < k {
                        out.push(digits[d_idx]);
                        d_idx += 1;
                    } else {
                        out.push('0');
                        pend0 += sp;
                        sp = 0;
                    }
                }
                FormatToken::DigitQuestion => {
                    if d_idx < k {
                        out.push(digits[d_idx]);
                        d_idx += 1;
                    } else if pend0 > 0 {
                        out.push('0');
                        pend0 -= 1;
                    } else {
                        out.push(' ');
                        sp += 1;
                    }
                }
                _ => {}
            }
        }
    }

    let mut prim_sp = sp;
    let mut tail_q = 0usize;
    for tok in &den_tokens[run_end..] {
        match tok {
            FormatToken::DigitHash => {
                if prim_sp > 0 {
                    prim_sp -= 1;
                    pend0 = pend0.saturating_sub(1);
                } else {
                    out.push('0');
                }
                tail_q = 1;
            }
            FormatToken::DigitZero => {
                out.push('0');
                prim_sp = prim_sp.saturating_sub(1);
                pend0 = pend0.saturating_sub(1);
                tail_q = 1;
            }
            FormatToken::DigitQuestion => {
                if pend0 > 0 {
                    out.push('0');
                    pend0 -= 1;
                    prim_sp = prim_sp.saturating_sub(1);
                } else if tail_q > 0 {
                    out.push('0');
                    tail_q -= 1;
                } else {
                    out.push(' ');
                    sp += 1;
                }
            }
            FormatToken::Literal(l) => {
                let mut prev_c = false;
                out.push_str(&collapse_bare_colons(l, &mut prev_c));
                pend0 += sp;
                sp = 0;
            }
            FormatToken::QuotedLiteral(l) => {
                out.push_str(l);
                pend0 += sp;
                sp = 0;
            }
            FormatToken::SkipWidth(_) => {
                out.push(' ');
                pend0 += sp;
                sp = 0;
            }
            FormatToken::Percent => {
                out.push('%');
                pend0 += sp;
                sp = 0;
            }
            FormatToken::FillRepeat(_) => {
                pend0 += sp;
                sp = 0;
            }
            _ => {}
        }
    }
    out
}

/// Exact EXCEL.EXE continued-fraction convergent rational approximation `p / q` with `1 <= q <= max_den`
/// (matches `TEXT(3.1415926, "# ??/??") == "3  1/7 "` and `TEXT(3.1415926, "# ???/???") == "3  16/113"`).
/// P66-T04: Exact Safe Rust port of `EXCEL.EXE 20468` continued-fraction engine (`0x00ccb8b7..0x00ccbb8c`,
/// `ev_86afa136dcdf096b3c21f7e3de7f821753169075ac24b86680c251311722e06b`,
/// `ev_563fa4fa38c21e17cdb64156ad0871cc2ad7444c4750c89c83e30f46052e5b79`,
/// `ev_c94ad4522eb54378bf6d693e92ed1116d81a1217f1ae4173f3a48d598ce31c2b`):
/// uses signed 32-bit `MulDiv(p1, a, 1)` / `MulDiv(q1, a, 1)` overflow detection while updating
/// `p2 = p0 + MulDiv(p1, a, 1)` in unsigned 32-bit arithmetic (producing improper numerators up
/// to `4_294_967_293`, e.g. `2147483646.6 -> 4294967293/2`, `1073741823.4 -> 3221225470/3`,
/// `1073741823.6 -> 3221225471/3`, `1431655764.66666 -> 2863311529/2`), and increments `p1` on
/// exit when `q1 == 1 && a == 2 && rem == 0` (`2147483646.5 -> 2147483647/1`).
fn excel_continued_fraction(x: f64, max_den_limit: u32) -> Result<(u64, u64), FormatError> {
    if !x.is_finite() || x < 0.0 {
        return Err(FormatError::NumericOverflow);
    }
    let a0_f = x.trunc();
    if a0_f >= (i32::MAX as f64) {
        return Err(FormatError::NumericOverflow);
    }
    let mut a = a0_f as i32;
    let mut p1: u32 = 1;
    let mut p0: u32 = 0;
    let mut q1: u32 = 0;
    let mut q0: u32 = 1;
    let mut cur = x;
    let is_hi16_zero = |v: f64| ((v.to_bits() >> 32) as u32 & 0x7FFF_0000) == 0;

    for _ in 0..128 {
        let p_prod = i64::from(p1 as i32) * i64::from(a);
        let q_prod = i64::from(q1 as i32) * i64::from(a);
        let p_ov = p_prod < 0 || p_prod > i64::from(i32::MAX);
        let q_ov = q_prod < 0 || q_prod > i64::from(i32::MAX);
        let q2 = q0.wrapping_add(q_prod as u32);
        if p_ov || q_ov || q2 >= max_den_limit {
            if q1 == 1 && a == 2 {
                let rem = cur - cur.trunc();
                if is_hi16_zero(rem) || !rem.is_finite() {
                    p1 = p1.wrapping_add(1);
                }
            }
            break;
        }
        let p2 = p0.wrapping_add(p_prod as u32);
        p0 = p1;
        p1 = p2;
        q0 = q1;
        q1 = q2;
        let rem = cur - cur.trunc();
        if is_hi16_zero(rem) || !rem.is_finite() {
            break;
        }
        let next_cur = 1.0 / rem;
        if !next_cur.is_finite() {
            break;
        }
        cur = next_cur;
        let tr = cur.trunc();
        if !tr.is_finite() || tr >= 2_147_483_648.0 {
            break;
        }
        a = tr as i32;
        if a < 0 {
            break;
        }
    }

    if q1 == 0 {
        Ok((1, 1))
    } else {
        Ok((u64::from(p1), u64::from(q1)))
    }
}

// ============================================================================
// System Long-Date (`[$-F800]`) & System Time (`[$-F400]`) Host Locale Bridge
// ============================================================================

fn windows_picture_to_excel_pattern(pic: &str) -> String {
    let mut out = String::with_capacity(pic.len() + 8);
    let chars: Vec<char> = pic.chars().collect();
    let mut i = 0usize;
    while i < chars.len() {
        let ch = chars[i];
        if ch == '\'' {
            i += 1;
            out.push('"');
            while i < chars.len() {
                if chars[i] == '\'' {
                    if i + 1 < chars.len() && chars[i + 1] == '\'' {
                        out.push('\'');
                        i += 2;
                    } else {
                        i += 1;
                        break;
                    }
                } else {
                    if chars[i] == '"' {
                        out.push('\\');
                    }
                    out.push(chars[i]);
                    i += 1;
                }
            }
            out.push('"');
            continue;
        }
        if ch == 't' || ch == 'T' {
            let mut j = i + 1;
            while j < chars.len() && (chars[j] == 't' || chars[j] == 'T') {
                j += 1;
            }
            if j - i >= 2 {
                out.push_str("AM/PM");
            } else {
                out.push_str("A/P");
            }
            i = j;
            continue;
        }
        out.push(ch);
        i += 1;
    }
    out
}

fn resolve_system_datetime_section(kind: SystemDateTimeKind) -> Option<FormatSection> {
    const LOCALE_SLONGDATE: u32 = 0x0020;
    const LOCALE_STIMEFORMAT: u32 = 0x1003;
    let lctype = match kind {
        SystemDateTimeKind::LongDate => LOCALE_SLONGDATE,
        SystemDateTimeKind::Time => LOCALE_STIMEFORMAT,
    };
    let pic = crate::win_locale::query_windows_locale_picture(lctype)?;
    let excel_pat = windows_picture_to_excel_pattern(&pic);
    let parsed = super::parser::parse_format(&excel_pat).ok()?;
    parsed.sections.into_iter().next()
}

// ============================================================================
// Date & Time Formatting (including m/mm disambiguation & elapsed [h]/[m]/[s])
// ============================================================================

fn format_datetime_section(
    serial: f64,
    prepend_minus: bool,
    use_abs: bool,
    auto_negative: bool,
    sec: &FormatSection,
    col_width_chars: usize,
    date_1904: bool,
) -> Result<FormattedDisplay, FormatError> {
    let tokens = &sec.tokens;
    // P27-TXT-06: Reject multiple elapsed brackets (`[h]:[m]`, `[h]:[s]`, `[m]:[s]`, `[h]:[h]`).
    let elapsed_count = tokens
        .iter()
        .filter(|t| {
            matches!(
                t,
                FormatToken::ElapsedHours { .. }
                    | FormatToken::ElapsedMinutes { .. }
                    | FormatToken::ElapsedSeconds { .. }
            )
        })
        .count();
    if elapsed_count > 1 {
        return Err(FormatError::InvalidValue);
    }

    // Disambiguate `m`/`mm` (month vs minute) before checking calendar bounds & elapsed conflicts
    let is_minute_token = resolve_m_tokens(tokens);

    // P27-TXT-06, P67-T06 & P68-T05: Enforce elapsed-bracket ordering vs clock tokens:
    // - Any clock unit of higher or equal rank BEFORE `[h]`/`[m]`/`[s]` (`hh"x"[h]`, `h:[mm]`,
    //   `mm:ss:[m]`, `h:[ss]`, `ss"x"[s]`) rejects.
    // - A higher clock unit AFTER `[m]`/`[s]` (`[s]"x"mm`, `[s]"x"hh`, `[m]"x"hh`) transfers the
    //   elapsed bracket to that higher unit (`inherit_elapsed_h_after` / `promoted_elapsed_m_idx`),
    //   downgrading the original bracket to a normal clock token (which initializes
    //   `dt_clobbered_serial`).
    // - Every `h`/`hh` token AFTER `[h]` (or promoted to elapsed hours from `[m]`/`[s]`) inherits
    //   elapsed-hours rendering (`[h]"x"hh`, `[m]"x"hh"y"hh`, `[s]"x"hh"y"hh`).
    let elapsed_idx = tokens.iter().position(|t| {
        matches!(
            t,
            FormatToken::ElapsedHours { .. }
                | FormatToken::ElapsedMinutes { .. }
                | FormatToken::ElapsedSeconds { .. }
        )
    });
    let mut downgraded_elapsed_idx: Option<usize> = None;
    let mut inherit_elapsed_h_after: Option<usize> = None;
    let mut promoted_elapsed_m_idx: Option<usize> = None;
    let mut inherit_elapsed_s_after: Option<usize> = None;
    if let Some(e_idx) = elapsed_idx {
        match tokens[e_idx] {
            FormatToken::ElapsedHours { .. } => {
                if tokens[..e_idx]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DateHour { .. }))
                {
                    return Err(FormatError::InvalidValue);
                }
                inherit_elapsed_h_after = Some(e_idx);
            }
            FormatToken::ElapsedMinutes { .. } => {
                let bad_before = tokens[..e_idx].iter().enumerate().any(|(i, t)| {
                    matches!(t, FormatToken::DateHour { .. })
                        || matches!(t, FormatToken::DateMonthOrMin { count } if *count <= 2 && is_minute_token[i])
                });
                if bad_before {
                    return Err(FormatError::InvalidValue);
                }
                if tokens[e_idx + 1..]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DateHour { .. }))
                {
                    downgraded_elapsed_idx = Some(e_idx);
                    inherit_elapsed_h_after = Some(e_idx);
                }
            }
            FormatToken::ElapsedSeconds { .. } => {
                let bad_before = tokens[..e_idx].iter().enumerate().any(|(i, t)| {
                    matches!(t, FormatToken::DateHour { .. } | FormatToken::DateSecond { .. })
                        || matches!(t, FormatToken::DateMonthOrMin { count } if *count <= 2 && is_minute_token[i])
                });
                if bad_before {
                    return Err(FormatError::InvalidValue);
                }
                if tokens[e_idx + 1..]
                    .iter()
                    .any(|t| matches!(t, FormatToken::DateHour { .. }))
                {
                    downgraded_elapsed_idx = Some(e_idx);
                    inherit_elapsed_h_after = Some(e_idx);
                } else if let Some(rel_m) = tokens[e_idx + 1..]
                    .iter()
                    .enumerate()
                    .position(|(ri, t)| {
                        matches!(t, FormatToken::DateMonthOrMin { count } if *count <= 2 && is_minute_token[e_idx + 1 + ri])
                    })
                {
                    downgraded_elapsed_idx = Some(e_idx);
                    promoted_elapsed_m_idx = Some(e_idx + 1 + rel_m);
                } else {
                    inherit_elapsed_s_after = Some(e_idx);
                }
            }
            _ => {}
        }
    }

    // P69-T05: Clock tokens (`h`/`hh` after `[h]`, `s`/`ss` after `[s]`) that inherit the elapsed
    // accumulator do not break pure-elapsed-only mode (`TEXT(-1.69,"[h]\"a\"h") -> "-40a40"`,
    // `TEXT(-3000000,"[h]\"a\"h\"b\"hh") -> "-72000000a72000000b72000000"`), whereas downgraded
    // `[m]`/`[s]` brackets (`[m]"a"h`, `[s]"a"h`, `[s]"a"m`) behave as clock minutes/seconds.
    let has_clock_hour = tokens.iter().enumerate().any(|(i, t)| {
        matches!(t, FormatToken::DateHour { .. }) && !inherit_elapsed_h_after.is_some_and(|e| i > e)
    });
    let has_clock_min = tokens.iter().enumerate().any(|(i, t)| {
        matches!(t, FormatToken::DateMonthOrMin { count } if *count <= 2 && is_minute_token[i])
    }) || downgraded_elapsed_idx
        .is_some_and(|d| matches!(tokens[d], FormatToken::ElapsedMinutes { .. }));

    let has_clock_sec = tokens.iter().enumerate().any(|(i, t)| {
        matches!(t, FormatToken::DateSecond { .. })
            && !inherit_elapsed_s_after.is_some_and(|e| i > e)
    }) || downgraded_elapsed_idx
        .is_some_and(|d| matches!(tokens[d], FormatToken::ElapsedSeconds { .. }));
    let needs_calendar = tokens.iter().enumerate().any(|(idx, t)| match t {
        FormatToken::DateYear { .. }
        | FormatToken::DateBuddhistYear { .. }
        | FormatToken::DateEraYear { .. }
        | FormatToken::DateEra { .. }
        | FormatToken::DateDay { .. } => true,
        FormatToken::DateMonthOrMin { count } => *count >= 3 || !is_minute_token[idx],
        _ => false,
    });
    let has_12h = tokens.iter().any(|t| matches!(t, FormatToken::AmPm { .. }));
    // P28-T25: Excel rejects elapsed brackets combined with `AM/PM` or `A/P`.
    if elapsed_count > 0 && has_12h {
        return Err(FormatError::InvalidValue);
    }

    // P64-T08: Scan all `.0`/`.00`/`.000` subsecond specs anywhere in the DateTime section
    // (including after interleaved literals/spaces or `hh:mm`/`yyyy`) and take the maximum width.
    let mut raw_subsec_digits = 0usize;
    for (idx, tok) in tokens.iter().enumerate() {
        if matches!(tok, FormatToken::DecimalPoint) {
            let mut k = idx + 1;
            let mut run = 0usize;
            while k < tokens.len() && is_digit_placeholder(&tokens[k]) {
                // P28-T25: Only `0` placeholders are valid in DateTime fractional seconds
                // (`.#` and `.?` return `#VALUE!`).
                if !matches!(tokens[k], FormatToken::DigitZero) {
                    return Err(FormatError::InvalidValue);
                }
                run += 1;
                k += 1;
            }
            if run > 3 {
                return Err(FormatError::InvalidValue);
            }
            if run > raw_subsec_digits {
                raw_subsec_digits = run;
            }
        }
    }
    // Exact EXCEL.EXE: subsecond precision supports at most 3 fractional digits (`.0`/`.00`/`.000`);
    // 4+ fractional digits (e.g. `hh:mm:ss.0000`) return `#VALUE!`.
    if raw_subsec_digits > 3 {
        return Err(FormatError::InvalidValue);
    }
    let clamped_subsec = raw_subsec_digits;
    let is_pure_elapsed_only = elapsed_count == 1
        && !needs_calendar
        && !has_clock_hour
        && !has_clock_min
        && !has_clock_sec
        && !has_12h
        && clamped_subsec == 0;
    // P68-T05 & P73-T02: Pure elapsed-only formats (`[h]`, `[m]`, `[s]` without clock/calendar/AM-PM/subsec)
    // accept negative serials in 1900 date mode (`TEXT(-1.68,"[h]") -> "-40"`,
    // `TEXT(-1.68,"[m]") -> "-2419"`, `TEXT(-1.68,"[s]") -> "-145152"`). When combined with `General`
    // (`[h]General`, `[m]General`, `[s]General`), real non-zero negative subnormals render unsigned `"00"`.
    let (serial, prepend_minus) = if serial.is_finite()
        && serial.abs() < f64::MIN_POSITIVE
        && is_pure_elapsed_only
        && section_has_general(sec)
    {
        (0.0, false)
    } else if serial.is_finite() && serial < 0.0 && is_pure_elapsed_only && use_abs {
        (serial.abs(), prepend_minus || auto_negative)
    } else {
        (serial, prepend_minus)
    };
    if !serial.is_finite() || serial < 0.0 || serial > (u64::MAX / 86_400) as f64 {
        return Err(FormatError::OutOfRangeDate);
    }

    // P27-TXT-07: Exact `EXCEL.EXE` `SerialToDateTime` (`0x006e1dc2`, `ev_25c4e1134614a`, `.rdata`
    // `0x02dc1ba4` `ev_8141205e65b4b` -> `0x02dc1bb8`/`0x02dc1bc0`/`0x02dc1bd0`/`0x02dc1bc8`,
    // scale table `0x02e6076c` `ev_300b8b8e05302`):
    // add exact half-ULP constant to `serial` BEFORE extracting day/hour/min/sec/subsec with
    // `trunc()`, and track the clobbered serial accumulator left in `[ebp - 0x894]` (`0x007aa102`,
    // `ev_f9403637529eb`) for any subsequent `ElapsedTime` (`0x00db4112`, `ev_ebc4021ecb1b3`) token.
    const EXCEL_DT_HALF_ULP: [f64; 4] = [
        f64::from_bits(0x3ed8_45c8_a0ce_5129), // 0x02dc1bb8: 0.5 / 86400
        f64::from_bits(0x3ea3_6b06_e70b_7421), // 0x02dc1bc0: 0.05 / 86400
        f64::from_bits(0x3e6f_11a4_a4df_2035), // 0x02dc1bd0: 0.005 / 86400
        f64::from_bits(0x3e38_daea_1d7f_4df6), // 0x02dc1bc8: 0.0005 / 86400
    ];
    const EXCEL_SUBSEC_SCALE: [f64; 4] = [1.0, 10.0, 100.0, 1000.0];
    let half_ulp = EXCEL_DT_HALF_ULP[clamped_subsec];
    let s_rounded = serial + half_ulp;
    let day_f = s_rounded.floor();
    let day_int = day_f as u64;
    let frac_day = s_rounded - day_f;
    let h_f = frac_day * 24.0;
    let hour = (h_f.trunc() as u32).min(23);
    let m_f = (h_f - f64::from(hour)) * 60.0;
    let minute = (m_f.trunc() as u32).min(59);
    let s_f = (m_f - f64::from(minute)) * 60.0;
    let second = (s_f.trunc() as u32).min(59);
    let (subsec_val, dt_clobbered_serial) = if clamped_subsec == 0 {
        (0u64, s_f)
    } else {
        let sub_f = (s_f - f64::from(second)) * EXCEL_SUBSEC_SCALE[clamped_subsec];
        let (sv, norm_f) = if let Some((digits, dec_exp)) =
            crate::formula::excel_formula_xll_calc::excel_f64_to_dec15(sub_f)
        {
            let int_val = if dec_exp <= 0 {
                0u64
            } else {
                let take = (dec_exp as usize).min(15);
                let mut acc = 0u64;
                for &d in &digits[..take] {
                    acc = acc.saturating_mul(10).saturating_add(u64::from(d));
                }
                acc
            };
            let mut s_buf = String::with_capacity(24);
            for &d in &digits {
                s_buf.push((b'0' + d) as char);
            }
            let nf = format!("0.{s_buf}e{dec_exp}")
                .parse::<f64>()
                .unwrap_or(sub_f);
            (int_val.min(10u64.pow(clamped_subsec as u32) - 1), nf)
        } else {
            (0u64, 0.0)
        };
        (sv, norm_f)
    };

    let max_serial = max_serial_for_epoch(date_1904) as u64;
    // P28-T25: `EXCEL.EXE` enforces max serial `< 2958466` (1900) / `< 2957004` (1904) on all
    // DateTime formats except pure elapsed-only (`[h]`, `[m]`, `[s]` without clock/calendar/subsec).
    if !is_pure_elapsed_only && day_int > max_serial {
        return Err(FormatError::OutOfRangeDate);
    }
    let cal_hi = sec.locale_id.map(|id| (id >> 16) & 0xFF).unwrap_or(0);
    let lang_id = sec.locale_id.map(|id| id & 0xFFFF).unwrap_or(0);
    let is_jp_lcid = (lang_id & 0x03FF) == 0x0011;
    let has_era_g = tokens
        .iter()
        .any(|t| matches!(t, FormatToken::DateEra { .. }));
    let has_era_e = tokens
        .iter()
        .any(|t| matches!(t, FormatToken::DateEraYear { .. }));
    let is_umalqura = cal_hi == 0x17;
    let is_hijri_cal6 = cal_hi == 0x06;
    let is_hijri_b2 = sec.calendar_prefix == Some(CalendarPrefix::HijriB2) && cal_hi == 0;
    let is_hijri = is_hijri_b2 || is_hijri_cal6 || is_umalqura;
    let is_thai_buddhist = cal_hi == 0x07;
    // P56-T06 & P61-T04: Under Japanese `[$-411]` or neutral `[$-011]` (`cal_hi == 0`, primary
    // `0x0011`), presence of `g` or `e` activates Japanese Emperor Era (matching `[$-30411]` /
    // `[$-30409]`). Under `cal_hi == 0x03`, `y`/`yy`/`yyyy` render 2-digit era year from token 0;
    // under `cal_hi == 0` with Japanese LCID, `y`/`yy`/`yyyy` stay Gregorian until a `DateEra`
    // (`g`/`gg`/`ggg`) token is encountered in sequence (`[$-411]yy|g|yy` -> `26|R|08`).
    let is_japan_era = cal_hi == 0x03 || (cal_hi == 0 && is_jp_lcid && (has_era_g || has_era_e));
    // P56-T06 & P61-T04: Under Taiwan `[$-40404]` (`cal_hi == 0x04`), ALL `y`/`yy`/`yyy`/`yyyy`
    // render 4-digit Gregorian year from token 0; under bare `[$-404]` (`cal_hi == 0`), `y` stays
    // standard until a `DateEra` (`g`/`gg`/`ggg`) token is encountered (`[$-404]yy|g|yy` -> `26||2026`).
    let is_korea_tangun = cal_hi == 0x05;
    let is_hebrew = cal_hi == 0x08;
    let is_persian = cal_hi == 0x16;
    let is_b2_with_cal = sec.calendar_prefix == Some(CalendarPrefix::HijriB2) && cal_hi != 0;
    // P66-T07B: `B2[$-D...]` and `B2[$-15...]` reject with `#VALUE!` (`OutOfRangeDate`), and
    // `B2[$-14...]` switches calendar `0x14` from Gregorian into Korean East-Asian Lunar.
    if is_b2_with_cal && matches!(cal_hi, 0x0D | 0x15) {
        return Err(FormatError::OutOfRangeDate);
    }
    let is_east_asian_lunar =
        matches!(cal_hi, 0x0E | 0x0F | 0x11 | 0x12 | 0x13) || (is_b2_with_cal && cal_hi == 0x14);
    let is_saka = cal_hi == 0x10;
    let is_korea_lunisolar_14 = cal_hi == 0x14;
    let has_eff_dbnum = resolve_effective_dbnum(sec.dbnum, sec.locale_id).is_some();
    // P65-T03, P66-T07B & P67-T05A: `INTLDATE.DLL` rejects Excel's fictional Lotus leap day
    // serial `60` (`1900-02-29`) for non-Gregorian / localized Arabic-French calendars (`0x06`,
    // `0x08..=0x0C`, `0x0E..=0x13`, `0x16`, `0x17`) AND for every `B2[$-cal]` with `cal_hi >= 0x02`
    // (`0x02`, `0x03`, `0x04`, `0x05`, `0x07`, `0x14`, etc.), returning `#VALUE!` in `TEXT()`.
    if needs_calendar
        && !date_1904
        && day_int == 60
        && (matches!(cal_hi, 0x06 | 0x08..=0x0C | 0x0E..=0x13 | 0x16 | 0x17)
            || (is_b2_with_cal && cal_hi >= 0x02))
    {
        return Err(FormatError::OutOfRangeDate);
    }
    // P55-T07 & P63-T01: Bare `B2` and `B2[$-LLLL]` with unmapped/neutral/pseudo LCIDs
    // (`0x0001`, `0x0002`, `0x043C`, `0x047F`, `0x0901`, `0x1000`, etc.) enter the stale
    // `[ebp - 0x848]` table state machine and proleptic `0..=59` weekday mode.
    let hijri_explicit_lcid = sec
        .locale_id
        .filter(|id| !(is_hijri_b2 && is_b2_bare_hijri_lcid(id & 0xFFFF)));
    let (year, month, day, sun0, hebrew_leap, jp_era) = if needs_calendar {
        let day_i64 = day_int as i64;
        // P63-T03: Bare `B2` & `B2[$-0001]` (`hijri_explicit_lcid.is_none()`) compute the weekday
        // from the proleptic Hijri/Gregorian date after clamping `1900-01-00` -> `1900-01-01`
        // (Monday `sun0 = 1`), without the Lotus 1-2-3 fake-leap-day `-1` shift on `0..=59`.
        let w = if is_hijri && hijri_explicit_lcid.is_none() && !date_1904 && day_i64 <= 59 {
            weekday_sun0(day_i64.max(1) + 1, false).map_err(|_| FormatError::InvalidValue)? as usize
        } else {
            weekday_sun0(day_i64, date_1904).map_err(|_| FormatError::InvalidValue)? as usize
        };
        if is_umalqura {
            let (y, m, d) = serial_to_umalqura(day_i64, date_1904)?;
            (y, m, d, w, false, None)
        } else if is_hijri {
            let (y, m, d) = serial_to_hijri_kuwaiti(day_i64, date_1904)?;
            (y, m, d, w, false, None)
        } else if is_hebrew {
            let (y, m, d, leap) = serial_to_hebrew(day_i64, date_1904)?;
            (y, m, d, w, leap, None)
        } else if is_persian {
            let (y, m, d) = serial_to_persian(day_i64, date_1904)?;
            (y, m, d, w, false, None)
        } else if is_saka {
            let (y, m, d) = serial_to_saka(day_i64, date_1904)?;
            (y, m, d, w, false, None)
        } else if is_east_asian_lunar {
            let (y, m, d) = serial_to_east_asian_lunar(cal_hi, day_i64, date_1904)?;
            (y, m, d, w, false, None)
        } else {
            let (y, m, d) =
                serial_to_date(day_i64, date_1904).map_err(|_| FormatError::InvalidValue)?;
            let era = if is_japan_era {
                Some(japanese_era_from_gregorian(y, m, d))
            } else {
                None
            };
            (y, m, d, w, false, era)
        }
    } else {
        (1900, 1, 0, 6, false, None)
    };

    // P67-T05C: `B2[$-4...]` (Taiwan ROC) rejects pre-1912 dates (`year < 1912`) with `#VALUE!`.
    if needs_calendar && is_b2_with_cal && cal_hi == 0x04 && year < 1912 {
        return Err(FormatError::OutOfRangeDate);
    }
    // P67-T05B & P67-T05C: Helper reproducing `INTLDATE.DLL`'s 2-char truncation (`"0" + first digit`)
    // for 1..3-digit `B2[$-3]` `bbbb` and `B2[$-4]` `yy/yyyy/bbbb/e/ee` years (`1..999`), keeping
    // 4-digit years (`>= 1000`, e.g. `1000`, `7981`, `8088`) verbatim.
    let format_b2_short_year = |y: i32| -> String {
        if (0..1000).contains(&y) {
            let s = y.to_string();
            let first = s.chars().next().unwrap_or('0');
            format!("0{first}")
        } else {
            y.to_string()
        }
    };
    // P67-T05B & P68-T04: `B2[$-3...]` applies `japanese_era_from_gregorian` a SECOND time to the
    // first-pass Japanese era year `ey`: years `< 1868` underflow `(ey - 1867) as u32` (`M/明治`),
    // while `ey >= 1868` (e.g. `9999-12-31` -> `ey = 7981`) re-enters
    // `japanese_era_from_gregorian` (`R/令和`, `7981 - 2018 = 5963`).
    let b2_jp_second_era: Option<(&'static str, &'static str, &'static str, u32, i32)> =
        if is_b2_with_cal && cal_hi == 0x03 {
            jp_era.map(|(_, _, _, ey)| {
                if ey < 1868 {
                    ("明治", "明", "M", (ey - 1867) as u32, ey)
                } else {
                    let (f2, s2, l2, y2) = japanese_era_from_gregorian(ey, month, day);
                    (f2, s2, l2, y2.max(0) as u32, ey)
                }
            })
        } else {
            None
        };

    #[derive(Clone, Copy, PartialEq, Eq)]
    enum B2StaleTable {
        None,
        MonthTable,
        WeekdayTable,
    }

    let mut parts = Vec::new();
    if prepend_minus {
        parts.push(RenderedPart::Text("-".to_string()));
    }
    let mut skip_subsec_until = 0usize;
    let mut dt_initialized = false;
    // P37-T07: Exact `EXCEL.EXE 0x007a9b60..0x007aa150..0x007aa803` (`ev_474080b496c88a8a1d53dea6eb4d22a511958d7a7181f8d4c0b54e1208ff20e9`,
    // `ev_c3c0288f5cfbdf6fd497a6091835c8aec5ff968dc06ba9681ecc6a6bd9fc46a0`, `ev_23923904a30091f05b91c0f6030253bbac17c7a52005754828e10cf6f78dccd2`,
    // `ev_e8ce9f2bd6948b94aa84d093b025833739753ecaedb4dd7a9687307d03d0d428`, `ev_9a65e81efff3073f6eb61c7a55ae4954a7764acae61a8706547d9e18f2c9dbdd`)
    // `B2` Hijri stale `[ebp - 0x848]` name-table pointer state machine.
    let mut b2_stale_tbl = B2StaleTable::None;
    let thai_era_can_reset_y = is_thai_buddhist && (is_jp_lcid || lang_id == 0x0404);
    let mut thai_era_reset_y = false;
    // P69-T04: Active positional `DBNum1`/`DBNum2` script for `B2[DBNum1/2][$-3]` and
    // `B2[DBNum1/2][$-4]` year tokens, plus the `mmm` stale-table latch for `B2[$-3/4/5/7]`.
    let b2_dbnum_pos =
        resolve_effective_dbnum(sec.dbnum, sec.locale_id).filter(|(db, _)| matches!(db, 1 | 2));
    let mut b2_mmm_clobbered = false;
    // P69-T04 & P70-T04: Helper formatting 2-digit positional DBNum including `0 -> "〇〇"/"○○"/"００"`
    // for `B2[DBNum1/2][$-3]` and `B2[DBNum1/2][$-4]` (`ey == 100` / `roc == 100`).
    let fmt_b2_dbnum_two = |val: u64| -> Option<String> {
        let (db, loc) = b2_dbnum_pos?;
        if val == 0 {
            let tbl = dbnum_digit_table(db, loc)?;
            Some(format!("{}{}", tbl[0], tbl[0]))
        } else if let Some(s) = format_dbnum_datetime_two_digit(val, sec.dbnum, sec.locale_id) {
            Some(s)
        } else {
            let tbl = dbnum_digit_table(db, loc)?;
            Some(format!("{}{}", tbl[0], tbl[(val % 10) as usize]))
        }
    };
    // P61-T04: Sequential `g` latch state for Japanese `[$-411]`/`[$-011]` (`cal_hi == 0`) and
    // Taiwan `[$-404]` (`cal_hi == 0`). Explicit `cal_hi == 0x03`/`0x04` start active from token 0.
    let mut jp_era_y_active = cal_hi == 0x03;
    let mut tw_full_y_active = cal_hi == 0x04;
    let mut prev_was_comma = false;
    let mut prev_was_bare_colon = false;

    for (idx, tok) in tokens.iter().enumerate() {
        if idx < skip_subsec_until {
            prev_was_comma = false;
            prev_was_bare_colon = false;
            continue;
        }
        if !matches!(tok, FormatToken::GroupingOrScaleComma) {
            prev_was_comma = false;
        }
        if !matches!(tok, FormatToken::Literal(_)) {
            prev_was_bare_colon = false;
        }
        match tok {
            FormatToken::DateYear { digits } => {
                dt_initialized = true;
                if let Some((_, _, _, y2, ey)) = b2_jp_second_era {
                    // P68-T04 & P69-T04: `B2[$-3...]` zero-pads `y2` to at least 2 digits (`0 -> "00"`,
                    // `1 -> "01"`, `9 -> "09"`, `10 -> "10"`, `4294965462 -> "4294965462"`), and under
                    // positional `[DBNum1]`/`[DBNum2]` applies Excel's CJK positional formatter
                    // (`ey == 1866 -> "兆"`, `ey < 1866 -> "十"` / DBNum2 `"佰拾"`/`"拾拾"`,
                    // `y2 < 100 -> 2-digit positional`, `y2 >= 100 -> digit-by-digit`).
                    if let Some((db, _)) = b2_dbnum_pos {
                        if ey == 1866 {
                            parts.push(RenderedPart::Literal("兆".to_string()));
                        } else if ey < 1866 {
                            let s = if db == 1 {
                                "十"
                            } else if ((ey - 1867) % 100) / 10 == -5 {
                                "佰拾"
                            } else {
                                "拾拾"
                            };
                            parts.push(RenderedPart::Literal(s.to_string()));
                        } else if y2 < 100 {
                            if let Some(pos_str) = fmt_b2_dbnum_two(u64::from(y2)) {
                                parts.push(RenderedPart::Literal(pos_str));
                            } else {
                                parts.push(RenderedPart::Text(format!("{y2:02}")));
                            }
                        } else {
                            parts.push(RenderedPart::Text(y2.to_string()));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format!("{y2:02}")));
                    }
                } else if is_b2_with_cal && cal_hi == 0x04 {
                    let roc = year - 1911;
                    if b2_dbnum_pos.is_some() && roc < 1000 {
                        if let Some(pos_str) = fmt_b2_dbnum_two(roc.rem_euclid(100) as u64) {
                            parts.push(RenderedPart::Literal(pos_str));
                        } else {
                            parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                    }
                } else if jp_era_y_active {
                    if let Some((_, _, _, ey)) = jp_era {
                        // P55-T09, P56-T06, P61-T04 & P62-T04: Japanese Emperor Era with
                        // `cal_hi == 0x03` or after `g` under `[$-411]`/`[$-011]` renders all
                        // `y`/`yy`/`yyy`/`yyyy` tokens as zero-padded full era year (`08`, `102`).
                        parts.push(RenderedPart::Text(format!("{ey:02}")));
                    }
                } else if thai_era_reset_y {
                    // P60-T04: Under Thai Buddhist `cal_hi == 0x07` with Japanese (`0x0011`) or
                    // Taiwan (`0x0404`), encountering any `g`/`gg`/`ggg` (`DateEra`) resets
                    // subsequent `y`/`yy`/`yyyy` tokens to 4-digit Gregorian `year` while leaving
                    // `bbbb` Thai Buddhist.
                    parts.push(RenderedPart::Text(format!("{year:04}")));
                } else {
                    let disp_year = if is_thai_buddhist {
                        year + if is_b2_with_cal { 1086 } else { 543 }
                    } else if is_korea_tangun {
                        year + if is_b2_with_cal { 4666 } else { 2333 }
                    } else {
                        year
                    };
                    if *digits <= 2 && !tw_full_y_active {
                        let y2 = disp_year.rem_euclid(100) as u64;
                        if let Some(pos_str) =
                            format_dbnum_datetime_two_digit(y2, sec.dbnum, sec.locale_id)
                        {
                            parts.push(RenderedPart::Literal(pos_str));
                        } else {
                            parts.push(RenderedPart::Text(format!("{y2:02}")));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format!("{disp_year:04}")));
                    }
                }
            }
            FormatToken::DateEraYear { digits } => {
                dt_initialized = true;
                if let Some((_, _, _, y2, ey)) = b2_jp_second_era {
                    // P68-T04 & P69-T04: `B2[$-3...]` `e` renders unpadded `y2`, while `ee`
                    // zero-pads `0..=9` to `"00".."09"`; positional `[DBNum1]`/`[DBNum2]` mirrors
                    // Excel's CJK positional formatter.
                    if let Some((db, loc)) = b2_dbnum_pos {
                        if ey == 1866 {
                            parts.push(RenderedPart::Literal("兆".to_string()));
                        } else if ey < 1866 {
                            let s = if db == 1 {
                                "十"
                            } else if ((ey - 1867) % 100) / 10 == -5 {
                                "佰拾"
                            } else {
                                "拾拾"
                            };
                            parts.push(RenderedPart::Literal(s.to_string()));
                        } else if y2 < 100 {
                            if *digits <= 1 {
                                parts.push(RenderedPart::Literal(format_dbnum_u64_positional(
                                    u64::from(y2),
                                    db,
                                    loc,
                                    Some(db == 1),
                                )));
                            } else if let Some(pos_str) = fmt_b2_dbnum_two(u64::from(y2)) {
                                parts.push(RenderedPart::Literal(pos_str));
                            } else {
                                parts.push(RenderedPart::Text(format!("{y2:02}")));
                            }
                        } else {
                            parts.push(RenderedPart::Text(y2.to_string()));
                        }
                    } else if *digits <= 1 {
                        parts.push(RenderedPart::Text(y2.to_string()));
                    } else {
                        parts.push(RenderedPart::Text(format!("{y2:02}")));
                    }
                } else if is_b2_with_cal && cal_hi == 0x04 {
                    let roc = year - 1911;
                    if b2_dbnum_pos.is_some() && roc < 1000 {
                        if let Some(pos_str) = fmt_b2_dbnum_two(roc.rem_euclid(100) as u64) {
                            parts.push(RenderedPart::Literal(pos_str));
                        } else {
                            parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                    }
                } else if is_b2_with_cal && is_korea_tangun {
                    // P66-T07B: `B2[$-5...]` renders single-offset Tangun year (`year + 2333`) for `e`.
                    parts.push(RenderedPart::Text(format!("{:04}", year + 2333)));
                } else if is_b2_with_cal && is_thai_buddhist {
                    // P66-T07B: `B2[$-7...]` renders single-offset Buddhist year (`year + 543`) for `e`.
                    parts.push(RenderedPart::Text(format!("{:04}", year + 543)));
                } else if let Some((_, _, _, ey)) = jp_era {
                    if let Some(pos_str) = format_dbnum_datetime_two_digit(
                        u64::from(ey.unsigned_abs()),
                        sec.dbnum,
                        sec.locale_id,
                    ) {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else if *digits <= 1 {
                        parts.push(RenderedPart::Text(ey.to_string()));
                    } else {
                        parts.push(RenderedPart::Text(format!("{ey:02}")));
                    }
                } else {
                    parts.push(RenderedPart::Text(format!("{year:04}")));
                }
            }
            FormatToken::DateBuddhistYear { digits } => {
                dt_initialized = true;
                if let Some((_, _, _, y2, ey)) = b2_jp_second_era {
                    // P66-T07B, P67-T05B, P68-T04 & P69-T04: `B2[$-3...]` `b`/`bb` slices chars
                    // `[2..4]` of the 4-digit `ey` string (`ey % 100`) whenever `ey >= 1000`
                    // (including `1000..=1867`), and falls back to chars `[2..4]` of `y2` (`"94"`)
                    // when `ey < 1000`; `bbb`/`bbbb` formats `format_b2_short_year(ey)` (or 2-digit
                    // positional DBNum when `b2_dbnum_pos` is active and `ey < 1000`).
                    if *digits <= 2 {
                        let bb = if ey < 1000 {
                            let y2_str = y2.to_string();
                            y2_str.get(2..4).unwrap_or("94").to_string()
                        } else {
                            format!("{:02}", ey.rem_euclid(100))
                        };
                        parts.push(RenderedPart::Text(bb));
                    } else if b2_dbnum_pos.is_some() && ey < 1000 {
                        if let Some(pos_str) = fmt_b2_dbnum_two(ey.rem_euclid(100) as u64) {
                            parts.push(RenderedPart::Literal(pos_str));
                        } else {
                            parts.push(RenderedPart::Text(format_b2_short_year(ey)));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format_b2_short_year(ey)));
                    }
                } else if is_b2_with_cal && cal_hi == 0x04 {
                    // P68-T04 & P69-T04: `B2[$-4...]` `b`/`bb` emits last two digits (`roc % 100`)
                    // when `roc >= 1000`, while `bbb`/`bbbb` use `format_b2_short_year(roc)` (or
                    // 2-digit positional DBNum when `b2_dbnum_pos` is active and `roc < 1000`).
                    let roc = year - 1911;
                    if *digits <= 2 && roc >= 1000 {
                        parts.push(RenderedPart::Text(format!("{:02}", roc.rem_euclid(100))));
                    } else if *digits > 2 && b2_dbnum_pos.is_some() && roc < 1000 {
                        if let Some(pos_str) = fmt_b2_dbnum_two(roc.rem_euclid(100) as u64) {
                            parts.push(RenderedPart::Literal(pos_str));
                        } else {
                            parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                        }
                    } else {
                        parts.push(RenderedPart::Text(format_b2_short_year(roc)));
                    }
                } else {
                    // P55-T08 & P65-T03: Explicit non-Buddhist `[$-LCID]` (e.g. `[$-41E]bbbb-mm-dd`)
                    // overrides `bbbb` back to Gregorian year (`2024`), while bare `bbbb` and
                    // `[$-7041E]` add `+543`, `B2[$-7041E]` adds `+1086`, and `B2[$-50412]` adds
                    // `+2333`.
                    let by = if is_b2_with_cal && is_thai_buddhist {
                        year + 1086
                    } else if is_b2_with_cal && is_korea_tangun {
                        year + 2333
                    } else if sec.locale_id.is_none() || is_thai_buddhist {
                        year + 543
                    } else {
                        year
                    };
                    if *digits <= 2 {
                        // P63-T04: Excel slices chars `[2..4]` of `format!("{by:04}")` for `b`/`bb`,
                        // emitting `(by / 10) % 100` for 5-digit years `>= 10000` (`10542` -> `"54"`,
                        // `10001` -> `"00"`) while `y`/`yy` continues to emit `disp_year % 100`.
                        let two = if by >= 10_000 {
                            (by / 10) % 100
                        } else {
                            by % 100
                        };
                        parts.push(RenderedPart::Text(format!("{two:02}")));
                    } else {
                        parts.push(RenderedPart::Text(format!("{by:04}")));
                    }
                }
            }
            FormatToken::DateEra { count } => {
                dt_initialized = true;
                if thai_era_can_reset_y {
                    thai_era_reset_y = true;
                }
                if cal_hi == 0 && is_jp_lcid {
                    jp_era_y_active = true;
                }
                if cal_hi == 0 && lang_id == 0x0404 {
                    tw_full_y_active = true;
                }
                if let Some((full2, short2, latin2, _, _)) = b2_jp_second_era {
                    let s = if *count >= 3 {
                        full2
                    } else if *count == 2 {
                        short2
                    } else {
                        latin2
                    };
                    parts.push(RenderedPart::Text(s.to_string()));
                } else if let Some((full, short, latin, _)) = jp_era {
                    let s = if *count >= 3 {
                        full
                    } else if *count == 2 {
                        short
                    } else {
                        latin
                    };
                    parts.push(RenderedPart::Text(s.to_string()));
                }
            }
            FormatToken::DateDay { count } => {
                let mut is_localized_name = false;
                let mut is_dbnum_positional = false;
                let s = if *count <= 2 {
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(day), sec.dbnum, sec.locale_id)
                    {
                        is_dbnum_positional = true;
                        pos_str
                    } else if *count == 1 {
                        day.to_string()
                    } else {
                        format!("{day:02}")
                    }
                } else if is_saka {
                    is_localized_name = true;
                    if is_east_asian_unmapped_lcid(lang_id) {
                        resolve_gregorian_weekday_for_lcid(None, sun0, *count == 3)
                    } else if is_saka_devanagari_lcid(lang_id) {
                        SAKA_WEEKDAYS_DEVA[sun0].to_string()
                    } else if *count == 3 {
                        SAKA_WEEKDAYS_LATIN_ABBR[sun0].to_string()
                    } else {
                        SAKA_WEEKDAYS_LATIN_FULL[sun0].to_string()
                    }
                } else if is_east_asian_lunar || is_korea_lunisolar_14 {
                    is_localized_name = true;
                    let eff_lcid = if matches!(cal_hi, 0x12 | 0x13)
                        || is_east_asian_unmapped_lcid(lang_id)
                    {
                        None
                    } else if cal_hi == 0x0E {
                        if matches!(lang_id, 0x0012 | 0x0412) {
                            Some(0x0412)
                        } else {
                            Some(0x0411)
                        }
                    } else if cal_hi == 0x0F {
                        if matches!(lang_id, 0x0004 | 0x0404 | 0x0C04 | 0x1404 | 0x7804 | 0x7C04) {
                            Some(0x0404)
                        } else if *count == 3 && matches!(lang_id, 0x4C09 | 0x5C0A) {
                            // P66-T07A: `[$-F4C09]` / `[$-F5C0A]` use English for `ddd` (`Wed`)
                            // and Simplified Chinese for `dddd` (`星期三`).
                            None
                        } else {
                            Some(0x0804)
                        }
                    } else if cal_hi == 0x11 {
                        if *count == 3 && matches!(lang_id, 0x4C09 | 0x5C0A) {
                            // P66-T07A: `[$-114C09]` / `[$-115C0A]` use English for `ddd` (`Wed`)
                            // and Simplified Chinese for `dddd` (`星期三`).
                            None
                        } else {
                            Some(0x0804)
                        }
                    } else {
                        Some(0x0412)
                    };
                    resolve_gregorian_weekday_for_lcid(eff_lcid, sun0, *count == 3)
                } else if is_hebrew {
                    is_localized_name = true;
                    // P56-T07, P57-T06, P58-T06B & P64-T02: Unmapped/neutral/pseudo LCIDs
                    // (`is_b2_bare_hijri_lcid`) plus `0x0014`/`0x09FF` fall back to English
                    // Gregorian weekdays; Hebrew/Arabic/etc. (`is_hebrew_script_lcid`) use Hebrew
                    // 1-letter `ddd` / NBSP full `dddd`; all other LCIDs use `Yom Rishon..Shabat`.
                    if is_b2_bare_hijri_lcid(lang_id) || matches!(lang_id, 0x0014 | 0x09FF) {
                        resolve_gregorian_weekday_for_lcid(None, sun0, *count == 3)
                    } else if is_hebrew_script_lcid(lang_id) {
                        if *count == 3 {
                            HEBREW_WEEKDAYS_HE_ABBR[sun0].to_string()
                        } else {
                            HEBREW_WEEKDAYS_HE_FULL[sun0].to_string()
                        }
                    } else {
                        HEBREW_WEEKDAYS_EN[sun0].to_string()
                    }
                } else if is_persian {
                    is_localized_name = true;
                    // P56-T07, P57-T06, P58-T06A/6B, P59-T04A & P64-T02: Unmapped/neutral/pseudo
                    // LCIDs (`is_unmapped_cal_lcid`, 29 LCIDs) fall back to English Gregorian
                    // weekdays; Persian primary (`0x0029`) queries Win32 `0x0429`; English
                    // (`0x09`/`0x7F`/`0x5C0A`) and French (`0x0C`) use transliterated tables;
                    // all other LCIDs use `PERSIAN_WEEKDAYS_FA`.
                    if is_unmapped_cal_lcid(lang_id) {
                        resolve_gregorian_weekday_for_lcid(None, sun0, *count == 3)
                    } else if (lang_id & 0x03FF) == 0x0029 {
                        resolve_gregorian_weekday_for_lcid(Some(0x0429), sun0, *count == 3)
                    } else if matches!(lang_id & 0x03FF, 0x09 | 0x7F) || lang_id == 0x5C0A {
                        PERSIAN_WEEKDAYS_EN[sun0].to_string()
                    } else if (lang_id & 0x03FF) == 0x0C {
                        PERSIAN_WEEKDAYS_FR[sun0].to_string()
                    } else {
                        PERSIAN_WEEKDAYS_FA[sun0].to_string()
                    }
                } else if is_hijri {
                    is_localized_name = true;
                    if let Some(lcid) = hijri_explicit_lcid {
                        // P53-T07 (`0x007a53bc -> 0x00b9c5cf -> 0x00d5e8c2 -> 0x00bf2b28`):
                        // Explicit `B2[$-LCID]` resolves locale-specific Hijri weekdays unless a
                        // preceding `mmm` token poisoned `[ebp - 0x848]` to Arabic MonthTable.
                        if b2_stale_tbl == B2StaleTable::MonthTable {
                            HIJRI_WEEKDAYS_AR[(month.saturating_sub(1) as usize).min(6)].to_string()
                        } else {
                            resolve_hijri_weekday_for_lcid(lcid, sun0, *count == 3, is_umalqura)
                        }
                    } else {
                        if !dt_initialized {
                            b2_stale_tbl = B2StaleTable::WeekdayTable;
                        }
                        if b2_stale_tbl == B2StaleTable::MonthTable {
                            HIJRI_WEEKDAYS_AR[(month.saturating_sub(1) as usize).min(6)].to_string()
                        } else {
                            HIJRI_WEEKDAYS_AR[sun0].to_string()
                        }
                    }
                } else if matches!(cal_hi, 0x0A..=0x0C) {
                    // P64-T01: `CAL_GREGORIAN_ARABIC` (`0x0A`) and `CAL_GREGORIAN_XLIT_*`
                    // (`0x0B`/`0x0C`) force Arabic weekdays for ALL LCIDs.
                    is_localized_name = true;
                    HIJRI_WEEKDAYS_AR[sun0].to_string()
                } else {
                    is_localized_name = true;
                    // P54-T07, P56-T07, P58-T06B, P59-T04B, P64-T01, P64-T02 & P69-T04:
                    // - `0x02`/`0x0D`/`0x15` force US English (`None`) for all LCIDs.
                    // - `0x09` (`CAL_GREGORIAN_ME_FRENCH`) forces French (`0x040C`) for all LCIDs.
                    // - `0x07` (Thai Buddhist) forces `0x041E`; `0x03` (Japan) uses `0x0411` for
                    //   Japanese primary else English; `0x04` (Taiwan) uses English for
                    //   `is_unmapped_cal_lcid` (29 LCIDs) else `0x0404`; `0x05` (Korea) uses
                    //   `0x0412` for Korean primary else English.
                    // - Under `B2[$-cal]` (`cal_hi` in `0x03 | 0x04 | 0x05 | 0x07`), a preceding
                    //   `mmm` latches `b2_mmm_clobbered`, indexing weekdays by
                    //   `(month - 1).min(6)` (same clamped table-index bug as Hijri `MonthTable`)
                    //   and switching `0x03`/`0x05` to English (`None`).
                    let eff_sun0 = if is_b2_with_cal
                        && b2_mmm_clobbered
                        && matches!(cal_hi, 0x03 | 0x04 | 0x05 | 0x07)
                    {
                        (month.saturating_sub(1) as usize).min(6)
                    } else {
                        sun0
                    };
                    let eff_lcid = if matches!(cal_hi, 0x02 | 0x0D | 0x15) {
                        None
                    } else if cal_hi == 0x09 {
                        Some(0x040C)
                    } else if is_thai_buddhist {
                        Some(0x041E)
                    } else if cal_hi == 0x03 {
                        if is_b2_with_cal && b2_mmm_clobbered {
                            None
                        } else if (lang_id & 0x03FF) == 0x11 {
                            Some(0x0411)
                        } else {
                            None
                        }
                    } else if cal_hi == 0x04 {
                        if is_unmapped_cal_lcid(lang_id)
                            || (*count == 3 && matches!(lang_id, 0x4C09 | 0x5C0A))
                        {
                            None
                        } else {
                            Some(0x0404)
                        }
                    } else if is_korea_tangun {
                        if is_b2_with_cal && b2_mmm_clobbered {
                            None
                        } else if (lang_id & 0x03FF) == 0x12 {
                            Some(0x0412)
                        } else {
                            None
                        }
                    } else {
                        sec.locale_id
                    };
                    resolve_gregorian_weekday_for_lcid(eff_lcid, eff_sun0, *count == 3)
                };
                dt_initialized = true;
                if is_dbnum_positional || (is_localized_name && has_eff_dbnum) {
                    parts.push(RenderedPart::Literal(s));
                } else {
                    parts.push(RenderedPart::Text(s));
                }
            }
            FormatToken::DateMonthOrMin { count } => {
                if *count >= 3 {
                    let m_idx = (month.saturating_sub(1) as usize).min(12);
                    let s = if is_saka {
                        let sm_idx = m_idx.min(11);
                        if is_east_asian_unmapped_lcid(lang_id) {
                            resolve_gregorian_month_for_lcid(None, sm_idx, *count)
                        } else {
                            let raw_name = if is_saka_devanagari_lcid(lang_id) {
                                SAKA_MONTHS_DEVA[sm_idx]
                            } else {
                                SAKA_MONTHS_LATIN[sm_idx]
                            };
                            if *count == 5 {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name.to_string()
                            }
                        }
                    } else if is_east_asian_lunar || is_korea_lunisolar_14 {
                        let lm_idx = m_idx.min(11);
                        if matches!(cal_hi, 0x12 | 0x13) || is_east_asian_unmapped_lcid(lang_id) {
                            resolve_gregorian_month_for_lcid(None, lm_idx, *count)
                        } else {
                            let raw_name = if cal_hi == 0x0E {
                                if matches!(lang_id, 0x0012 | 0x0412) {
                                    LUNAR_MONTHS_KO[lm_idx]
                                } else {
                                    LUNAR_MONTHS_JA[lm_idx]
                                }
                            } else if cal_hi == 0x0F {
                                if matches!(
                                    lang_id,
                                    0x0004 | 0x0404 | 0x0C04 | 0x1404 | 0x7804 | 0x7C04
                                ) {
                                    LUNAR_MONTHS_ZH_TW[lm_idx]
                                } else {
                                    LUNAR_MONTHS_ZH_CN[lm_idx]
                                }
                            } else if cal_hi == 0x11 {
                                LUNAR_MONTHS_ZH_CN[lm_idx]
                            } else {
                                LUNAR_MONTHS_KO[lm_idx]
                            };
                            if *count == 5 {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name.to_string()
                            }
                        }
                    } else if is_hebrew {
                        // P56-T07, P57-T06, P58-T06B/6C, P59-T03B, P64-T02 & P65-T03:
                        // - `is_b2_bare_hijri_lcid` (29 LCIDs) bypass `INTLDATE` month lookup and
                        //   use English Gregorian month names for all dates `1..=2958465`.
                        // - `0x0014`/`0x09FF` use English Gregorian weekdays above, but Hebrew
                        //   transliterated month names (`Tamuz`) here.
                        // - `0x4C09`/`0x5C0A` index directly into the 13-month leap table for
                        //   `m_idx >= 6` even in common years (`AdarII`..`Av`).
                        // - `is_hebrew_script_lcid` (27 LCIDs) emit Hebrew script months.
                        if is_b2_bare_hijri_lcid(lang_id) {
                            if m_idx >= 12 {
                                if *count == 5 {
                                    "\0".to_string()
                                } else {
                                    String::new()
                                }
                            } else {
                                resolve_gregorian_month_for_lcid(None, m_idx, *count)
                            }
                        } else {
                            if !(5345..=8262).contains(&year) {
                                return Err(FormatError::OutOfRangeDate);
                            }
                            if (lang_id & 0x03FF) == 0x000D && year > 1000 && year % 1000 == 0 {
                                return Err(FormatError::OutOfRangeDate);
                            }
                            let raw_name = if is_hebrew_script_lcid(lang_id) {
                                if hebrew_leap {
                                    HEBREW_MONTHS_LEAP[m_idx.min(12)]
                                } else {
                                    HEBREW_MONTHS_COMMON[m_idx.min(11)]
                                }
                            } else if matches!(lang_id, 0x4C09 | 0x5C0A) {
                                // P66-T07C: `0x4C09` / `0x5C0A` Hebrew `0x08` always render month
                                // 6 as `"Adar"` (not `"AdarI"`) and month 7 as `"AdarII"` across
                                // both leap and common years.
                                const HEBREW_MONTHS_4C09_EN: [&str; 13] = [
                                    "Tishrei", "Cheshvan", "Kislev", "Tevet", "Shvat", "Adar",
                                    "AdarII", "Nisan", "Iyar", "Sivan", "Tamuz", "Av", "Elul",
                                ];
                                HEBREW_MONTHS_4C09_EN[m_idx.min(12)]
                            } else if hebrew_leap {
                                HEBREW_MONTHS_LEAP_EN[m_idx.min(12)]
                            } else {
                                HEBREW_MONTHS_COMMON_EN[m_idx.min(11)]
                            };
                            raw_name.to_string()
                        }
                    } else if is_persian {
                        if is_unmapped_cal_lcid(lang_id) {
                            resolve_gregorian_month_for_lcid(None, m_idx.min(11), *count)
                        } else {
                            let raw_name =
                                if matches!(lang_id & 0x03FF, 0x09 | 0x7F) || lang_id == 0x5C0A {
                                    PERSIAN_MONTHS_EN[m_idx.min(11)]
                                } else if (lang_id & 0x03FF) == 0x0C {
                                    PERSIAN_MONTHS_FR[m_idx.min(11)]
                                } else {
                                    PERSIAN_MONTHS[m_idx.min(11)]
                                };
                            if *count == 5 {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name.to_string()
                            }
                        }
                    } else if is_hijri {
                        let hm_idx = m_idx.min(11);
                        if is_hijri_cal6 || is_umalqura {
                            let lcid = sec.locale_id.unwrap_or(0x0401);
                            let raw_name = resolve_hijri_month_for_lcid(
                                lcid,
                                hm_idx,
                                *count == 3,
                                is_umalqura,
                            );
                            if *count == 5 {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name
                            }
                        } else if *count == 3 {
                            // `0x007a9c37 -> 0x007a9b88` / `0x007a47f0`: `B2` `mmm` unconditionally
                            // selects Arabic Hijri month names and latches MonthTable.
                            b2_stale_tbl = B2StaleTable::MonthTable;
                            HIJRI_MONTHS_AR[hm_idx].to_string()
                        } else if let Some(lcid) = hijri_explicit_lcid {
                            let raw_name = if b2_stale_tbl == B2StaleTable::MonthTable {
                                HIJRI_MONTHS_AR[hm_idx].to_string()
                            } else {
                                resolve_hijri_month_for_lcid(lcid, hm_idx, false, false)
                            };
                            if *count == 5 {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name
                            }
                        } else {
                            if !dt_initialized {
                                b2_stale_tbl = B2StaleTable::MonthTable;
                            }
                            let raw_name = if b2_stale_tbl == B2StaleTable::WeekdayTable {
                                HIJRI_WEEKDAYS_AR[sun0]
                            } else {
                                HIJRI_MONTHS_AR[hm_idx]
                            };
                            if *count == 5 && b2_stale_tbl != B2StaleTable::WeekdayTable {
                                raw_name
                                    .chars()
                                    .next()
                                    .map(|c| c.to_string())
                                    .unwrap_or_default()
                            } else {
                                raw_name.to_string()
                            }
                        }
                    } else if cal_hi == 0x0A {
                        // P64-T01: `CAL_GREGORIAN_ARABIC` (`0x0A`) forces Levantine Arabic months.
                        let raw_name = GREGORIAN_MONTHS_LEVANT_AR[m_idx.min(11)];
                        if *count == 5 {
                            raw_name
                                .chars()
                                .next()
                                .map(|c| c.to_string())
                                .unwrap_or_default()
                        } else {
                            raw_name.to_string()
                        }
                    } else if matches!(cal_hi, 0x0B | 0x0C) {
                        // P64-T01: `CAL_GREGORIAN_XLIT_ENGLISH` (`0x0B`) & `XLIT_FRENCH` (`0x0C`)
                        // force standard Arabic Gregorian months for ALL LCIDs.
                        let raw_name = GREGORIAN_MONTHS_AR[m_idx.min(11)];
                        if *count == 5 {
                            raw_name
                                .chars()
                                .next()
                                .map(|c| c.to_string())
                                .unwrap_or_default()
                        } else {
                            raw_name.to_string()
                        }
                    } else {
                        if is_b2_with_cal
                            && matches!(cal_hi, 0x03 | 0x04 | 0x05 | 0x07)
                            && *count == 3
                        {
                            b2_mmm_clobbered = true;
                        }
                        let eff_lcid = if matches!(cal_hi, 0x02 | 0x0D | 0x15) {
                            None
                        } else if cal_hi == 0x09 {
                            Some(0x040C)
                        } else if is_thai_buddhist {
                            Some(0x041E)
                        } else if cal_hi == 0x03 {
                            if is_b2_with_cal && b2_mmm_clobbered && *count >= 3 {
                                None
                            } else if (lang_id & 0x03FF) == 0x11 {
                                Some(0x0411)
                            } else {
                                None
                            }
                        } else if cal_hi == 0x04 {
                            if is_unmapped_cal_lcid(lang_id) {
                                None
                            } else {
                                Some(0x0404)
                            }
                        } else if is_korea_tangun {
                            if is_b2_with_cal && b2_mmm_clobbered && *count >= 3 {
                                None
                            } else if (lang_id & 0x03FF) == 0x12 {
                                Some(0x0412)
                            } else {
                                None
                            }
                        } else {
                            sec.locale_id
                        };
                        resolve_gregorian_month_for_lcid(eff_lcid, m_idx.min(11), *count)
                    };
                    dt_initialized = true;
                    if has_eff_dbnum {
                        parts.push(RenderedPart::Literal(s));
                    } else {
                        parts.push(RenderedPart::Text(s));
                    }
                } else if promoted_elapsed_m_idx == Some(idx) {
                    // P67-T06: `[s]"x"mm` promotes `mm` to elapsed minutes using the active serial
                    // (`dt_clobbered_serial` since downgraded `[s]` already ran).
                    let cur_s = if dt_initialized {
                        dt_clobbered_serial
                    } else {
                        serial
                    };
                    let elapsed_m = (((cur_s + half_ulp) * 60.0) * 24.0).floor().max(0.0) as u64;
                    if let Some(pos_str) = format_dbnum_elapsed(elapsed_m, sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        parts.push(RenderedPart::Text(format!(
                            "{elapsed_m:0width$}",
                            width = *count
                        )));
                    }
                } else {
                    dt_initialized = true;
                    let val = if is_minute_token[idx] { minute } else { month };
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(val), sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        let s = if *count == 1 {
                            val.to_string()
                        } else {
                            format!("{val:02}")
                        };
                        parts.push(RenderedPart::Text(s));
                    }
                }
            }
            FormatToken::DateHour { digits } => {
                if inherit_elapsed_h_after.is_some_and(|e| idx > e) {
                    // P67-T06 & P68-T05: Every `h`/`hh` after `[h]`, or promoted from `[m]`/`[s]`
                    // (`[h]"x"hh`, `[m]"x"hh"y"hh`, `[s]"x"hh"y"hh`), renders elapsed hours on
                    // `dt_clobbered_serial` (if `dt_initialized`) or `serial`.
                    let cur_s = if dt_initialized {
                        dt_clobbered_serial
                    } else {
                        serial
                    };
                    let elapsed_h = ((cur_s + half_ulp) * 24.0).floor().max(0.0) as u64;
                    if let Some(pos_str) = format_dbnum_elapsed(elapsed_h, sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        parts.push(RenderedPart::Text(format!(
                            "{elapsed_h:0width$}",
                            width = *digits
                        )));
                    }
                } else {
                    dt_initialized = true;
                    let h_val = if has_12h {
                        match hour % 12 {
                            0 => 12,
                            other => other,
                        }
                    } else {
                        hour
                    };
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(h_val), sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        let s = if *digits == 1 {
                            h_val.to_string()
                        } else {
                            format!("{h_val:02}")
                        };
                        parts.push(RenderedPart::Text(s));
                    }
                }
            }
            FormatToken::DateSecond { digits } => {
                if inherit_elapsed_s_after.is_some_and(|e| idx > e) {
                    let cur_s = if dt_initialized {
                        dt_clobbered_serial
                    } else {
                        serial
                    };
                    let elapsed_s = ((((cur_s + half_ulp) * 60.0) * 60.0) * 24.0)
                        .floor()
                        .max(0.0) as u64;
                    if let Some(pos_str) = format_dbnum_elapsed(elapsed_s, sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        parts.push(RenderedPart::Text(format!(
                            "{elapsed_s:0width$}",
                            width = *digits
                        )));
                    }
                } else {
                    dt_initialized = true;
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(second), sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        let s = if *digits == 1 {
                            second.to_string()
                        } else {
                            format!("{second:02}")
                        };
                        parts.push(RenderedPart::Text(s));
                    }
                }
            }
            FormatToken::ElapsedHours { digits } => {
                // Exact `0x00db4112` (`unit = 0`): `floor((cur_serial + half_ulp) * 24.0)`
                let cur_s = if dt_initialized {
                    dt_clobbered_serial
                } else {
                    serial
                };
                let elapsed_h = ((cur_s + half_ulp) * 24.0).floor().max(0.0) as u64;
                if let Some(pos_str) = format_dbnum_elapsed(elapsed_h, sec.dbnum, sec.locale_id) {
                    parts.push(RenderedPart::Literal(pos_str));
                } else {
                    parts.push(RenderedPart::Text(format!(
                        "{elapsed_h:0width$}",
                        width = *digits
                    )));
                }
            }
            FormatToken::ElapsedMinutes { digits } => {
                if downgraded_elapsed_idx == Some(idx) {
                    dt_initialized = true;
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(minute), sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        let s = if *digits == 1 {
                            minute.to_string()
                        } else {
                            format!("{minute:02}")
                        };
                        parts.push(RenderedPart::Text(s));
                    }
                } else {
                    // Exact `0x00db4112` (`unit = 1`): `floor(((cur_serial + half_ulp) * 60.0) * 24.0)`
                    let cur_s = if dt_initialized {
                        dt_clobbered_serial
                    } else {
                        serial
                    };
                    let elapsed_m = (((cur_s + half_ulp) * 60.0) * 24.0).floor().max(0.0) as u64;
                    if let Some(pos_str) = format_dbnum_elapsed(elapsed_m, sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        parts.push(RenderedPart::Text(format!(
                            "{elapsed_m:0width$}",
                            width = *digits
                        )));
                    }
                }
            }
            FormatToken::ElapsedSeconds { digits } => {
                if downgraded_elapsed_idx == Some(idx) {
                    dt_initialized = true;
                    if let Some(pos_str) =
                        format_dbnum_datetime_two_digit(u64::from(second), sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        let s = if *digits == 1 {
                            second.to_string()
                        } else {
                            format!("{second:02}")
                        };
                        parts.push(RenderedPart::Text(s));
                    }
                } else {
                    // Exact `0x00db4112` (`unit = 2`): `floor((((cur_serial + half_ulp) * 60.0) * 60.0) * 24.0)`
                    let cur_s = if dt_initialized {
                        dt_clobbered_serial
                    } else {
                        serial
                    };
                    let elapsed_s = ((((cur_s + half_ulp) * 60.0) * 60.0) * 24.0)
                        .floor()
                        .max(0.0) as u64;
                    if let Some(pos_str) = format_dbnum_elapsed(elapsed_s, sec.dbnum, sec.locale_id)
                    {
                        parts.push(RenderedPart::Literal(pos_str));
                    } else {
                        parts.push(RenderedPart::Text(format!(
                            "{elapsed_s:0width$}",
                            width = *digits
                        )));
                    }
                }
            }
            FormatToken::AmPm { text } => {
                dt_initialized = true;
                // P27-TXT-08 & P52-T09: With an explicit `[$-LCID]` locale override, Excel 16
                // formats BOTH `AM/PM` and short `A/P` (`a/p`) using Win32 `LOCALE_S1159`/
                // `LOCALE_S2359` (falling back to `"AM"`/`"PM"` when the locale string is empty).
                // Without a locale override, long `AM/PM` emits uppercase while short `A/P`
                // preserves each side's exact ASCII case (`A/p` -> `'A'`/`'p'`, `a/P` -> `'a'`/`'P'`).
                let is_pm = hour >= 12;
                let s = if let Some(lcid) = sec.locale_id {
                    crate::win_locale::query_windows_locale_ampm(lcid, is_pm)
                        .filter(|s| !s.is_empty())
                        .unwrap_or_else(|| if is_pm { "PM" } else { "AM" }.to_string())
                } else if text.len() <= 3 {
                    let bytes = text.as_bytes();
                    let ch = if is_pm {
                        bytes.get(2).copied().unwrap_or(b'P')
                    } else {
                        bytes.first().copied().unwrap_or(b'A')
                    };
                    (ch as char).to_string()
                } else if is_pm {
                    "PM".to_string()
                } else {
                    "AM".to_string()
                };
                parts.push(RenderedPart::Text(s));
            }
            FormatToken::General => {
                // P37-T08: Exact `EXCEL.EXE 0x006e1dc2..0x006e2042` (`ev_da226636ada9446d3650c5f07e00898126bca5bfcd8492b818f1ef2460d7534d`,
                // `ev_e95e34c2ebccde3a8a0c9b98cf10f4832275b4f23cca9c299d47b0208d24017d`):
                // `General` mixed into a DateTime section formats the post-`SerialToDateStruct`
                // accumulator `[ebp - 0x894]` without setting `dt_initialized`.
                let g_val = if is_pure_elapsed_only {
                    serial
                } else {
                    dt_clobbered_serial
                };
                let has_dbnum_fixed = sec
                    .dbnum
                    .is_some_and(|d| (1..=3).contains(&d) || (d == 4 && sec.locale_id.is_none()));
                if let Some((db, loc)) = resolve_effective_dbnum(sec.dbnum, sec.locale_id) {
                    let has_nn7 = sec.locale_id.is_some_and(|id| ((id >> 24) & 0x7F) != 0);
                    parts.push(RenderedPart::Literal(format_dbnum_general_f64(
                        g_val,
                        db,
                        loc,
                        has_dbnum_fixed,
                        has_nn7,
                    )));
                } else if has_dbnum_fixed {
                    parts.push(RenderedPart::Text(format_dbnum_ascii_fixed_general_f64(
                        g_val, false,
                    )));
                } else {
                    // P91-T07, P92-T06 & P93-T05: When `col_width_chars > 0` and `General` is
                    // mixed into a DateTime section (e.g. `:.00General`, `:.0General:.0`,
                    // `:.0yyyyGeneral:.0`, `:.0mmmGeneral:.0`, `:.0hGeneral:.0`, `:.0sGeneral:.0`,
                    // `[$-409]:.0General.0`, `:.0General"iii"`, `:.0General"WWW"`), Excel 16
                    // subtracts the exact Calibri 11pt pixel width of all other rendered tokens
                    // (`measure_calibri11_text_px`) from `effective_avail_px(col_width_chars)`,
                    // divides by `7` to compute `rem_w`, and `#`-fills the entire cell whenever
                    // `rem_w == 0` or `format_general_cell_number_for_width` returns all `#`s.
                    let g_txt = if col_width_chars > 0 {
                        let any_subsec = tokens.windows(2).any(|w| {
                            matches!(w, [FormatToken::DecimalPoint, FormatToken::DigitZero])
                        });
                        let mut other_text = String::new();
                        let mut other_prev_colon = false;
                        for (ti, t) in tokens.iter().enumerate() {
                            if ti == idx {
                                other_prev_colon = false;
                                continue;
                            }
                            match t {
                                FormatToken::Literal(lit) => {
                                    other_text.push_str(&collapse_bare_colons(
                                        lit,
                                        &mut other_prev_colon,
                                    ));
                                }
                                FormatToken::QuotedLiteral(lit) => {
                                    other_text.push_str(lit);
                                    other_prev_colon = false;
                                }
                                FormatToken::DecimalPoint => {
                                    other_text.push('.');
                                    other_prev_colon = false;
                                }
                                FormatToken::DigitZero => {
                                    other_text.push('0');
                                    other_prev_colon = false;
                                }
                                FormatToken::Slash => {
                                    other_text.push('/');
                                    other_prev_colon = false;
                                }
                                FormatToken::Percent => {
                                    other_text.push('%');
                                    other_prev_colon = false;
                                }
                                FormatToken::SkipWidth(_) => {
                                    other_text.push(' ');
                                    other_prev_colon = false;
                                }
                                FormatToken::DateYear { digits } => {
                                    if *digits <= 2 {
                                        other_text.push_str("00");
                                    } else {
                                        let ys = year.to_string();
                                        let pad = digits.saturating_sub(ys.len());
                                        for _ in 0..pad {
                                            other_text.push('0');
                                        }
                                        other_text.push_str(&ys);
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateMonthOrMin { count } => {
                                    let mi = (month as usize).saturating_sub(1).min(11);
                                    if *count <= 2 {
                                        let mv = if is_minute_token[ti] { minute } else { month };
                                        let s = mv.to_string();
                                        let pad = count.saturating_sub(s.len());
                                        for _ in 0..pad {
                                            other_text.push('0');
                                        }
                                        other_text.push_str(&s);
                                    } else {
                                        other_text.push_str(&resolve_gregorian_month_for_lcid(
                                            sec.locale_id,
                                            mi,
                                            *count,
                                        ));
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateBuddhistYear { digits } => {
                                    let by = if is_b2_with_cal && is_thai_buddhist {
                                        year + 1086
                                    } else if is_b2_with_cal && is_korea_tangun {
                                        year + 2333
                                    } else if sec.locale_id.is_none() || is_thai_buddhist {
                                        year + 543
                                    } else {
                                        year
                                    };
                                    if *digits <= 2 {
                                        let two = if by >= 10_000 {
                                            (by / 10) % 100
                                        } else {
                                            by % 100
                                        };
                                        other_text.push_str(&format!("{two:02}"));
                                    } else {
                                        other_text.push_str(&format!("{by:04}"));
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateEraYear { digits } => {
                                    if is_b2_with_cal && cal_hi == 0x04 {
                                        other_text.push_str(&format_b2_short_year(year - 1911));
                                    } else if is_b2_with_cal && is_korea_tangun {
                                        other_text.push_str(&format!("{:04}", year + 2333));
                                    } else if is_b2_with_cal && is_thai_buddhist {
                                        other_text.push_str(&format!("{:04}", year + 543));
                                    } else if let Some((_, _, _, ey)) = jp_era {
                                        if *digits <= 1 {
                                            other_text.push_str(&ey.to_string());
                                        } else {
                                            other_text.push_str(&format!("{ey:02}"));
                                        }
                                    } else {
                                        other_text.push_str(&format!("{year:04}"));
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateEra { count } => {
                                    if let Some((full2, short2, latin2, _, _)) = b2_jp_second_era {
                                        other_text.push_str(if *count >= 3 {
                                            full2
                                        } else if *count == 2 {
                                            short2
                                        } else {
                                            latin2
                                        });
                                    } else if let Some((full, short, latin, _)) = jp_era {
                                        other_text.push_str(if *count >= 3 {
                                            full
                                        } else if *count == 2 {
                                            short
                                        } else {
                                            latin
                                        });
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateDay { count } => {
                                    let di = sun0 % 7;
                                    if *count <= 2 {
                                        let s = day.to_string();
                                        let pad = count.saturating_sub(s.len());
                                        for _ in 0..pad {
                                            other_text.push('0');
                                        }
                                        other_text.push_str(&s);
                                    } else {
                                        other_text.push_str(&resolve_gregorian_weekday_for_lcid(
                                            sec.locale_id,
                                            di,
                                            *count == 3,
                                        ));
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::DateHour { digits } => {
                                    let hv = if has_12h {
                                        match hour % 12 {
                                            0 => 12,
                                            other => other,
                                        }
                                    } else {
                                        hour
                                    };
                                    let s = hv.to_string();
                                    let pad = digits.saturating_sub(s.len());
                                    for _ in 0..pad {
                                        other_text.push('0');
                                    }
                                    other_text.push_str(&s);
                                    other_prev_colon = false;
                                }
                                FormatToken::DateSecond { digits } => {
                                    let s = second.to_string();
                                    let pad = digits.saturating_sub(s.len());
                                    for _ in 0..pad {
                                        other_text.push('0');
                                    }
                                    other_text.push_str(&s);
                                    other_prev_colon = false;
                                }
                                FormatToken::ElapsedHours { digits }
                                | FormatToken::ElapsedMinutes { digits }
                                | FormatToken::ElapsedSeconds { digits } => {
                                    let cur_s = if dt_initialized || (ti > idx && any_subsec) {
                                        dt_clobbered_serial
                                    } else {
                                        serial
                                    };
                                    let raw = match t {
                                        FormatToken::ElapsedHours { .. } => {
                                            ((cur_s + half_ulp) * 24.0).floor().max(0.0) as u64
                                        }
                                        FormatToken::ElapsedMinutes { .. } => {
                                            (((cur_s + half_ulp) * 60.0) * 24.0).floor().max(0.0)
                                                as u64
                                        }
                                        _ => ((((cur_s + half_ulp) * 60.0) * 60.0) * 24.0)
                                            .floor()
                                            .max(0.0)
                                            as u64,
                                    };
                                    let s = raw.to_string();
                                    let pad = digits.saturating_sub(s.len());
                                    for _ in 0..pad {
                                        other_text.push('0');
                                    }
                                    other_text.push_str(&s);
                                    other_prev_colon = false;
                                }
                                FormatToken::AmPm { text } => {
                                    let is_pm = hour >= 12;
                                    if let Some(lcid) = sec.locale_id {
                                        let s = crate::win_locale::query_windows_locale_ampm(
                                            lcid, is_pm,
                                        )
                                        .filter(|s| !s.is_empty())
                                        .unwrap_or_else(|| {
                                            if is_pm { "PM" } else { "AM" }.to_string()
                                        });
                                        other_text.push_str(&s);
                                    } else if text.len() <= 3 {
                                        other_text.push(if is_pm { 'P' } else { 'A' });
                                    } else {
                                        other_text.push_str(if is_pm { "PM" } else { "AM" });
                                    }
                                    other_prev_colon = false;
                                }
                                FormatToken::GroupingOrScaleComma => {
                                    other_text.push(',');
                                    other_prev_colon = false;
                                }
                                _ => {
                                    other_prev_colon = false;
                                }
                            }
                        }
                        let avail_px = effective_avail_px(col_width_chars);
                        let other_px = crate::win_locale::measure_calibri11_text_px(&other_text)
                            .unwrap_or_else(|| {
                                (other_text.chars().count() as u32).saturating_mul(7)
                            });
                        let rem_w = (avail_px.saturating_sub(other_px) / 7) as usize;
                        if rem_w == 0 {
                            return Ok(FormattedDisplay {
                                text: "#".repeat(col_width_chars),
                                color_rgb: sec.color_rgb,
                            });
                        }
                        if rem_w < 11 {
                            let fitted = format_general_cell_number_for_width(g_val, rem_w, true);
                            if !fitted.is_empty() && fitted.bytes().all(|b| b == b'#') {
                                return Ok(FormattedDisplay {
                                    text: "#".repeat(col_width_chars),
                                    color_rgb: sec.color_rgb,
                                });
                            }
                            fitted
                        } else {
                            format_general_number(g_val)
                        }
                    } else {
                        format_general_number(g_val)
                    };
                    parts.push(RenderedPart::Text(g_txt));
                }
            }
            FormatToken::Literal(lit) => {
                parts.push(RenderedPart::Literal(collapse_bare_colons(
                    lit,
                    &mut prev_was_bare_colon,
                )));
            }
            FormatToken::QuotedLiteral(lit) => {
                parts.push(RenderedPart::Literal(lit.clone()));
            }
            FormatToken::Slash => parts.push(RenderedPart::Text("/".to_string())),
            FormatToken::DecimalPoint => {
                // P64-T08: Emit `.0`/`.00`/`.000` subsecond runs anywhere in a DateTime section
                // (truncating from `clamped_subsec` precision when mixed widths appear, e.g.
                // `hh:mm:ss.0 ss.000`).
                let mut k = idx + 1;
                while k < tokens.len() && matches!(tokens[k], FormatToken::DigitZero) {
                    k += 1;
                }
                let count = k - (idx + 1);
                if count > 0 {
                    // P89-T02b: Leading `.0`/`.00`/`.000` (e.g. `:.0[h]`, `:.00[m]`, `:.000[s]`)
                    // initializes `dt_clobbered_serial` for subsequent elapsed brackets.
                    dt_initialized = true;
                    let div = 10u64.pow((clamped_subsec.saturating_sub(count)) as u32);
                    let v = subsec_val / div;
                    parts.push(RenderedPart::Text(format!(".{v:0width$}", width = count)));
                    skip_subsec_until = k;
                } else {
                    parts.push(RenderedPart::Text(".".to_string()));
                }
            }
            FormatToken::GroupingOrScaleComma => {
                // P85-T01: Excel 16 collapses consecutive unquoted/unescaped comma runs in
                // DateTime sections to a single `,` (matching `format_general_mixed`).
                if !prev_was_comma {
                    parts.push(RenderedPart::Text(",".to_string()));
                    prev_was_comma = true;
                }
            }
            FormatToken::SkipWidth(_) => parts.push(RenderedPart::Text(" ".to_string())),
            FormatToken::FillRepeat(ch) => parts.push(RenderedPart::Fill(*ch)),
            _ => {}
        }
    }

    Ok(FormattedDisplay {
        text: finalize_parts(parts, col_width_chars, sec.locale_id, sec.dbnum),
        color_rgb: sec.color_rgb,
    })
}

/// P67-T06: Disambiguates `m`/`mm` tokens as minutes:
/// - `h`/`[h]` always arms the next `m`/`mm` (even across intervening `y/b/e/g/d/mmm` tokens and
///   after an earlier minute: `h:mm:h:mm`, `h"y"yy"m"mm`, `h"x"mmm"y"mm`, `ss"x"mm"y"h"z"mm`).
/// - `s`/`[s]` arms the next `m`/`mm` ONLY if no minute (`m`/`mm`/`[m]`) has yet been emitted
///   (`ss"y"yyyy"m"mm`, `ss"x"mmm"y"mm`, `[s]"x"mm`, while `mm"x"ss"y"mm`, `ss:mm:ss:mm`, and
///   `[m]"s"ss"m"mm` leave the later `mm` as month).
/// - `m`/`mm` directly before non-elapsed `s`/`.0{1,3}` is also a minute.
pub(crate) fn resolve_m_tokens(tokens: &[FormatToken]) -> Vec<bool> {
    let mut is_min = vec![false; tokens.len()];
    let mut saw_hour = false;
    let mut saw_sec = false;
    let mut ever_emitted_minute = false;
    // P70-T05: Once an elapsed bracket (`[h]`/`[m]`) appears, `before_second` no longer
    // promotes a later `m`/`mm` to minutes (`[m]"a"m.0 -> 0a1.2`, `[h]:mm:mm:ss -> ...:00:08:57`),
    // while regular `h:mm:mm:ss -> 12:00:00:57`, `h:m:m.00 -> 12:0:0.37` and `[m]"a"hh"b"m.0`
    // (`saw_hour`) still resolve to minutes.
    let mut saw_elapsed_hm = false;

    for (idx, tok) in tokens.iter().enumerate() {
        match tok {
            FormatToken::DateHour { .. } => {
                saw_hour = true;
            }
            FormatToken::ElapsedHours { .. } => {
                saw_hour = true;
                saw_elapsed_hm = true;
            }
            FormatToken::DateSecond { .. } | FormatToken::ElapsedSeconds { .. } => {
                if !ever_emitted_minute {
                    saw_sec = true;
                }
            }
            FormatToken::DecimalPoint
                if matches!(tokens.get(idx + 1), Some(FormatToken::DigitZero)) =>
            {
                // P89-T02a: Leading subsecond `.0{1,3}` (e.g. `:.0m`, `:.00m`, `:.000m`,
                // `:.0mm`, `a:.0m`) arms the following `m`/`mm` as minutes.
                if !ever_emitted_minute && !saw_elapsed_hm {
                    saw_sec = true;
                }
            }
            FormatToken::ElapsedMinutes { .. } => {
                ever_emitted_minute = true;
                saw_elapsed_hm = true;
                saw_hour = false;
                saw_sec = false;
            }
            FormatToken::DateMonthOrMin { count } if *count <= 2 => {
                let before_second = next_datetime_is_second(&tokens[idx + 1..]);
                if saw_hour || saw_sec || (!saw_elapsed_hm && before_second) {
                    is_min[idx] = true;
                    ever_emitted_minute = true;
                }
                saw_hour = false;
                saw_sec = false;
            }
            _ => {}
        }
    }
    is_min
}

fn next_datetime_is_second(rest: &[FormatToken]) -> bool {
    for (i, tok) in rest.iter().enumerate() {
        match tok {
            // P27-TXT-06 & P65-T10: Non-elapsed `s`/`ss` or a `.0{1,3}` subsecond specifier
            // (`mm.00`, `mm"x".00`, `yyyy-mm.00`) turns preceding `m`/`mm` into minutes; `[ss]`
            // leaves preceding `m` as month (`TEXT(45000.25,"m:[ss]") -> "3:43200"`).
            FormatToken::DateSecond { .. } => return true,
            FormatToken::DecimalPoint
                if matches!(rest.get(i + 1), Some(FormatToken::DigitZero)) =>
            {
                return true;
            }
            FormatToken::DateYear { .. }
            | FormatToken::DateBuddhistYear { .. }
            | FormatToken::DateEraYear { .. }
            | FormatToken::DateEra { .. }
            | FormatToken::DateMonthOrMin { .. }
            | FormatToken::DateDay { .. }
            | FormatToken::DateHour { .. }
            | FormatToken::ElapsedHours { .. }
            | FormatToken::ElapsedMinutes { .. }
            | FormatToken::ElapsedSeconds { .. } => return false,
            _ => {}
        }
    }
    false
}
