//! Isolated Win32 `GetLocaleInfoW` / `RegGetValueW` FFI wrapper for Excel `[$-F800]` (system Long
//! Date), `[$-F400]` (system Time), and Office 16 UI language queries, keeping `format/eval.rs`
//! and `formula/functions_lookup_text.rs` 100% Safe Rust.

#[cfg(windows)]
use std::sync::OnceLock;

#[cfg(windows)]
#[repr(C)]
struct WinSystemTime {
    w_year: u16,
    w_month: u16,
    w_day_of_week: u16,
    w_day: u16,
    w_hour: u16,
    w_minute: u16,
    w_second: u16,
    w_milliseconds: u16,
}

#[cfg(windows)]
#[repr(C)]
struct WinSize {
    cx: i32,
    cy: i32,
}

#[cfg(windows)]
#[repr(C)]
#[derive(Copy, Clone, Default)]
struct WinScriptAnalysis {
    e_script_bits: u16,
    state_bits: u16,
}

#[cfg(windows)]
#[repr(C)]
#[derive(Copy, Clone, Default)]
struct WinScriptItem {
    i_char_pos: i32,
    a: WinScriptAnalysis,
}

#[cfg(windows)]
#[repr(C)]
#[derive(Copy, Clone, Default)]
struct WinGOffset {
    du: i32,
    dv: i32,
}

#[cfg(windows)]
#[repr(C)]
#[derive(Copy, Clone, Default)]
struct WinAbc {
    abc_a: i32,
    abc_b: u32,
    abc_c: i32,
}

#[cfg(windows)]
// SAFETY: Win32 `usp10.dll` stdcall FFI (`usp10.h`); callers pass valid UTF-16 slices, non-null
// zeroed `SCRIPT_CONTROL`/`SCRIPT_STATE`, properly sized glyph/attribute/advance buffers, and
// pair every `SCRIPT_CACHE` populated by `ScriptShape` with `ScriptFreeCache`.
#[link(name = "usp10")]
extern "system" {
    fn ScriptItemize(
        pwc_in_chars: *const u16,
        c_in_chars: i32,
        c_max_items: i32,
        ps_control: *const u32,
        ps_state: *const u16,
        p_items: *mut WinScriptItem,
        pc_items: *mut i32,
    ) -> i32;
    fn ScriptShape(
        hdc: isize,
        psc: *mut isize,
        pwc_chars: *const u16,
        c_chars: i32,
        c_max_glyphs: i32,
        psa: *mut WinScriptAnalysis,
        pw_out_glyphs: *mut u16,
        pw_log_clust: *mut u16,
        psva: *mut u16,
        pc_glyphs: *mut i32,
    ) -> i32;
    fn ScriptPlace(
        hdc: isize,
        psc: *mut isize,
        pw_glyphs: *const u16,
        c_glyphs: i32,
        psva: *const u16,
        psa: *mut WinScriptAnalysis,
        pi_advance: *mut i32,
        p_goffset: *mut WinGOffset,
        p_abc: *mut WinAbc,
    ) -> i32;
    fn ScriptFreeCache(psc: *mut isize) -> i32;
}

#[cfg(windows)]
// SAFETY: Win32 `kernel32.dll` standard `stdcall` FFI declarations (`winnls.h`): all callers pass
// valid UTF-16 slice pointers and initialized structs with explicit lengths.
#[link(name = "kernel32")]
extern "system" {
    fn GetLocaleInfoW(locale: u32, lctype: u32, lp_lc_data: *mut u16, cch_data: i32) -> i32;
    fn GetCalendarInfoW(
        locale: u32,
        calendar: u32,
        caltype: u32,
        lp_cal_data: *mut u16,
        cch_data: i32,
        lp_value: *mut u32,
    ) -> i32;
    fn GetDateFormatW(
        locale: u32,
        dw_flags: u32,
        lp_date: *const WinSystemTime,
        lp_format: *const u16,
        lp_date_str: *mut u16,
        cch_date: i32,
    ) -> i32;
    fn CompareStringW(
        locale: u32,
        dw_cmp_flags: u32,
        lp_string1: *const u16,
        cch_count1: i32,
        lp_string2: *const u16,
        cch_count2: i32,
    ) -> i32;
    fn MultiByteToWideChar(
        code_page: u32,
        dw_flags: u32,
        lp_multi_byte_str: *const u8,
        cb_multi_byte: i32,
        lp_wide_char_str: *mut u16,
        cch_wide_char: i32,
    ) -> i32;
    fn WideCharToMultiByte(
        code_page: u32,
        dw_flags: u32,
        lp_wide_char_str: *const u16,
        cch_wide_char: i32,
        lp_multi_byte_str: *mut u8,
        cb_multi_byte: i32,
        lp_default_char: *const u8,
        lp_used_default_char: *mut i32,
    ) -> i32;
    fn GetUserDefaultUILanguage() -> u16;
    fn GetLocalTime(lp_system_time: *mut WinSystemTime);
}

#[cfg(windows)]
#[cfg(windows)]
// SAFETY: Win32 `gdi32.dll` standard `stdcall` FFI declarations (`wingdi.h`): callers pass valid
// NUL-terminated font names, valid UTF-16 text slices with explicit lengths, and delete created DCs/fonts.
#[link(name = "gdi32")]
extern "system" {
    fn CreateCompatibleDC(hdc: isize) -> isize;
    fn DeleteDC(hdc: isize) -> i32;
    fn CreateFontW(
        c_height: i32,
        c_width: i32,
        c_escapement: i32,
        c_orientation: i32,
        c_weight: i32,
        b_italic: u32,
        b_underline: u32,
        b_strike_out: u32,
        i_char_set: u32,
        i_out_precision: u32,
        i_clip_precision: u32,
        i_quality: u32,
        i_pitch_and_family: u32,
        psz_face_name: *const u16,
    ) -> isize;
    fn SelectObject(hdc: isize, h: isize) -> isize;
    fn DeleteObject(ho: isize) -> i32;
    fn GetTextExtentPoint32W(hdc: isize, lp_string: *const u16, c: i32, psizl: *mut WinSize)
        -> i32;
    fn GetGlyphIndicesW(hdc: isize, lpstr: *const u16, c: i32, pgi: *mut u16, fl: u32) -> u32;
}

#[cfg(windows)]
// SAFETY: Win32 `advapi32.dll` standard `stdcall` FFI declaration matching `winreg.h`:
// `RegGetValueW` reads NUL-terminated UTF-16 `lp_sub_key`/`lp_value` and writes at most
// `*pcb_data` bytes into `pv_data`.
#[link(name = "advapi32")]
extern "system" {
    fn RegGetValueW(
        hkey: isize,
        lp_sub_key: *const u16,
        lp_value: *const u16,
        dw_flags: u32,
        pdw_type: *mut u32,
        pv_data: *mut u16,
        pcb_data: *mut u32,
    ) -> i32;
}

#[cfg(windows)]
fn query_reg_sz(hkey: isize, sub_key: &str, value_name: &str) -> Option<String> {
    const RRF_RT_REG_SZ: u32 = 0x0000_0002;
    let sub_w: Vec<u16> = sub_key.encode_utf16().chain(std::iter::once(0)).collect();
    let val_w: Vec<u16> = value_name
        .encode_utf16()
        .chain(std::iter::once(0))
        .collect();
    let mut buf = [0u16; 128];
    let mut cb_data = (buf.len() * std::mem::size_of::<u16>()) as u32;
    // SAFETY: `sub_w` and `val_w` are NUL-terminated UTF-16 slices, `buf` is a writable stack
    // buffer whose byte capacity is passed in `cb_data`, and `pdw_type` may be null.
    let status = unsafe {
        RegGetValueW(
            hkey,
            sub_w.as_ptr(),
            val_w.as_ptr(),
            RRF_RT_REG_SZ,
            std::ptr::null_mut(),
            buf.as_mut_ptr(),
            &mut cb_data,
        )
    };
    if status != 0 || cb_data < 2 {
        return None;
    }
    let units = ((cb_data as usize) / 2).min(buf.len());
    let trimmed = if units > 0 && buf[units - 1] == 0 {
        units - 1
    } else {
        units
    };
    let s = String::from_utf16(&buf[..trimmed]).ok()?;
    let t = s.trim();
    if t.is_empty() {
        None
    } else {
        Some(t.to_ascii_lowercase())
    }
}

#[cfg(windows)]
pub(crate) fn office_ui_language_tag() -> Option<&'static str> {
    static CACHED: OnceLock<Option<String>> = OnceLock::new();
    CACHED
        .get_or_init(|| {
            const HKEY_CURRENT_USER: isize = 0x8000_0001_u32 as i32 as isize;
            const HKEY_LOCAL_MACHINE: isize = 0x8000_0002_u32 as i32 as isize;
            query_reg_sz(
                HKEY_CURRENT_USER,
                r"Software\Microsoft\Office\16.0\Common\LanguageResources",
                "UILanguageTag",
            )
            .or_else(|| {
                query_reg_sz(
                    HKEY_LOCAL_MACHINE,
                    r"Software\Microsoft\Office\ClickToRun\Configuration",
                    "ClientCulture",
                )
            })
        })
        .as_deref()
}

#[cfg(not(windows))]
pub(crate) fn office_ui_language_tag() -> Option<&'static str> {
    None
}

#[cfg(windows)]
pub(crate) fn is_english_ui_language() -> bool {
    if let Some(tag) = office_ui_language_tag() {
        return tag == "en" || tag.starts_with("en-");
    }
    // SAFETY: `GetUserDefaultUILanguage` takes no pointers or state and returns the Win32 LANGID.
    // Primary language ID sits in bits 0..10 (`LANG_ENGLISH == 0x09`).
    let lang_id = unsafe { GetUserDefaultUILanguage() };
    (lang_id & 0x03FF) == 0x0009
}

#[cfg(not(windows))]
pub(crate) fn is_english_ui_language() -> bool {
    true
}

#[cfg(windows)]
pub(crate) fn query_windows_locale_picture(lctype: u32) -> Option<String> {
    const LOCALE_USER_DEFAULT: u32 = 0x0400;
    query_windows_locale_str(LOCALE_USER_DEFAULT, lctype)
}

#[cfg(windows)]
#[inline]
fn normalize_excel_format_lcid(raw_lcid: u32) -> u32 {
    // P54-T07: Office/Excel maps legacy Spanish Traditional Sort (`0x040A`) to Modern Sort
    // (`0x0C0A`, `es-ES` -> `ju.` / `may.`).
    match raw_lcid & 0xFFFF {
        0x040A => 0x0C0A,
        other => other,
    }
}

#[cfg(windows)]
pub(crate) fn query_windows_locale_ampm(lcid: u32, is_pm: bool) -> Option<String> {
    const LOCALE_S1159: u32 = 0x0028;
    const LOCALE_S2359: u32 = 0x0029;
    query_windows_locale_str(
        normalize_excel_format_lcid(lcid),
        if is_pm { LOCALE_S2359 } else { LOCALE_S1159 },
    )
}

#[cfg(windows)]
fn query_windows_locale_str(locale: u32, lctype: u32) -> Option<String> {
    let mut buf = [0u16; 128];
    // SAFETY: `buf` is a valid writable stack buffer of length `buf.len() as i32` passed to
    // Win32 `GetLocaleInfoW`; returned count includes the trailing NUL when `len > 0`.
    let len = unsafe { GetLocaleInfoW(locale, lctype, buf.as_mut_ptr(), buf.len() as i32) };
    if len <= 1 || (len as usize) > buf.len() {
        return None;
    }
    String::from_utf16(&buf[..(len as usize - 1)]).ok()
}

#[cfg(windows)]
pub(crate) fn query_windows_hijri_month(
    lcid: u32,
    month_zero_based: usize,
    abbr: bool,
) -> Option<String> {
    if month_zero_based >= 12 {
        return None;
    }
    let lang = lcid & 0xFFFF;
    // P63-T01: MSO provides built-in Bengali (`0x0045`/`0x0845`) Hijri months (where Win32
    // `GetCalendarInfoW(CAL_HIJRI)` returns empty) and aliases `0x0046` -> `0x0846` (`pa-Arab-PK`)
    // and `0x0467` -> `0x0867` (`ff-Latn-SN`).
    if matches!(lang, 0x0045 | 0x0845) {
        const BN_HIJRI_ABBR: [&str; 12] = [
            "মহরম",
            "সফর",
            "রবি-উল-আউয়াল",
            "রবি-আথ-থানি",
            "জুমাদা-আল-উলা",
            "জুমাদা-আথ-আখিরা",
            "রজব",
            "শাবান",
            "রমজান",
            "শাওয়াল",
            "ধু-আল-কদা",
            "ধূ-আল-হিজ্জা",
        ];
        if !abbr && month_zero_based == 3 {
            return Some("রবিp-আথ-থানি".to_string());
        }
        return Some(BN_HIJRI_ABBR[month_zero_based].to_string());
    }
    let query_lcid = match lang {
        0x0046 => 0x0846,
        0x0467 => 0x0867,
        _ => lang,
    };
    const CAL_HIJRI: u32 = 6;
    const CAL_SMONTHNAME1: u32 = 0x0015;
    const CAL_SABBREVMONTHNAME1: u32 = 0x0022;
    let base = if abbr {
        CAL_SABBREVMONTHNAME1
    } else {
        CAL_SMONTHNAME1
    };
    let mut buf = [0u16; 128];
    // SAFETY: `buf` is a writable stack buffer of length `buf.len() as i32` passed to Win32
    // `GetCalendarInfoW`, `lp_value` is nullable for string queries, and returned `len` includes
    // the trailing NUL when `len > 0`.
    let len = unsafe {
        GetCalendarInfoW(
            query_lcid,
            CAL_HIJRI,
            base + (month_zero_based as u32),
            buf.as_mut_ptr(),
            buf.len() as i32,
            std::ptr::null_mut(),
        )
    };
    if len <= 1 || (len as usize) > buf.len() {
        return None;
    }
    String::from_utf16(&buf[..(len as usize - 1)]).ok()
}

#[cfg(windows)]
pub(crate) fn query_windows_hijri_weekday(lcid: u32, sun0: usize, abbr: bool) -> Option<String> {
    if sun0 >= 7 {
        return None;
    }
    let lang = lcid & 0xFFFF;
    let primary = lang & 0x03FF;
    // P54-T06, P61-T03, P63-T01 & P63-T02 (`EXCEL.EXE 20468` `0x004584b1`): MSO overrides
    // Indonesian (`0x0021`/`0x0421`), Bengali-BD (`0x0045`/`0x0845`), and Yoruba (`0x006A`/
    // `0x046A`, both `ddd` `Mon="Aj"`/`Fri="Ẹt"` and `dddd` `Ọjọ́ ...`) Hijri weekdays, and
    // aliases `0x0046` -> `0x0846` (`pa-Arab-PK`) and `0x0467` -> `0x0867` (`ff-Latn-SN`).
    if primary == 0x0021 {
        const ID_ABBR: [&str; 7] = ["Mgg", "Sen", "Sel", "Rab", "Kam", "Jum", "Sab"];
        const ID_FULL: [&str; 7] = [
            "Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu",
        ];
        return Some((if abbr { ID_ABBR[sun0] } else { ID_FULL[sun0] }).to_string());
    }
    if matches!(lang, 0x0045 | 0x0845) {
        const BN_ABBR: [&str; 7] = ["রবি.", "সোম.", "মঙ্গল.", "বুধ.", "বৃহ.", "শুক্র.", "শনি."];
        const BN_FULL: [&str; 7] = [
            "রবিবার",
            "সোমবার",
            "মঙ্গলবার",
            "বুধবার",
            "বৃহস্পতিবার",
            "শুক্রবার",
            "শনিবার",
        ];
        return Some((if abbr { BN_ABBR[sun0] } else { BN_FULL[sun0] }).to_string());
    }
    if primary == 0x006A {
        if abbr {
            if sun0 == 1 {
                return Some("Aj".to_string());
            }
            if sun0 == 5 {
                return Some("Ẹt".to_string());
            }
        } else {
            const YO_FULL: [&str; 7] = [
                "Ọjọ́ Àìkú",
                "Ọjọ́ Ajé",
                "Ọjọ́ Ìsẹ́gun",
                "Ọjọ́rú",
                "Ọjọ́bọ̀",
                "Ọjọ́ Ẹtì",
                "Ọjọ́ Àbámẹ́ta",
            ];
            return Some(YO_FULL[sun0].to_string());
        }
    }
    let query_lcid = match lang {
        0x0046 => 0x0846,
        0x0467 => 0x0867,
        _ => lang,
    };
    const CAL_HIJRI: u32 = 6;
    const CAL_SDAYNAME1: u32 = 0x0007;
    const CAL_SABBREVDAYNAME1: u32 = 0x000E;
    let mon0 = ((sun0 + 6) % 7) as u32;
    let base = if abbr {
        CAL_SABBREVDAYNAME1
    } else {
        CAL_SDAYNAME1
    };
    let mut buf = [0u16; 128];
    // SAFETY: `buf` is a writable stack buffer of length `buf.len() as i32` passed to Win32
    // `GetCalendarInfoW`, `lp_value` is nullable for string queries, and returned `len` includes
    // the trailing NUL when `len > 0`.
    let len = unsafe {
        GetCalendarInfoW(
            query_lcid,
            CAL_HIJRI,
            base + mon0,
            buf.as_mut_ptr(),
            buf.len() as i32,
            std::ptr::null_mut(),
        )
    };
    if len <= 1 || (len as usize) > buf.len() {
        return None;
    }
    String::from_utf16(&buf[..(len as usize - 1)]).ok()
}

#[cfg(windows)]
pub(crate) fn query_windows_locale_weekday(lcid: u32, sun0: usize, abbr: bool) -> Option<String> {
    if sun0 >= 7 {
        return None;
    }
    let norm = normalize_excel_format_lcid(lcid);
    // P55-T07 & P62-T03: Neutral Arabic (`0x0001`), neutral Bulgarian (`0x0002`), and pseudo-locale
    // `0x0901` Gregorian formats fall back to default US English.
    if matches!(norm, 0x0001 | 0x0002 | 0x0901) {
        return None;
    }
    // P55-T10 & P62-T03 (`EXCEL.EXE 20468` `0x004584b1`,
    // `ev_51fb3de31d6f32092c1aad851a5a4c0848b1e6c3fc4dc8b6ddcd9453b34f3960`):
    // Office 16 / MSO weekday table overrides across all 402 Windows LCIDs.
    let mso_ov = if abbr {
        mso_gregorian_weekday_abbr_override(norm, sun0)
    } else {
        mso_gregorian_weekday_full_override(norm, sun0)
    };
    if let Some(s) = mso_ov {
        return Some(s.to_string());
    }
    const LOCALE_SDAYNAME1: u32 = 0x002A;
    const LOCALE_SABBREVDAYNAME1: u32 = 0x0031;
    let mon0 = ((sun0 + 6) % 7) as u32;
    let base = if abbr {
        LOCALE_SABBREVDAYNAME1
    } else {
        LOCALE_SDAYNAME1
    };
    query_windows_locale_str(norm, base + mon0)
}

#[cfg(windows)]
pub(crate) fn query_windows_locale_month(
    lcid: u32,
    month_zero_based: usize,
    abbr: bool,
) -> Option<String> {
    if month_zero_based >= 12 {
        return None;
    }
    let norm = normalize_excel_format_lcid(lcid);
    // P55-T07, P56-T08 & P62-T03: Neutral Arabic (`0x0001`), neutral Bulgarian (`0x0002`), and
    // `0x0901` Gregorian formats fall back to default US English; among the 16 regional Arabic
    // LCIDs (`(norm & 0x03FF) == 0x0001`), only the 4 Levantine locales (`0x0801`, `0x2801`,
    // `0x2C01`, `0x3001`) keep Levantine month names while the other 12 use `0x0401`.
    if matches!(norm, 0x0001 | 0x0002 | 0x0901) {
        return None;
    }
    let eff_lcid =
        if (norm & 0x03FF) == 0x0001 && !matches!(norm, 0x0801 | 0x2801 | 0x2C01 | 0x3001) {
            0x0401
        } else {
            norm
        };
    // P55-T10 & P62-T03 (`EXCEL.EXE 20468` `0x004584b1`,
    // `ev_51fb3de31d6f32092c1aad851a5a4c0848b1e6c3fc4dc8b6ddcd9453b34f3960`):
    // Office 16 / MSO month table overrides across all 402 Windows LCIDs (including Czech Roman
    // numerals, Slovak numeric months, Pashto Afghan solar months, Tamazight Levantine, etc.).
    let mso_ov = if abbr {
        mso_gregorian_month_abbr_override(eff_lcid, month_zero_based)
    } else {
        mso_gregorian_month_full_override(eff_lcid, month_zero_based)
    };
    if let Some(s) = mso_ov {
        return Some(s.to_string());
    }
    const LOCALE_SMONTHNAME1: u32 = 0x0038;
    const LOCALE_SABBREVMONTHNAME1: u32 = 0x0044;
    let base = if abbr {
        LOCALE_SABBREVMONTHNAME1
    } else {
        LOCALE_SMONTHNAME1
    };
    query_windows_locale_str(eff_lcid, base + (month_zero_based as u32))
}

#[cfg(windows)]
pub(crate) fn query_windows_alt_calendar_ymd(
    lcid: u32,
    gy: i32,
    gm: u32,
    gd: u32,
    sun0: u16,
) -> Option<(i32, u32, u32)> {
    if !(1601..=9999).contains(&gy) || !(1..=12).contains(&gm) || !(1..=31).contains(&gd) {
        return None;
    }
    const DATE_USE_ALT_CALENDAR: u32 = 0x0000_0010;
    let st = WinSystemTime {
        w_year: gy as u16,
        w_month: gm as u16,
        w_day_of_week: sun0,
        w_day: gd as u16,
        w_hour: 0,
        w_minute: 0,
        w_second: 0,
        w_milliseconds: 0,
    };
    let fmt_w: Vec<u16> = "yyyy-M-d\0".encode_utf16().collect();
    let mut buf = [0u16; 64];
    // SAFETY: `st` is a valid initialized `SYSTEMTIME`, `fmt_w` is NUL-terminated UTF-16, and
    // `buf` is a writable stack buffer whose capacity is passed as `buf.len() as i32`.
    let len = unsafe {
        GetDateFormatW(
            lcid & 0xFFFF,
            DATE_USE_ALT_CALENDAR,
            &st,
            fmt_w.as_ptr(),
            buf.as_mut_ptr(),
            buf.len() as i32,
        )
    };
    if len <= 1 || (len as usize) > buf.len() {
        return None;
    }
    let raw = String::from_utf16(&buf[..(len as usize - 1)]).ok()?;
    let clean: String = raw
        .chars()
        .filter(|&c| c.is_ascii_digit() || c == '-')
        .collect();
    let mut parts = clean.split('-');
    let y: i32 = parts.next()?.parse().ok()?;
    let m: u32 = parts.next()?.parse().ok()?;
    let d: u32 = parts.next()?.parse().ok()?;
    Some((y, m, d))
}

#[cfg(windows)]
#[derive(Copy, Clone, PartialEq, Eq)]
enum ScriptFallbackFont {
    Calibri,
    Tahoma,
    MalgunGothic,
    NirmalaUi,
    LeelawadeeUi,
    MicrosoftHimalaya,
    MyanmarText,
    Sylfaen,
    Ebrima,
    Gadugi,
    MvBoli,
    MongolianBaiti,
    JavaneseText,
    MicrosoftYiBaiti,
    SegoeUiHistoric,
    MicrosoftYaHei,
    MicrosoftTaiLe,
    MicrosoftNewTaiLue,
    MicrosoftPhagsPa,
    SegoeUiSymbol,
    SegoeUiEmoji,
    CambriaMath,
    SimSunExtB,
    MsGothic,
    Arial,
    YuGothic,
}

#[cfg(windows)]
impl ScriptFallbackFont {
    /// P66-T09: Complete 211-entry Windows Uniscribe `SCRIPT_ANALYSIS.eScript` -> Office 16
    /// built-in fallback face table verified across all 182 active scripts (`0..=210`) against
    /// live Excel 16 AutoFit COM.
    fn from_escript(esc: u16) -> Option<Self> {
        match esc {
            10 => Some(Self::Sylfaen),
            14 | 17 | 20 | 22 => Some(Self::MicrosoftYaHei),
            19 => Some(Self::MalgunGothic),
            21 => Some(Self::MicrosoftYiBaiti),
            30 => Some(Self::SegoeUiHistoric),
            31 | 32 => Some(Self::Tahoma),
            34..=39 | 41..=44 | 46..=53 | 72 | 97 | 98 => Some(Self::NirmalaUi),
            54 => Some(Self::MicrosoftHimalaya),
            56..=59 | 94 => Some(Self::LeelawadeeUi),
            60 => Some(Self::MyanmarText),
            62 => Some(Self::MongolianBaiti),
            64 | 79 | 82..=86 => Some(Self::Ebrima),
            66 => Some(Self::MvBoli),
            67 | 68 | 185 => Some(Self::Gadugi),
            69 | 80 => Some(Self::SegoeUiSymbol),
            70 | 71 | 91 | 129 | 144 | 146 | 150 => Some(Self::SegoeUiHistoric),
            75 => Some(Self::MicrosoftTaiLe),
            76 | 77 => Some(Self::MicrosoftNewTaiLue),
            78 => Some(Self::MicrosoftPhagsPa),
            81 => Some(Self::CambriaMath),
            95 => Some(Self::JavaneseText),
            195 => Some(Self::SegoeUiEmoji),
            _ => None,
        }
    }

    fn face_utf16(self) -> Vec<u16> {
        let name = match self {
            Self::Calibri => "Calibri\0",
            Self::Tahoma => "Tahoma\0",
            Self::MalgunGothic => "Malgun Gothic\0",
            Self::NirmalaUi => "Nirmala UI\0",
            Self::LeelawadeeUi => "Leelawadee UI\0",
            Self::MicrosoftHimalaya => "Microsoft Himalaya\0",
            Self::MyanmarText => "Myanmar Text\0",
            Self::Sylfaen => "Sylfaen\0",
            Self::Ebrima => "Ebrima\0",
            Self::Gadugi => "Gadugi\0",
            Self::MvBoli => "MV Boli\0",
            Self::MongolianBaiti => "Mongolian Baiti\0",
            Self::JavaneseText => "Javanese Text\0",
            Self::MicrosoftYiBaiti => "Microsoft Yi Baiti\0",
            Self::SegoeUiHistoric => "Segoe UI Historic\0",
            Self::MicrosoftYaHei => "Microsoft YaHei\0",
            Self::MicrosoftTaiLe => "Microsoft Tai Le\0",
            Self::MicrosoftNewTaiLue => "Microsoft New Tai Lue\0",
            Self::MicrosoftPhagsPa => "Microsoft PhagsPa\0",
            Self::SegoeUiSymbol => "Segoe UI Symbol\0",
            Self::SegoeUiEmoji => "Segoe UI Emoji\0",
            Self::CambriaMath => "Cambria Math\0",
            Self::SimSunExtB => "SimSun-ExtB\0",
            Self::MsGothic => "MS Gothic\0",
            Self::Arial => "Arial\0",
            Self::YuGothic => "Yu Gothic\0",
        };
        name.encode_utf16().collect()
    }

    fn slot(self) -> usize {
        match self {
            Self::Calibri => 0,
            Self::Tahoma => 1,
            Self::MalgunGothic => 2,
            Self::NirmalaUi => 3,
            Self::LeelawadeeUi => 4,
            Self::MicrosoftHimalaya => 5,
            Self::MyanmarText => 6,
            Self::Sylfaen => 7,
            Self::Ebrima => 8,
            Self::Gadugi => 9,
            Self::MvBoli => 10,
            Self::MongolianBaiti => 11,
            Self::JavaneseText => 12,
            Self::MicrosoftYiBaiti => 13,
            Self::SegoeUiHistoric => 14,
            Self::MicrosoftYaHei => 15,
            Self::MicrosoftTaiLe => 16,
            Self::MicrosoftNewTaiLue => 17,
            Self::MicrosoftPhagsPa => 18,
            Self::SegoeUiSymbol => 19,
            Self::SegoeUiEmoji => 20,
            Self::CambriaMath => 21,
            Self::SimSunExtB => 22,
            Self::MsGothic => 23,
            Self::Arial => 24,
            Self::YuGothic => 25,
        }
    }
}

#[cfg(windows)]
#[derive(Copy, Clone, PartialEq, Eq)]
enum RunMeasureMode {
    Font(ScriptFallbackFont),
    Notdef4Px,
    ZeroPx,
}

#[cfg(windows)]
fn is_office16_emoji_presentation(cp: u32) -> bool {
    matches!(
        cp,
        0x231A..=0x231B
            | 0x23E9..=0x23EC
            | 0x23F0
            | 0x23F3
            | 0x25FD..=0x25FE
            | 0x2614..=0x2615
            | 0x2648..=0x2653
            | 0x267F
            | 0x2693
            | 0x26A1
            | 0x26AA..=0x26AB
            | 0x26BD..=0x26BE
            | 0x26C4..=0x26C5
            | 0x26CE
            | 0x26D4
            | 0x26EA
            | 0x26F2..=0x26F3
            | 0x26F5
            | 0x26FA
            | 0x26FD
            | 0x2705
            | 0x270A..=0x270B
            | 0x2728
            | 0x274C
            | 0x274E
            | 0x2753..=0x2755
            | 0x2757
            | 0x2795..=0x2797
            | 0x27B0
            | 0x27BF
            | 0x2B1B..=0x2B1C
            | 0x2B50
            | 0x2B55
            | 0x1F004
            | 0x1F0CF
            | 0x1F300..=0x1F6FF
            | 0x1F900..=0x1F9FF
    )
}

#[cfg(windows)]
#[cfg(windows)]
static GDI_MEASURE_LOCK: std::sync::Mutex<()> = std::sync::Mutex::new(());

/// Runs `measure` once per `key`: making a DC and fonts for every cell on every repaint is slow.
fn measure_cached<K, Q>(
    cache: &'static std::thread::LocalKey<std::cell::RefCell<std::collections::HashMap<K, u32>>>,
    key: &Q,
    measure: impl FnOnce() -> Option<u32>,
) -> Option<u32>
where
    K: std::borrow::Borrow<Q> + std::hash::Hash + Eq,
    Q: std::hash::Hash + Eq + ToOwned<Owned = K> + ?Sized,
{
    if let Some(px) = cache.with(|c| c.borrow().get(key).copied()) {
        return Some(px);
    }
    let px = measure()?;
    cache.with(|c| {
        let mut map = c.borrow_mut();
        if map.len() >= 20_000 {
            map.clear();
        }
        map.insert(key.to_owned(), px);
    });
    Some(px)
}

thread_local! {
    static TEXT_PX: std::cell::RefCell<std::collections::HashMap<String, u32>> = Default::default();
    static UNIT_PX: std::cell::RefCell<std::collections::HashMap<u16, u32>> = Default::default();
}

pub(crate) fn measure_calibri_bmp_px(unit: u16) -> Option<u32> {
    measure_cached(&UNIT_PX, &unit, || measure_calibri_bmp_px_uncached(unit))
}

#[cfg(windows)]
fn measure_calibri_bmp_px_uncached(unit: u16) -> Option<u32> {
    let _guard = GDI_MEASURE_LOCK.lock().unwrap_or_else(|e| e.into_inner());
    // SAFETY: Serialized by `GDI_MEASURE_LOCK`; uses a private memory DC (`CreateCompatibleDC(0)`)
    // deleted before return, paired with `CreateFontW`/`DeleteObject` and a 1-unit stack slice.
    unsafe {
        let hdc = CreateCompatibleDC(0);
        if hdc == 0 {
            return None;
        }
        let cal_face = ScriptFallbackFont::Calibri.face_utf16();
        let hf = CreateFontW(-15, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, cal_face.as_ptr());
        if hf == 0 {
            DeleteDC(hdc);
            return None;
        }
        let old = SelectObject(hdc, hf);
        let mut sz = WinSize { cx: 0, cy: 0 };
        let ok = GetTextExtentPoint32W(hdc, &unit, 1, &mut sz);
        SelectObject(hdc, old);
        DeleteObject(hf);
        DeleteDC(hdc);
        if ok != 0 && sz.cx >= 0 {
            Some(sz.cx as u32)
        } else {
            None
        }
    }
}

#[cfg(not(windows))]
fn measure_calibri_bmp_px_uncached(_unit: u16) -> Option<u32> {
    None
}

pub(crate) fn measure_calibri11_text_px(text: &str) -> Option<u32> {
    measure_cached(&TEXT_PX, text, || measure_calibri11_text_px_uncached(text))
}

fn measure_calibri11_text_px_uncached(text: &str) -> Option<u32> {
    if text.is_empty() {
        return Some(0);
    }
    // P103-T07: Serialize Win32 GDI/Uniscribe calls and use a private memory DC so concurrent
    // test/recalc threads cannot corrupt `SIZE.cx` or fight over the shared desktop DC.
    let _guard = GDI_MEASURE_LOCK.lock().unwrap_or_else(|e| e.into_inner());
    // P56-T10..P66-T09: Excel 16 AutoFit / cell-width text measurement uses Calibri 11pt (-15px at
    // 96 DPI) itemized by Win32 Uniscribe `ScriptItemize` (with non-null zeroed `SCRIPT_CONTROL` /
    // `SCRIPT_STATE`), dispatched by `SCRIPT_ANALYSIS.eScript` (`0..=210`) into Office 16's
    // built-in fallback faces via `ScriptShape`/`ScriptPlace` + `GetTextExtentPoint32W`, falling
    // back to Calibri `.notdef` (`4px` per UTF-16 code unit) for unlinked scripts.
    let needs_itemize = text.bytes().any(|b| b >= 0x80);
    let wide: Vec<u16> = crate::formula::excel_formula_xll_calc::excel_str_to_utf16(text);
    if wide.len() > (i32::MAX as usize) {
        return None;
    }

    // SAFETY: `CreateCompatibleDC(0)`/`DeleteDC`, `CreateFontW`/`DeleteObject`, and `ScriptFreeCache`
    // are paired on every path under `GDI_MEASURE_LOCK`; `ScriptItemize`/`ScriptShape`/`ScriptPlace`/
    // `GetGlyphIndicesW` receive validly initialized non-null buffers with lengths checked against `i32::MAX`.
    unsafe {
        let hdc = CreateCompatibleDC(0);
        if hdc == 0 {
            return None;
        }
        let mut hfonts: [isize; 26] = [0; 26];
        let cal_face = ScriptFallbackFont::Calibri.face_utf16();
        hfonts[0] = CreateFontW(-15, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, cal_face.as_ptr());
        if hfonts[0] == 0 {
            DeleteDC(hdc);
            return None;
        }
        let old = SelectObject(hdc, hfonts[0]);
        let mut total_px: u32 = 0;
        let mut measure_ok = true;

        let ensure_font = |hfonts: &mut [isize; 26], font: ScriptFallbackFont| -> isize {
            let slot = font.slot();
            if hfonts[slot] == 0 {
                let face = font.face_utf16();
                let created = CreateFontW(-15, 0, 0, 0, 400, 0, 0, 0, 1, 0, 0, 0, 0, face.as_ptr());
                hfonts[slot] = if created != 0 { created } else { hfonts[0] };
            }
            hfonts[slot]
        };

        let measure_utf16_slice = |hdc: isize,
                                   hfonts: &mut [isize; 26],
                                   font: ScriptFallbackFont,
                                   slice: &[u16]|
         -> Option<u32> {
            if slice.is_empty() {
                return Some(0);
            }
            let hf = ensure_font(hfonts, font);
            SelectObject(hdc, hf);
            let mut sz = WinSize { cx: 0, cy: 0 };
            let ok = GetTextExtentPoint32W(hdc, slice.as_ptr(), slice.len() as i32, &mut sz);
            if ok != 0 && sz.cx >= 0 {
                Some(sz.cx as u32)
            } else {
                None
            }
        };

        let shape_utf16_slice = |hdc: isize,
                                 hfonts: &mut [isize; 26],
                                 font: ScriptFallbackFont,
                                 slice: &[u16],
                                 sa_in: WinScriptAnalysis|
         -> Option<u32> {
            if slice.is_empty() {
                return Some(0);
            }
            let hf = ensure_font(hfonts, font);
            SelectObject(hdc, hf);
            let mut sc: isize = 0;
            let sn = slice.len();
            let max_glyphs = sn.saturating_mul(3) / 2 + 16;
            if sn > (i32::MAX as usize) || max_glyphs > (i32::MAX as usize) {
                return None;
            }
            let mut glyphs = vec![0u16; max_glyphs];
            let mut log_clust = vec![0u16; sn];
            let mut sva = vec![0u16; max_glyphs];
            let mut num_glyphs: i32 = 0;
            let mut sa = sa_in;
            let hr = ScriptShape(
                hdc,
                &mut sc,
                slice.as_ptr(),
                sn as i32,
                max_glyphs as i32,
                &mut sa,
                glyphs.as_mut_ptr(),
                log_clust.as_mut_ptr(),
                sva.as_mut_ptr(),
                &mut num_glyphs,
            );
            if hr != 0 || num_glyphs < 0 || (num_glyphs as usize) > max_glyphs {
                ScriptFreeCache(&mut sc);
                return None;
            }
            let ng = num_glyphs as usize;
            let mut adv = vec![0i32; ng];
            let mut goff = vec![WinGOffset::default(); ng];
            let mut abc = WinAbc::default();
            let hr_place = ScriptPlace(
                hdc,
                &mut sc,
                glyphs.as_ptr(),
                num_glyphs,
                sva.as_ptr(),
                &mut sa,
                adv.as_mut_ptr(),
                goff.as_mut_ptr(),
                &mut abc,
            );
            ScriptFreeCache(&mut sc);
            if hr_place != 0 {
                return None;
            }
            let mut sum: i64 = 0;
            for &a in &adv {
                sum = sum.saturating_add(i64::from(a));
            }
            Some(sum.max(0).min(i64::from(u32::MAX)) as u32)
        };

        let calibri_has_bmp_glyph = |hdc: isize, cal_hf: isize, ch: char| -> bool {
            let cp = ch as u32;
            if cp > 0xFFFF {
                return false;
            }
            let unit = cp as u16;
            let mut glyph: u16 = 0xFFFF;
            SelectObject(hdc, cal_hf);
            let res = GetGlyphIndicesW(hdc, &unit, 1, &mut glyph, 1);
            res != u32::MAX && glyph != 0xFFFF
        };

        let measure_shape_or_gdi = |hdc: isize,
                                    hfonts: &mut [isize; 26],
                                    font: ScriptFallbackFont,
                                    slice: &[u16],
                                    sa: WinScriptAnalysis|
         -> Option<u32> {
            if let Some(px) = shape_utf16_slice(hdc, hfonts, font, slice, sa) {
                Some(px)
            } else {
                measure_utf16_slice(hdc, hfonts, font, slice)
            }
        };

        let has_lone_surrogate = {
            let mut found = false;
            let mut idx = 0usize;
            while idx < wide.len() {
                let u = wide[idx];
                if (0xD800..=0xDBFF).contains(&u) {
                    if idx + 1 < wide.len() && (0xDC00..=0xDFFF).contains(&wide[idx + 1]) {
                        idx += 2;
                    } else {
                        found = true;
                        break;
                    }
                } else if (0xDC00..=0xDFFF).contains(&u) {
                    found = true;
                    break;
                } else {
                    idx += 1;
                }
            }
            found
        };

        if !needs_itemize || has_lone_surrogate {
            if let Some(px) =
                measure_utf16_slice(hdc, &mut hfonts, ScriptFallbackFont::Calibri, &wide)
            {
                total_px = px;
            } else {
                measure_ok = false;
            }
        } else {
            let max_items = wide.len().saturating_add(1);
            let mut items = vec![WinScriptItem::default(); max_items.saturating_add(1)];
            let mut item_count: i32 = 0;
            let ctrl: u32 = 0;
            let state: u16 = 0;
            let hr = if max_items <= (i32::MAX as usize) {
                ScriptItemize(
                    wide.as_ptr(),
                    wide.len() as i32,
                    max_items as i32,
                    &ctrl,
                    &state,
                    items.as_mut_ptr(),
                    &mut item_count,
                )
            } else {
                -1
            };

            if hr == 0 && item_count > 0 && (item_count as usize) <= max_items {
                // Merge adjacent symbol/emoji (`eScript` 88/195) runs so sticky `Segoe UI Symbol`
                // runs across mixed symbol + emoji sequences match Excel 16 (`P66-T09`).
                let mut merged: Vec<(u16, WinScriptAnalysis, Vec<u16>)> =
                    Vec::with_capacity(item_count as usize);
                for idx in 0..(item_count as usize) {
                    let s = items[idx].i_char_pos.max(0) as usize;
                    let e = (items[idx + 1].i_char_pos.max(0) as usize).min(wide.len());
                    if s >= e {
                        continue;
                    }
                    let sa = items[idx].a;
                    let esc = sa.e_script_bits & 0x03FF;
                    let seg = &wide[s..e];
                    if let Some(last) = merged.last_mut() {
                        if matches!(last.0, 88 | 195) && matches!(esc, 88 | 195) {
                            last.0 = 88;
                            last.1 = sa;
                            last.2.extend_from_slice(seg);
                            continue;
                        }
                        // P74-T11: Merge adjacent Suzhou/Hangzhou tone mark items (`0x3020..=0x302F`,
                        // itemized as 17/22/19 by Uniscribe) into `esc == 17` (`Microsoft YaHei`) so
                        // `GetTextExtentPoint32W` matches Excel 16 (`u_3028_302f` = 136px -> `w=21`).
                        if matches!(last.0, 17 | 22)
                            && matches!(esc, 17 | 19 | 22)
                            && last.2.iter().all(|&u| (0x3020..=0x302F).contains(&u))
                            && seg.iter().all(|&u| (0x3020..=0x302F).contains(&u))
                        {
                            last.0 = 17;
                            last.2.extend_from_slice(seg);
                            continue;
                        }
                    }
                    merged.push((esc, sa, seg.to_vec()));
                }

                let mut prev_ended_in_sym = false;
                let mut prev_ended_in_msgothic = false;
                for (esc, sa, seg) in &merged {
                    let esc = *esc;
                    let sa = *sa;
                    let seg = seg.as_slice();
                    let cur_prev_sym = prev_ended_in_sym;
                    let cur_prev_msgothic = prev_ended_in_msgothic;
                    prev_ended_in_sym = false;
                    prev_ended_in_msgothic = false;
                    if esc == 6 {
                        // P70-T06: Fullwidth ASCII digits `U+FF10..=U+FF19` are itemized as
                        // `eScript == 6` by Uniscribe, but `Calibri` lacks those glyphs; Excel 16
                        // links them to `Microsoft YaHei` (`15px` vs Calibri `.notdef`), matching
                        // `AutoFit` (`20 * 15 = 300px`) and `B2[DBNum3][$-30411]` `w=54 -> #` /
                        // `w=55 -> text` (`380px`).
                        let mut p = 0usize;
                        while p < seg.len() {
                            let is_fw = (0xFF10..=0xFF19).contains(&seg[p]);
                            let mut q = p + 1;
                            while q < seg.len() && (0xFF10..=0xFF19).contains(&seg[q]) == is_fw {
                                q += 1;
                            }
                            let px_opt = if is_fw {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::MicrosoftYaHei,
                                    &seg[p..q],
                                )
                            } else {
                                measure_shape_or_gdi(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::Calibri,
                                    &seg[p..q],
                                    sa,
                                )
                            };
                            if let Some(px) = px_opt {
                                total_px = total_px.saturating_add(px);
                            } else {
                                measure_ok = false;
                                break;
                            }
                            p = q;
                        }
                        if !measure_ok {
                            break;
                        }
                    } else if matches!(
                        esc,
                        1 | 2 | 3 | 4 | 7 | 8 | 9 | 11 | 24 | 25 | 26 | 27 | 28 | 87 | 96
                    ) {
                        if let Some(px) = measure_shape_or_gdi(
                            hdc,
                            &mut hfonts,
                            ScriptFallbackFont::Calibri,
                            seg,
                            sa,
                        ) {
                            total_px = total_px.saturating_add(px);
                        } else {
                            measure_ok = false;
                            break;
                        }
                    } else if esc == 30 {
                        // Syriac (`0x0700..=0x074F`, Complex Script): Excel 16 renders glyphs and
                        // intra-run spaces in `Segoe UI Historic` via GDI shaping.
                        if let Some(px) = measure_utf16_slice(
                            hdc,
                            &mut hfonts,
                            ScriptFallbackFont::SegoeUiHistoric,
                            seg,
                        ) {
                            total_px = total_px.saturating_add(px);
                        } else {
                            measure_ok = false;
                            break;
                        }
                    } else if esc == 73 {
                        // P67-T07: Per-subrun classification inside Uniscribe `SCRIPT_DIACRITIC`
                        // (`eScript == 73`): spaces -> `Calibri`, Vedic Extensions `0x1CD0..=0x1CFF`
                        // -> `Nirmala UI`, Combining Half Marks `0xFE20..=0xFE2F` -> `0px`, and
                        // Latin NFD diacritics (Vietnamese `Thứ`, `Tháng`, `Mười`) -> `Calibri`.
                        let mut run_mode: Option<RunMeasureMode> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_73 = |hdc: isize,
                                        hfonts: &mut [isize; 26],
                                        mode: RunMeasureMode,
                                        buf: &[u16],
                                        total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            match mode {
                                RunMeasureMode::ZeroPx => true,
                                RunMeasureMode::Notdef4Px => {
                                    *total_px = total_px
                                        .saturating_add((buf.len() as u32).saturating_mul(4));
                                    true
                                }
                                RunMeasureMode::Font(f) => {
                                    let px_opt = if buf.iter().all(|&u| u == b' ' as u16) {
                                        measure_utf16_slice(hdc, hfonts, f, buf)
                                    } else {
                                        measure_shape_or_gdi(hdc, hfonts, f, buf, sa)
                                    };
                                    if let Some(px) = px_opt {
                                        *total_px = total_px.saturating_add(px);
                                        true
                                    } else {
                                        false
                                    }
                                }
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cm = if ch == ' ' {
                                RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                            } else if (0x1CD0..=0x1CFF).contains(&cp) {
                                RunMeasureMode::Font(ScriptFallbackFont::NirmalaUi)
                            } else if (0xFE20..=0xFE2F).contains(&cp) {
                                RunMeasureMode::ZeroPx
                            } else {
                                RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                            };
                            if let Some(prev_m) = run_mode {
                                if prev_m != cm {
                                    if !flush_73(hdc, &mut hfonts, prev_m, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            run_mode = Some(cm);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_m) = run_mode {
                            if !flush_73(hdc, &mut hfonts, last_m, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if esc == 89 {
                        // Glagolitic (`0x2C00..=0x2C5F`): GDI `Calibri` fallback metrics.
                        if let Some(px) =
                            measure_utf16_slice(hdc, &mut hfonts, ScriptFallbackFont::Calibri, seg)
                        {
                            total_px = total_px.saturating_add(px);
                        } else {
                            measure_ok = false;
                            break;
                        }
                    } else if esc == 138 {
                        // P67-T07: Per-subrun Meetei Mayek (`0xABC0..=0xABFF` -> `Nirmala UI`),
                        // Meetei Mayek Extensions (`0xAAE0..=0xAAFF` -> `0px`), and spaces -> `Calibri`.
                        let mut run_mode: Option<RunMeasureMode> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_138 = |hdc: isize,
                                         hfonts: &mut [isize; 26],
                                         mode: RunMeasureMode,
                                         buf: &[u16],
                                         total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            match mode {
                                RunMeasureMode::ZeroPx => true,
                                RunMeasureMode::Notdef4Px => {
                                    *total_px = total_px
                                        .saturating_add((buf.len() as u32).saturating_mul(4));
                                    true
                                }
                                RunMeasureMode::Font(f) => {
                                    let px_opt = if f == ScriptFallbackFont::Calibri {
                                        measure_utf16_slice(hdc, hfonts, f, buf)
                                    } else {
                                        measure_shape_or_gdi(hdc, hfonts, f, buf, sa)
                                    };
                                    if let Some(px) = px_opt {
                                        *total_px = total_px.saturating_add(px);
                                        true
                                    } else {
                                        false
                                    }
                                }
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cm = if ch == ' ' {
                                RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                            } else if (0xAAE0..=0xAAFF).contains(&cp) {
                                RunMeasureMode::ZeroPx
                            } else {
                                RunMeasureMode::Font(ScriptFallbackFont::NirmalaUi)
                            };
                            if let Some(prev_m) = run_mode {
                                if prev_m != cm {
                                    if !flush_138(hdc, &mut hfonts, prev_m, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            run_mode = Some(cm);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_m) = run_mode {
                            if !flush_138(hdc, &mut hfonts, last_m, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if esc == 5 || esc == 88 || esc == 195 {
                        let mut run_mode: Option<RunMeasureMode> = None;
                        let mut last_non_math_fallback: Option<ScriptFallbackFont> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_run = |hdc: isize,
                                         hfonts: &mut [isize; 26],
                                         mode: RunMeasureMode,
                                         buf: &[u16],
                                         total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            match mode {
                                RunMeasureMode::ZeroPx => true,
                                RunMeasureMode::Notdef4Px => {
                                    *total_px = total_px
                                        .saturating_add((buf.len() as u32).saturating_mul(4));
                                    true
                                }
                                RunMeasureMode::Font(f) => {
                                    if let Some(px) = measure_utf16_slice(hdc, hfonts, f, buf) {
                                        *total_px = total_px.saturating_add(px);
                                        true
                                    } else {
                                        false
                                    }
                                }
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cm = if esc == 5 {
                                if (0x2DE0..=0x2DFF).contains(&cp) {
                                    RunMeasureMode::ZeroPx
                                } else if (0xA830..=0xA83F).contains(&cp) || cp > 0xFFFF {
                                    RunMeasureMode::Notdef4Px
                                } else if (0x1CD0..=0x1CFF).contains(&cp) {
                                    RunMeasureMode::Font(ScriptFallbackFont::NirmalaUi)
                                } else if ch == ' '
                                    || ch.is_ascii()
                                    || calibri_has_bmp_glyph(hdc, hfonts[0], ch)
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                } else if (0x2150..=0x218F).contains(&cp) {
                                    // P68-T06, P69-T06 & P70-T06: Number Forms (`0x2150..=0x218F`)
                                    // fall back to `Malgun Gothic` (`0x2160..=0x217F`), then for
                                    // `0x2180..=0x218F`: `Microsoft YaHei` (`0x2180..=0x2188`) ->
                                    // `Yu Gothic` (`0x2189`, 15px) -> `.notdef` 4px (`0x218A..=0x218B`);
                                    // `0x2150..=0x215F` fall back to `Tahoma`.
                                    let malgun_hf =
                                        ensure_font(&mut hfonts, ScriptFallbackFont::MalgunGothic);
                                    if calibri_has_bmp_glyph(hdc, malgun_hf, ch) {
                                        RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                                    } else if cp >= 0x2180 {
                                        let yh_hf = ensure_font(
                                            &mut hfonts,
                                            ScriptFallbackFont::MicrosoftYaHei,
                                        );
                                        if calibri_has_bmp_glyph(hdc, yh_hf, ch) {
                                            RunMeasureMode::Font(ScriptFallbackFont::MicrosoftYaHei)
                                        } else {
                                            let yg_hf = ensure_font(
                                                &mut hfonts,
                                                ScriptFallbackFont::YuGothic,
                                            );
                                            if calibri_has_bmp_glyph(hdc, yg_hf, ch) {
                                                RunMeasureMode::Font(ScriptFallbackFont::YuGothic)
                                            } else {
                                                RunMeasureMode::Notdef4Px
                                            }
                                        }
                                    } else {
                                        RunMeasureMode::Font(ScriptFallbackFont::Tahoma)
                                    }
                                } else if (0xFB00..=0xFB4F).contains(&cp) {
                                    RunMeasureMode::Font(ScriptFallbackFont::Ebrima)
                                } else if matches!(cp, 0x2B58..=0x2BFF | 0x2E00..=0x2E7F) {
                                    let sym_hf =
                                        ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiSymbol);
                                    if calibri_has_bmp_glyph(hdc, sym_hf, ch) {
                                        RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                    } else if (0x2B74..=0x2B75).contains(&cp) {
                                        RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                    } else {
                                        RunMeasureMode::Notdef4Px
                                    }
                                } else {
                                    RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                }
                            } else if ch == ' '
                                || ch.is_ascii()
                                || calibri_has_bmp_glyph(hdc, hfonts[0], ch)
                            {
                                RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                            } else if matches!(
                                cp,
                                0x2057
                                    | 0x2100..=0x214F
                                    | 0x2190..=0x21FF
                                    | 0x2200..=0x22FF
                                    | 0x27C0..=0x27FF
                                    | 0x2900..=0x2AFF
                            ) {
                                RunMeasureMode::Font(ScriptFallbackFont::CambriaMath)
                            } else if (0x2047..=0x2049).contains(&cp) {
                                // P75-T06: Double exclamation/question punctuation (`U+2047..=U+2049`)
                                // links to `Malgun Gothic` (14/11/11px, matching `u_2044_204b` = 66px
                                // + '0' -> `w=11.0`), unless already in an active `Segoe UI Emoji` run.
                                if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji))
                                    && calibri_has_bmp_glyph(
                                        hdc,
                                        ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiEmoji),
                                        ch,
                                    )
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji)
                                } else {
                                    RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                                }
                            } else if is_office16_emoji_presentation(cp) {
                                // P76-T06: General Uniscribe font-link stickiness (replaces the
                                // `cp == 0x2B50`-only special case): keep `Segoe UI Symbol` across
                                // emoji-presentation symbols when preceded by `Segoe UI Symbol` or
                                // when `Cambria Math` is the only intervening fallback (cleared by
                                // `Calibri`, e.g. `U+2192` or `' '`, or `Segoe UI Emoji`).
                                if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol))
                                    || (last_non_math_fallback
                                        == Some(ScriptFallbackFont::SegoeUiSymbol)
                                        && run_mode
                                            == Some(RunMeasureMode::Font(
                                                ScriptFallbackFont::CambriaMath,
                                            )))
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                } else if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::CambriaMath))
                                    && (0x2300..=0x23FF).contains(&cp)
                                    && calibri_has_bmp_glyph(
                                        hdc,
                                        ensure_font(&mut hfonts, ScriptFallbackFont::CambriaMath),
                                        ch,
                                    )
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::CambriaMath)
                                } else {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji)
                                }
                            } else if (0x2300..=0x23FF).contains(&cp) {
                                // P73-T09 & P65-T11: Miscellaneous Technical (`U+2300..=U+23FF`):
                                // preserve active `Segoe UI Emoji` run when covered (e.g.
                                // `p64_misctech_0sp` starting at `U+231A` -> 188px / `w=28`),
                                // otherwise try `Cambria Math`, then `Segoe UI Symbol`, then
                                // `Calibri` `.notdef` (8px).
                                let emoji_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiEmoji);
                                if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji))
                                    && calibri_has_bmp_glyph(hdc, emoji_hf, ch)
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji)
                                } else {
                                    let cm_hf =
                                        ensure_font(&mut hfonts, ScriptFallbackFont::CambriaMath);
                                    if calibri_has_bmp_glyph(hdc, cm_hf, ch) {
                                        RunMeasureMode::Font(ScriptFallbackFont::CambriaMath)
                                    } else {
                                        let sym_hf = ensure_font(
                                            &mut hfonts,
                                            ScriptFallbackFont::SegoeUiSymbol,
                                        );
                                        if calibri_has_bmp_glyph(hdc, sym_hf, ch) {
                                            RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                        } else {
                                            RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                        }
                                    }
                                }
                            } else if (0x2580..=0x25FF).contains(&cp) {
                                // P71-T03: Uniscribe fallback stickiness in `esc == 88 | 195`:
                                // once a `Segoe UI Symbol` run is active, later `0x2580..=0x25FF`
                                // code points (e.g. `U+25B2`, `U+25C4`) stay in `Segoe UI Symbol`
                                // instead of switching mid-run to `Arial`.
                                if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol))
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                } else {
                                    let arial_hf =
                                        ensure_font(&mut hfonts, ScriptFallbackFont::Arial);
                                    if calibri_has_bmp_glyph(hdc, arial_hf, ch) {
                                        RunMeasureMode::Font(ScriptFallbackFont::Arial)
                                    } else {
                                        RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                    }
                                }
                            } else if (0x256C..=0x257F).contains(&cp) {
                                // P73-T09: Box-drawing corners/diagonals (`U+256C..=U+257F`)
                                // render in `Segoe UI Symbol` (85px for `256C..2573`), matching Excel.
                                RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                            } else if cp == 0x2027 {
                                // P74-T11: Hyphenation point (`U+2027`) renders in `MS Gothic`
                                // (8px, matching `u_2020_2027` = 56px + '0' = 63px -> `w=9`).
                                RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                            } else if (0x2035..=0x2037).contains(&cp) {
                                // P74-T11: Reversed primes (`U+2035..=U+2037`) link to `MS Gothic`
                                // (8px each, matching `u_2030_2037` = 82px -> `w=13`).
                                RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                            } else if cp == 0x203B {
                                // P74-T11: Reference mark (`U+203B`) links to `Malgun Gothic`
                                // (12px, matching `u_2038_203f` = 62px -> `w=10`).
                                RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                            } else if (0x2474..=0x24E9).contains(&cp) {
                                // P72-T01, P73-T09, P74-T11 & P65-T11: Enclosed Alphanumerics
                                // (`U+2474..=U+24E9`): sticky `Segoe UI Symbol` when already in a
                                // `Segoe UI Symbol` run and covered (`⭠⑴⒈Ⓐⓐ` -> 13px each); sticky
                                // `Malgun Gothic` for `U+24D0..=U+24E9` immediately following a
                                // `Malgun Gothic` run (`U+2474`+`U+24D0` -> 15+15px); otherwise
                                // `U+2474..=U+2482` -> `Malgun Gothic` (15px),
                                // `U+24B6..=U+24CF` -> `Segoe UI Symbol` (13px),
                                // `U+2483..=U+24B5` & `U+24D0..=U+24E9` -> `MS Gothic` (16px).
                                let sym_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiSymbol);
                                let malgun_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::MalgunGothic);
                                if cur_prev_sym && calibri_has_bmp_glyph(hdc, sym_hf, ch) {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                } else if cp <= 0x2482 {
                                    RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                                } else if (0x24B6..=0x24CF).contains(&cp) {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                } else if run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic))
                                    && calibri_has_bmp_glyph(hdc, malgun_hf, ch)
                                {
                                    RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                                } else {
                                    let msg_hf =
                                        ensure_font(&mut hfonts, ScriptFallbackFont::MsGothic);
                                    if calibri_has_bmp_glyph(hdc, msg_hf, ch) {
                                        RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                                    } else {
                                        RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                    }
                                }
                            } else if matches!(cp, 0x2B58..=0x2BFF | 0x2E00..=0x2E7F) {
                                // P73-T09: Supplemental/Misc Symbols & Punctuation:
                                // `Segoe UI Symbol` if covered; `Calibri` `.notdef` (8px) for
                                // `0x2B74..=0x2B75`; else `Notdef4Px` (4px).
                                let sym_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiSymbol);
                                if calibri_has_bmp_glyph(hdc, sym_hf, ch) {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                } else if (0x2B74..=0x2B75).contains(&cp) {
                                    RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                } else {
                                    RunMeasureMode::Notdef4Px
                                }
                            } else if matches!(cp, 0x3010..=0x3017 | 0x3030..=0x3037) {
                                // P73-T09: CJK brackets/marks (`0x3010..=0x3017`, `0x3030..=0x3037`)
                                // render in `MS Gothic` (16px/char).
                                RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                            } else if matches!(cp, 0x3020..=0x3027 | 0x3038..=0x303F) {
                                // P73-T09: Suzhou/Hangzhou numerals & CJK marks render in
                                // `Microsoft YaHei` (15px/char).
                                RunMeasureMode::Font(ScriptFallbackFont::MicrosoftYaHei)
                            } else if (0xFE50..=0xFE6F).contains(&cp) {
                                // P73-T09: Small Form Variants -> `Microsoft YaHei` if covered,
                                // else `Calibri` `.notdef` (8px).
                                let yh_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::MicrosoftYaHei);
                                if calibri_has_bmp_glyph(hdc, yh_hf, ch) {
                                    RunMeasureMode::Font(ScriptFallbackFont::MicrosoftYaHei)
                                } else {
                                    RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                                }
                            } else if (0xFFE0..=0xFFE7).contains(&cp) {
                                // P73-T09: Fullwidth symbols -> `MS Gothic` if covered,
                                // else `Notdef4Px` (4px).
                                let msg_hf = ensure_font(&mut hfonts, ScriptFallbackFont::MsGothic);
                                if calibri_has_bmp_glyph(hdc, msg_hf, ch) {
                                    RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                                } else {
                                    RunMeasureMode::Notdef4Px
                                }
                            } else if matches!(
                                cp,
                                0x2500..=0x256B
                                    | 0x1F100..=0x1F1FF
                                    | 0x3000..=0x300F
                                    | 0x3018..=0x301F
                                    | 0x3200..=0x32FF
                            ) {
                                RunMeasureMode::Font(ScriptFallbackFont::MalgunGothic)
                            } else if (0x1F200..=0x1F2FF).contains(&cp) {
                                RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                            } else if matches!(cp, 0x1F700..=0x1F8FF | 0x1FA00..=0x1FBFF) {
                                RunMeasureMode::Notdef4Px
                            } else if run_mode
                                == Some(RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji))
                            {
                                // P69-T06: Bidirectional Uniscribe fallback stickiness in `esc == 88 | 195`:
                                // an active `Segoe UI Emoji` run stays in `Segoe UI Emoji` across
                                // subsequent BMP symbols (`U+2600`..`U+26FF`, etc.) whenever
                                // `Segoe UI Emoji` has a glyph, falling back to `Segoe UI Symbol`
                                // when it does not (`★`/`☆`).
                                let emoji_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::SegoeUiEmoji);
                                if calibri_has_bmp_glyph(hdc, emoji_hf, ch) {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiEmoji)
                                } else {
                                    RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                                }
                            } else {
                                RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol)
                            };
                            if let Some(prev_m) = run_mode {
                                if prev_m != cm {
                                    if !flush_run(hdc, &mut hfonts, prev_m, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            if cm == RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol) {
                                last_non_math_fallback = Some(ScriptFallbackFont::SegoeUiSymbol);
                            } else if cm != RunMeasureMode::Font(ScriptFallbackFont::CambriaMath) {
                                last_non_math_fallback = None;
                            }
                            run_mode = Some(cm);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_m) = run_mode {
                            prev_ended_in_sym =
                                last_m == RunMeasureMode::Font(ScriptFallbackFont::SegoeUiSymbol);
                            if !flush_run(hdc, &mut hfonts, last_m, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if esc == 12 {
                        // P67-T07 & P68-T06: Per-subrun SMP fallback (`Segoe UI Historic` for
                        // Carian, Ugaritic, Old Persian, Cypriot, and Cuneiform; `SimSun-ExtB`
                        // for CJK Ext B..F; `Calibri` for spaces and other unlinked SMP symbols).
                        let mut run_font: Option<ScriptFallbackFont> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_12 = |hdc: isize,
                                        hfonts: &mut [isize; 26],
                                        font: ScriptFallbackFont,
                                        buf: &[u16],
                                        total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            let px_opt = if font == ScriptFallbackFont::SimSunExtB
                                || buf.iter().all(|&u| u == b' ' as u16)
                            {
                                measure_utf16_slice(hdc, hfonts, font, buf)
                            } else {
                                measure_shape_or_gdi(hdc, hfonts, font, buf, sa)
                            };
                            if let Some(px) = px_opt {
                                *total_px = total_px.saturating_add(px);
                                true
                            } else {
                                false
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cf = if ch == ' ' {
                                ScriptFallbackFont::Calibri
                            } else if matches!(
                                cp,
                                0x102A0..=0x102DF
                                    | 0x10380..=0x103DF
                                    | 0x10800..=0x1083F
                                    | 0x12000..=0x1254F
                            ) {
                                ScriptFallbackFont::SegoeUiHistoric
                            } else if (0x20000..=0x2FA1F).contains(&cp) {
                                ScriptFallbackFont::SimSunExtB
                            } else {
                                ScriptFallbackFont::Calibri
                            };
                            if let Some(prev_f) = run_font {
                                if prev_f != cf {
                                    if !flush_12(hdc, &mut hfonts, prev_f, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            run_font = Some(cf);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_f) = run_font {
                            if !flush_12(hdc, &mut hfonts, last_f, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if esc == 14 {
                        // P67-T07 & P68-T06: Per-subrun classification inside Japanese Kana
                        // (`eScript == 14`): spaces -> `Calibri`, SMP Kana Supplement (`> 0xFFFF`)
                        // -> `4px` `.notdef`, combining voiced marks (`U+3099`/`U+309A`) and
                        // halfwidth/CJK-compat/Kana-phonetic -> sticky `MS Gothic` for the
                        // remainder of the subrun, BMP Kana -> `Microsoft YaHei`.
                        let mut run_mode: Option<RunMeasureMode> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_14 = |hdc: isize,
                                        hfonts: &mut [isize; 26],
                                        mode: RunMeasureMode,
                                        buf: &[u16],
                                        total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            match mode {
                                RunMeasureMode::ZeroPx => true,
                                RunMeasureMode::Notdef4Px => {
                                    *total_px = total_px
                                        .saturating_add((buf.len() as u32).saturating_mul(4));
                                    true
                                }
                                RunMeasureMode::Font(f) => {
                                    if let Some(px) = measure_utf16_slice(hdc, hfonts, f, buf) {
                                        *total_px = total_px.saturating_add(px);
                                        true
                                    } else {
                                        false
                                    }
                                }
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cm = if ch == ' ' {
                                RunMeasureMode::Font(ScriptFallbackFont::Calibri)
                            } else if cp > 0xFFFF {
                                RunMeasureMode::Notdef4Px
                            } else if matches!(
                                cp,
                                0x3030..=0x3037
                                    | 0x3099..=0x309A
                                    | 0x30A0
                                    | 0x30F8..=0x30FF
                                    | 0x31F0..=0x31FF
                                    | 0x3300..=0x33FF
                                    | 0xFF60..=0xFF9F
                            ) || cur_prev_msgothic
                                || run_mode
                                    == Some(RunMeasureMode::Font(ScriptFallbackFont::MsGothic))
                            {
                                RunMeasureMode::Font(ScriptFallbackFont::MsGothic)
                            } else {
                                RunMeasureMode::Font(ScriptFallbackFont::MicrosoftYaHei)
                            };
                            if let Some(prev_m) = run_mode {
                                if prev_m != cm {
                                    if !flush_14(hdc, &mut hfonts, prev_m, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            run_mode = Some(cm);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_m) = run_mode {
                            prev_ended_in_msgothic =
                                last_m == RunMeasureMode::Font(ScriptFallbackFont::MsGothic);
                            if !flush_14(hdc, &mut hfonts, last_m, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if esc == 68 {
                        // P67-T07 & P68-T06: Cherokee (`0x13A0..=0x13FF` -> `Gadugi`) vs Cherokee
                        // Supplement (`0xAB70..=0xABBF` -> sticky `Gadugi` if preceded by Cherokee
                        // inside the same item, else `Calibri`) and spaces -> `Calibri`.
                        let mut run_font: Option<ScriptFallbackFont> = None;
                        let mut run_buf: Vec<u16> = Vec::with_capacity(seg.len());
                        let mut enc = [0u16; 2];
                        let flush_68 = |hdc: isize,
                                        hfonts: &mut [isize; 26],
                                        font: ScriptFallbackFont,
                                        buf: &[u16],
                                        total_px: &mut u32|
                         -> bool {
                            if buf.is_empty() {
                                return true;
                            }
                            let px_opt = if font == ScriptFallbackFont::Calibri {
                                measure_utf16_slice(hdc, hfonts, font, buf)
                            } else {
                                measure_shape_or_gdi(hdc, hfonts, font, buf, sa)
                            };
                            if let Some(px) = px_opt {
                                *total_px = total_px.saturating_add(px);
                                true
                            } else {
                                false
                            }
                        };
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            let cp = ch as u32;
                            let cf = if ch == ' ' {
                                ScriptFallbackFont::Calibri
                            } else if (0xAB70..=0xABBF).contains(&cp) {
                                if run_font == Some(ScriptFallbackFont::Gadugi) {
                                    ScriptFallbackFont::Gadugi
                                } else {
                                    ScriptFallbackFont::Calibri
                                }
                            } else {
                                ScriptFallbackFont::Gadugi
                            };
                            if let Some(prev_f) = run_font {
                                if prev_f != cf {
                                    if !flush_68(hdc, &mut hfonts, prev_f, &run_buf, &mut total_px)
                                    {
                                        measure_ok = false;
                                        break;
                                    }
                                    run_buf.clear();
                                }
                            }
                            run_font = Some(cf);
                            run_buf.extend_from_slice(ch.encode_utf16(&mut enc));
                        }
                        if !measure_ok {
                            break;
                        }
                        if let Some(last_f) = run_font {
                            if !flush_68(hdc, &mut hfonts, last_f, &run_buf, &mut total_px) {
                                measure_ok = false;
                                break;
                            }
                        }
                    } else if matches!(esc, 17 | 22) {
                        let has_malgun = char::decode_utf16(seg.iter().copied())
                            .flatten()
                            .any(|c| matches!(c as u32, 0x3000..=0x300F | 0x3018..=0x301F | 0x3200..=0x32FF));
                        let has_smp = char::decode_utf16(seg.iter().copied())
                            .flatten()
                            .any(|c| (c as u32) > 0xFFFF);
                        let mut p = 0usize;
                        let mut cur_f: Option<ScriptFallbackFont> = if cur_prev_msgothic {
                            Some(ScriptFallbackFont::MsGothic)
                        } else {
                            None
                        };
                        while p < seg.len() {
                            let is_sp = seg[p] == b' ' as u16;
                            let mut q = p + 1;
                            while q < seg.len() && (seg[q] == b' ' as u16) == is_sp {
                                q += 1;
                            }
                            let px_opt = if is_sp {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::Calibri,
                                    &seg[p..q],
                                )
                            } else if has_malgun {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::MalgunGothic,
                                    &seg[p..q],
                                )
                            } else if esc == 17
                                && seg[p..q].iter().all(|&u| (0x3020..=0x302F).contains(&u))
                            {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::MicrosoftYaHei,
                                    &seg[p..q],
                                )
                            } else if has_smp {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::SimSunExtB,
                                    &seg[p..q],
                                )
                            } else {
                                // P73-T09 & P64-T09: Real Windows Uniscribe CJK fallback chain
                                // (`MalgunGothic -> MsGothic -> MicrosoftYaHei -> Calibri .notdef`,
                                // sticky on `MsGothic`; `esc == 17` (`3038..303B`) resets to
                                // `MicrosoftYaHei` first, matching `3010..3017` cw=17.57,
                                // `3012,10..17` cw=19.86, `3020..3027` cw=18.86, `3030..3037`
                                // cw=19.86, `3038..303F` cw=18.71, `fe51..fe58` cw=17.71,
                                // `fe61..fe68` cw=17.71, `ffe0..ffe7` cw=18.14, `p64_ffe` cw=22.43,
                                // `ffe7*8` cw=10.43).
                                let mut acc = 0u32;
                                let mut ok = true;
                                for ch in char::decode_utf16(seg[p..q].iter().copied()).flatten() {
                                    let cp = ch as u32;
                                    let order: &[ScriptFallbackFont] = if esc == 17 {
                                        &[
                                            ScriptFallbackFont::MicrosoftYaHei,
                                            ScriptFallbackFont::MalgunGothic,
                                            ScriptFallbackFont::MsGothic,
                                        ]
                                    } else if cur_f == Some(ScriptFallbackFont::MsGothic) {
                                        &[
                                            ScriptFallbackFont::MsGothic,
                                            ScriptFallbackFont::MalgunGothic,
                                            ScriptFallbackFont::MicrosoftYaHei,
                                        ]
                                    } else if matches!(
                                        cp,
                                        0x3020..=0x302F | 0x3038..=0x303F | 0xFE50..=0xFE6F
                                    ) {
                                        &[
                                            ScriptFallbackFont::MicrosoftYaHei,
                                            ScriptFallbackFont::MsGothic,
                                            ScriptFallbackFont::MalgunGothic,
                                        ]
                                    } else {
                                        &[
                                            ScriptFallbackFont::MalgunGothic,
                                            ScriptFallbackFont::MsGothic,
                                            ScriptFallbackFont::MicrosoftYaHei,
                                        ]
                                    };
                                    let picked = order.iter().copied().find(|&f| {
                                        let hf = ensure_font(&mut hfonts, f);
                                        calibri_has_bmp_glyph(hdc, hf, ch)
                                    });
                                    let f = picked.unwrap_or(if (0xFE50..=0xFE6F).contains(&cp) {
                                        ScriptFallbackFont::MicrosoftYaHei
                                    } else {
                                        ScriptFallbackFont::Calibri
                                    });
                                    if picked.is_some() {
                                        cur_f = Some(f);
                                    }
                                    let mut enc = [0u16; 2];
                                    let u16s = ch.encode_utf16(&mut enc);
                                    if let Some(g) = measure_utf16_slice(hdc, &mut hfonts, f, u16s)
                                    {
                                        acc = acc.saturating_add(g);
                                    } else {
                                        ok = false;
                                        break;
                                    }
                                }
                                ok.then_some(acc)
                            };
                            if let Some(px) = px_opt {
                                total_px = total_px.saturating_add(px);
                            } else {
                                measure_ok = false;
                                break;
                            }
                            p = q;
                        }
                        prev_ended_in_msgothic = cur_f == Some(ScriptFallbackFont::MsGothic);
                        if !measure_ok {
                            break;
                        }
                    } else if esc == 60 {
                        let mut p = 0usize;
                        while p < seg.len() {
                            let is_sp = seg[p] == b' ' as u16;
                            let mut q = p + 1;
                            while q < seg.len() && (seg[q] == b' ' as u16) == is_sp {
                                q += 1;
                            }
                            let part = &seg[p..q];
                            let has_myan_extb = char::decode_utf16(part.iter().copied())
                                .flatten()
                                .any(|c| (0xA9E0..=0xA9FF).contains(&(c as u32)));
                            let px_opt = if is_sp || has_myan_extb {
                                measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::Calibri,
                                    part,
                                )
                            } else {
                                measure_shape_or_gdi(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::MyanmarText,
                                    part,
                                    sa,
                                )
                            };
                            if let Some(px) = px_opt {
                                total_px = total_px.saturating_add(px);
                            } else {
                                measure_ok = false;
                                break;
                            }
                            p = q;
                        }
                        if !measure_ok {
                            break;
                        }
                    } else if esc == 20 {
                        // P75-T06: Bopomofo Extended (`0x31B8..=0x31BF`) has no glyph in
                        // `Microsoft YaHei`; measure uncovered BMP chars as `4px` `.notdef`
                        // (`u_31b8_31bf` = 32px + '0' -> `w=8.0` default).
                        for ch in char::decode_utf16(seg.iter().copied()).flatten() {
                            if ch == ' ' {
                                if let Some(px) = measure_utf16_slice(
                                    hdc,
                                    &mut hfonts,
                                    ScriptFallbackFont::Calibri,
                                    &[b' ' as u16],
                                ) {
                                    total_px = total_px.saturating_add(px);
                                }
                            } else {
                                let yh_hf =
                                    ensure_font(&mut hfonts, ScriptFallbackFont::MicrosoftYaHei);
                                if calibri_has_bmp_glyph(hdc, yh_hf, ch) {
                                    let mut enc = [0u16; 2];
                                    let u16s = ch.encode_utf16(&mut enc);
                                    if let Some(px) = measure_utf16_slice(
                                        hdc,
                                        &mut hfonts,
                                        ScriptFallbackFont::MicrosoftYaHei,
                                        u16s,
                                    ) {
                                        total_px = total_px.saturating_add(px);
                                    }
                                } else {
                                    total_px = total_px.saturating_add(4);
                                }
                            }
                        }
                    } else if let Some(font) = ScriptFallbackFont::from_escript(esc) {
                        let has_cs_space_range =
                            char::decode_utf16(seg.iter().copied()).flatten().any(|c| {
                                matches!(
                                    c as u32,
                                    0x0780..=0x07BF
                                        | 0x0900..=0x0DFF
                                        | 0x1780..=0x17FF
                                        | 0x1800..=0x18AF
                                )
                            });
                        let sp_font = if matches!(esc, 31 | 32) {
                            ScriptFallbackFont::LeelawadeeUi
                        } else if has_cs_space_range {
                            font
                        } else {
                            ScriptFallbackFont::Calibri
                        };
                        let mut p = 0usize;
                        while p < seg.len() {
                            let is_sp = seg[p] == b' ' as u16;
                            let mut q = p + 1;
                            while q < seg.len() && (seg[q] == b' ' as u16) == is_sp {
                                q += 1;
                            }
                            let px_opt = if is_sp {
                                measure_utf16_slice(hdc, &mut hfonts, sp_font, &seg[p..q])
                            } else {
                                measure_shape_or_gdi(hdc, &mut hfonts, font, &seg[p..q], sa)
                            };
                            if let Some(px) = px_opt {
                                total_px = total_px.saturating_add(px);
                            } else {
                                measure_ok = false;
                                break;
                            }
                            p = q;
                        }
                        if !measure_ok {
                            break;
                        }
                    } else {
                        // Unmapped Office 16 eScript: BMP zero-width marks (e.g. Meetei Mayek
                        // Extensions `U+AAE0..=U+AAFF`) contribute `0px`; all other unlinked
                        // scripts measure at Calibri's `4px` `.notdef` width per UTF-16 code unit,
                        // with `4px` spaces for Kayah Li (`eScript == 116`) and `3px` otherwise.
                        let mut p = 0usize;
                        while p < seg.len() {
                            let is_sp = seg[p] == b' ' as u16;
                            let mut q = p + 1;
                            while q < seg.len() && (seg[q] == b' ' as u16) == is_sp {
                                q += 1;
                            }
                            let part = &seg[p..q];
                            if is_sp {
                                let sp_w: u32 = if esc == 116 { 4 } else { 3 };
                                total_px = total_px
                                    .saturating_add((part.len() as u32).saturating_mul(sp_w));
                            } else {
                                let all_bmp = char::decode_utf16(part.iter().copied())
                                    .all(|r| r.is_ok_and(|c| (c as u32) <= 0xFFFF));
                                let cal_zero = all_bmp
                                    && measure_utf16_slice(
                                        hdc,
                                        &mut hfonts,
                                        ScriptFallbackFont::Calibri,
                                        part,
                                    ) == Some(0);
                                if !cal_zero {
                                    let nd_w: u32 = if esc == 0
                                        && (part.iter().all(|&u| (0x2B74..=0x2B75).contains(&u))
                                            || part.iter().all(|&u| (0x3097..=0x3098).contains(&u))
                                            || part.iter().all(|&u| (0xFB00..=0xFB4F).contains(&u)))
                                    {
                                        8
                                    } else if esc == 0
                                        && part.iter().all(|&u| (0xFE50..=0xFE6F).contains(&u))
                                    {
                                        10
                                    } else {
                                        4
                                    };
                                    total_px = total_px
                                        .saturating_add((part.len() as u32).saturating_mul(nd_w));
                                }
                            }
                            p = q;
                        }
                    }
                }
            } else if let Some(px) =
                measure_utf16_slice(hdc, &mut hfonts, ScriptFallbackFont::Calibri, &wide)
            {
                total_px = px;
            } else {
                measure_ok = false;
            }
        }
        SelectObject(hdc, old);
        for (idx, &hf) in hfonts.iter().enumerate() {
            if hf != 0 && (idx == 0 || hf != hfonts[0]) {
                DeleteObject(hf);
            }
        }
        DeleteDC(hdc);
        if measure_ok {
            Some(total_px)
        } else {
            None
        }
    }
}

#[cfg(windows)]
pub(crate) fn compare_sheet_names_excel(a: &str, b: &str) -> std::cmp::Ordering {
    compare_text_excel(a, b, false)
}

/// The order of two texts for the user's language, as Excel sorts them (`Đ` right after `D`).
#[cfg(windows)]
pub(crate) fn compare_text_excel(a: &str, b: &str, case_sensitive: bool) -> std::cmp::Ordering {
    const LOCALE_USER_DEFAULT: u32 = 0x0400;
    const NORM_IGNORECASE: u32 = 0x0000_0001;
    const CSTR_LESS_THAN: i32 = 1;
    const CSTR_EQUAL: i32 = 2;
    const CSTR_GREATER_THAN: i32 = 3;
    let wa: Vec<u16> = a.encode_utf16().collect();
    let wb: Vec<u16> = b.encode_utf16().collect();
    if wa.len() <= (i32::MAX as usize) && wb.len() <= (i32::MAX as usize) {
        // SAFETY: `wa` and `wb` are valid UTF-16 buffers whose exact unit counts fit in `i32`
        // and are passed directly to Win32 `CompareStringW` with explicit lengths.
        let rc = unsafe {
            CompareStringW(
                LOCALE_USER_DEFAULT,
                if case_sensitive { 0 } else { NORM_IGNORECASE },
                wa.as_ptr(),
                wa.len() as i32,
                wb.as_ptr(),
                wb.len() as i32,
            )
        };
        match rc {
            CSTR_LESS_THAN => return std::cmp::Ordering::Less,
            CSTR_EQUAL => return std::cmp::Ordering::Equal,
            CSTR_GREATER_THAN => return std::cmp::Ordering::Greater,
            _ => {}
        }
    }
    crate::formula::excel_formula_xll_calc::excel_compare_text_ci_excel_order(a, b)
}

#[cfg(windows)]
pub(crate) fn win_ansi_char_from_byte(byte: u8) -> Option<String> {
    const CP_ACP: u32 = 0;
    let src = [byte];
    let mut wbuf = [0u16; 4];
    // SAFETY: `src` is a 1-byte stack slice and `wbuf` is a writable 4-`u16` stack buffer passed
    // to Win32 `MultiByteToWideChar` with matching exact lengths.
    let rc = unsafe {
        MultiByteToWideChar(
            CP_ACP,
            0,
            src.as_ptr(),
            1,
            wbuf.as_mut_ptr(),
            wbuf.len() as i32,
        )
    };
    if rc <= 0 || (rc as usize) > wbuf.len() {
        return None;
    }
    String::from_utf16(&wbuf[..(rc as usize)]).ok()
}

#[cfg(windows)]
pub(crate) fn win_ansi_code_from_utf16(u0: u16) -> u8 {
    const CP_ACP: u32 = 0;
    const WC_NO_BEST_FIT_CHARS: u32 = 0x0000_0400;
    let src = [u0];
    let mut bbuf = [0u8; 2];
    // SAFETY: `src` is a 1-`u16` stack slice and `bbuf` is a writable stack buffer passed to Win32
    // `WideCharToMultiByte` with `cb_multi_byte = 1`; nullable default-char pointers are null.
    let rc = unsafe {
        WideCharToMultiByte(
            CP_ACP,
            WC_NO_BEST_FIT_CHARS,
            src.as_ptr(),
            1,
            bbuf.as_mut_ptr(),
            1,
            std::ptr::null(),
            std::ptr::null_mut(),
        )
    };
    if rc > 0 {
        bbuf[0]
    } else {
        0
    }
}

#[cfg(windows)]
fn mso_gregorian_weekday_abbr_override(lcid: u32, idx: usize) -> Option<&'static str> {
    match lcid {
        0x0004 => {
            const TBL: [&str; 7] = ["週日", "週一", "週二", "週三", "週四", "週五", "週六"];
            TBL.get(idx).copied()
        }
        0x0021 | 0x0421 => match idx {
            0 => Some("Mgg"),
            _ => None,
        },
        0x0032 | 0x0432 | 0x0832 => {
            const TBL: [&str; 7] = ["Sont.", "Mos.", "Lab.", "Labr.", "Labn.", "Labt.", "Matlh."];
            TBL.get(idx).copied()
        }
        0x0034 | 0x0434 => {
            const TBL: [&str; 7] = [
                "iCa.",
                "uMv.",
                "uLwesib.",
                "uLwesith.",
                "uLwesin.",
                "uLwesihl.",
                "uMgq.",
            ];
            TBL.get(idx).copied()
        }
        0x0035 | 0x0435 => {
            const TBL: [&str; 7] = ["Son.", "Mso.", "Bi.", "Tha.", "Ne.", "Hla.", "Mgq."];
            TBL.get(idx).copied()
        }
        0x0037 | 0x0437 => {
            const TBL: [&str; 7] = ["კვ.", "ორშ.", "სამშ.", "ოთხშ.", "ხუთშ.", "პარ.", "შაბ."];
            TBL.get(idx).copied()
        }
        0x003D | 0x043D => match idx {
            0 => Some("יום\u{00A0}א"),
            1 => Some("יום\u{00A0}ב"),
            2 => Some("יום\u{00A0}ג"),
            3 => Some("יום\u{00A0}ד"),
            4 => Some("יום\u{00A0}ה"),
            5 => Some("יום\u{00A0}ו"),
            _ => None,
        },
        0x003F | 0x043F => {
            const TBL: [&str; 7] = ["жек", "дүй", "сей", "сәр", "бей", "жұм", "сен"];
            TBL.get(idx).copied()
        }
        0x0041 | 0x0441 => {
            const TBL: [&str; 7] = ["Jpl", "Jtt", "Jnn", "Jtn", "Alh", "Ijm", "Jms"];
            TBL.get(idx).copied()
        }
        0x0062 | 0x0462 => {
            const TBL: [&str; 7] = ["sni", "moa", "tii", "woa", "ton", "fre", "sno"];
            TBL.get(idx).copied()
        }
        0x0067 => {
            const TBL: [&str; 7] = ["dew", "aaɓ", "maw", "nje", "naa", "mwd", "hbi"];
            TBL.get(idx).copied()
        }
        0x006A | 0x046A => match idx {
            2 => Some("Ìṣg"),
            3 => Some("Ọjr"),
            4 => Some("Ọjb"),
            6 => Some("Àbá"),
            _ => None,
        },
        0x006C | 0x046C => match idx {
            1 => Some("Moš"),
            2 => Some("Lbb"),
            3 => Some("Lbr"),
            4 => Some("Lbn"),
            5 => Some("Lbh"),
            _ => None,
        },
        0x0070 | 0x0470 => match idx {
            0 => Some("Ụka"),
            _ => None,
        },
        0x0085 | 0x0485 => match idx {
            0 => Some("Өр"),
            _ => None,
        },
        0x0087 | 0x0487 => match idx {
            3 => Some("gat."),
            6 => Some("gat."),
            _ => None,
        },
        0x0414 => {
            const TBL: [&str; 7] = ["søn", "man", "tir", "ons", "tor", "fre", "lør"];
            TBL.get(idx).copied()
        }
        0x0450 => match idx {
            3 => Some("Лха"),
            _ => None,
        },
        0x045F => match idx {
            1 => Some("الإثنين"),
            _ => None,
        },
        0x0467 => {
            const TBL: [&str; 7] = ["alet", "alt.", "tal.", "alar.", "alk.", "alj.", "aset"];
            TBL.get(idx).copied()
        }
        0x0818 => match idx {
            0 => Some("Du"),
            1 => Some("Lu"),
            4 => Some("Jo"),
            5 => Some("Vi"),
            6 => Some("Sâ"),
            _ => None,
        },
        0x081D => match idx {
            4 => Some("tor"),
            _ => None,
        },
        0x083E => match idx {
            0 => Some("Ahad"),
            1 => Some("Isnin"),
            3 => Some("Rabu"),
            4 => Some("Khamis"),
            5 => Some("Jumaat"),
            6 => Some("Sabtu"),
            _ => None,
        },
        0x09FF => match idx {
            0 => Some("الأحد"),
            1 => Some("الإثنين"),
            3 => Some("الأربعاء"),
            _ => None,
        },
        _ => None,
    }
}

#[cfg(windows)]
fn mso_gregorian_weekday_full_override(lcid: u32, idx: usize) -> Option<&'static str> {
    match lcid {
        0x0028 | 0x0428 => match idx {
            0 => Some("Якшанбе"),
            _ => None,
        },
        0x002C | 0x042C => match idx {
            1 => Some("bazarçertəsi"),
            2 => Some("çərşənbə\u{00A0}axşamı"),
            _ => None,
        },
        0x0032 | 0x0432 | 0x0832 => match idx {
            0 => Some("Sontaga"),
            _ => None,
        },
        0x0067 => {
            const TBL: [&str; 7] = [
                "dewo",
                "aaɓnde",
                "mawbaare",
                "njeslaare",
                "naasaande",
                "mawnde",
                "hoore-biir",
            ];
            TBL.get(idx).copied()
        }
        0x0070 | 0x0470 => match idx {
            0 => Some("Ụbọchị Ụka"),
            _ => None,
        },
        0x007E | 0x047E => match idx {
            3 => Some("Merc'her"),
            _ => None,
        },
        0x0085 | 0x0485 => {
            const TBL: [&str; 7] = [
                "Өрөбүл",
                "энидиэнньик",
                "Оптуорунньук",
                "Сэрэдээ",
                "Чэппиэр",
                "Бээтинсэ",
                "Субуота",
            ];
            TBL.get(idx).copied()
        }
        0x0087 | 0x0487 => match idx {
            1 => Some("Ku wa mbere"),
            2 => Some("Ku wa kabiri"),
            3 => Some("Ku wa gatatu"),
            4 => Some("Ku wa kane"),
            5 => Some("Ku wa gatanu"),
            6 => Some("Ku wa gatandatu"),
            _ => None,
        },
        0x045F => match idx {
            1 => Some("الإثنين"),
            _ => None,
        },
        0x0467 => {
            const TBL: [&str; 7] = [
                "alete",
                "altine",
                "talaata",
                "alarba",
                "alkamiisa",
                "aljumaa",
                "asete",
            ];
            TBL.get(idx).copied()
        }
        0x09FF => match idx {
            0 => Some("الأحد"),
            1 => Some("الإثنين"),
            3 => Some("الأربعاء"),
            _ => None,
        },
        _ => None,
    }
}

#[cfg(windows)]
fn mso_gregorian_month_abbr_override(lcid: u32, idx: usize) -> Option<&'static str> {
    match lcid {
        0x0005 | 0x0405 => {
            const TBL: [&str; 12] = [
                "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII",
            ];
            TBL.get(idx).copied()
        }
        0x000A | 0x380A => match idx {
            8 => Some("set"),
            _ => None,
        },
        0x001B | 0x041B => {
            const TBL: [&str; 12] = [
                "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12",
            ];
            TBL.get(idx).copied()
        }
        0x001C | 0x041C => match idx {
            6 => Some("krr"),
            _ => None,
        },
        0x0032 | 0x0432 | 0x0832 => {
            const TBL: [&str; 12] = [
                "Fer.", "Tlh.", "Mop.", "Mor.", "Motsh.", "Seet.", "Phk.", "Pht.", "Lwetse.",
                "Diph.", "Ngwn.", "Sed.",
            ];
            TBL.get(idx).copied()
        }
        0x0034 | 0x0434 => {
            const TBL: [&str; 12] = [
                "uJan.", "uFeb.", "uMat.", "uEpr.", "uMey.", "uJun.", "uJul.", "uAg.", "uSep.",
                "uOkt.", "uNov.", "uDis.",
            ];
            TBL.get(idx).copied()
        }
        0x0035 | 0x0435 => match idx {
            7 => Some("Agas"),
            _ => None,
        },
        0x003B | 0x043B => match idx {
            3 => Some("cuoŋ"),
            _ => None,
        },
        0x003F | 0x043F => {
            const TBL: [&str; 12] = [
                "қаң", "ақп", "нау", "сәу", "мам", "мау", "шіл", "там", "қыр", "қаз", "қар", "жел",
            ];
            TBL.get(idx).copied()
        }
        0x0052 | 0x0452 => match idx {
            1 => Some("Chwef"),
            6 => Some("Gorff"),
            _ => None,
        },
        0x005B | 0x045B => match idx {
            0 => Some("ජන."),
            1 => Some("පෙබ."),
            2 => Some("මාර්තු."),
            3 => Some("අප්\u{200D}රේල්."),
            7 => Some("අගෝ."),
            8 => Some("සැප්."),
            9 => Some("ඔක්."),
            10 => Some("නොවැ."),
            11 => Some("දෙසැ."),
            _ => None,
        },
        0x0062 | 0x0462 => match idx {
            0 => Some("jan"),
            1 => Some("feb"),
            4 => Some("maa"),
            8 => Some("sep"),
            _ => None,
        },
        0x0063 | 0x0463 => {
            const TBL: [&str; 12] = [
                "سلواغه",
                "كب",
                "ورى",
                "غويى",
                "غبرګولى",
                "چنګا ښ",
                "زمرى",
                "وږى",
                "تله",
                "لړم",
                "لنڈ ۍ",
                "مرغومى",
            ];
            TBL.get(idx).copied()
        }
        0x0067 => {
            const TBL: [&str; 12] = [
                "sii", "col", "mbo", "see", "duu", "kor", "mor", "juk", "slt", "yar", "jol", "bow",
            ];
            TBL.get(idx).copied()
        }
        0x006C | 0x046C => {
            const TBL: [&str; 12] = [
                "Jan", "Feb", "Matš", "Apr", "Mei", "June", "Julae", "Agost", "Set", "Oky", "Nof",
                "Dis",
            ];
            TBL.get(idx).copied()
        }
        0x0070 | 0x0470 => match idx {
            2 => Some("Mac"),
            4 => Some("Mey"),
            5 => Some("Jun"),
            10 => Some("Nọv"),
            _ => None,
        },
        0x0085 | 0x0485 => match idx {
            0 => Some("Тхс"),
            1 => Some("Олн"),
            6 => Some("Оты"),
            _ => None,
        },
        0x0087 | 0x0487 => match idx {
            6 => Some("Nyak"),
            9 => Some("Ukwak"),
            10 => Some("Ugus"),
            11 => Some("Ukub"),
            _ => None,
        },
        0x0091 | 0x0491 => match idx {
            1 => Some("Gear"),
            _ => None,
        },
        0x045F => {
            const TBL: [&str; 12] = [
                "كانون\u{00A0}الثاني",
                "شباط",
                "آذار",
                "نيسان",
                "أيار",
                "حزيران",
                "تموز",
                "آب",
                "أيلول",
                "تشرين\u{00A0}الأول",
                "تشرين\u{00A0}الثاني",
                "كانون\u{00A0}الأول",
            ];
            TBL.get(idx).copied()
        }
        0x0467 => {
            const TBL: [&str; 12] = [
                "samw", "feeb", "mar", "awr", "me", "suy", "sul", "ut", "sat", "okt", "now", "dees",
            ];
            TBL.get(idx).copied()
        }
        0x0861 => match idx {
            3 => Some("अप्रि"),
            6 => Some("जुला"),
            9 => Some("अक्टो"),
            10 => Some("नोभे"),
            11 => Some("डिसे"),
            _ => None,
        },
        0x09FF => match idx {
            3 => Some("أبريل"),
            7 => Some("أغسطس"),
            9 => Some("أكتوبر"),
            _ => None,
        },
        0x181A => match idx {
            2 => Some("mart"),
            8 => Some("sept"),
            _ => None,
        },
        0x240A => match idx {
            8 => Some("sep."),
            _ => None,
        },
        _ => None,
    }
}

#[cfg(windows)]
fn mso_gregorian_month_full_override(lcid: u32, idx: usize) -> Option<&'static str> {
    match lcid {
        0x002C | 0x042C => match idx {
            7 => Some("avgust"),
            _ => None,
        },
        0x0032 | 0x0432 | 0x0832 => match idx {
            2 => Some("Mopitlwe"),
            _ => None,
        },
        0x0034 | 0x0434 => {
            const TBL: [&str; 12] = [
                "uJanuwari",
                "uFebuwari",
                "uMatshi",
                "uAprili",
                "uMeyi",
                "uJuni",
                "uJulayi",
                "uAgasti",
                "uSeptemba",
                "uOktobha",
                "uNovemba",
                "uDisemba",
            ];
            TBL.get(idx).copied()
        }
        0x0035 | 0x0435 => match idx {
            1 => Some("Febhuwari"),
            8 => Some("Septemba"),
            _ => None,
        },
        0x004B | 0x044B => match idx {
            3 => Some("ಏಏಪ್ರಿಲ್"),
            _ => None,
        },
        0x004C | 0x044C => match idx {
            2 => Some("മാര്\u{200D}\u{200C}ച്ച്"),
            3 => Some("ഏപ്രില്\u{200D}"),
            7 => Some("ആഗസ്റ്റ്"),
            8 => Some("സെപ്\u{200C}റ്റംബര്\u{200D}"),
            9 => Some("ഒക്\u{200C}ടോബര്\u{200D}"),
            10 => Some("നവംബര്\u{200D}"),
            11 => Some("ഡിസംബര്\u{200D}"),
            _ => None,
        },
        0x0063 | 0x0463 => {
            const TBL: [&str; 12] = [
                "سلواغه",
                "كب",
                "ورى",
                "غويى",
                "غبرګولى",
                "چنګا ښزمرى",
                "زمرى",
                "وږى",
                "تله",
                "لړم",
                "لنڈ ۍ",
                "مرغومى",
            ];
            TBL.get(idx).copied()
        }
        0x0067 => {
            const TBL: [&str; 12] = [
                "siilo", "colte", "mbooy", "seeɗto", "duujal", "korse", "morso", "juko", "siilto",
                "yarkomaa", "jolal", "bowte",
            ];
            TBL.get(idx).copied()
        }
        0x0068 | 0x0468 => match idx {
            1 => Some("Fabrairu"),
            _ => None,
        },
        0x006A | 0x046A => match idx {
            6 => Some("Agẹmọ"),
            _ => None,
        },
        0x006C | 0x046C => {
            const TBL: [&str; 12] = [
                "Janaware",
                "Feberware",
                "Matšhe",
                "Aprele",
                "Mei",
                "June",
                "Julae",
                "Agostose",
                "Setemere",
                "Oktoboro",
                "Nofemere",
                "Disemere",
            ];
            TBL.get(idx).copied()
        }
        0x0070 | 0x0470 => match idx {
            1 => Some("Febụwarị"),
            2 => Some("Machị"),
            3 => Some("Eprelu"),
            4 => Some("Mey"),
            7 => Some("Ọgọst"),
            9 => Some("Ọcktọba"),
            10 => Some("Nọvemba"),
            _ => None,
        },
        0x045F => {
            const TBL: [&str; 12] = [
                "كانون\u{00A0}الثاني",
                "شباط",
                "آذار",
                "نيسان",
                "أيار",
                "حزيران",
                "تموز",
                "آب",
                "أيلول",
                "تشرين\u{00A0}الأول",
                "تشرين\u{00A0}الثاني",
                "كانون\u{00A0}الأول",
            ];
            TBL.get(idx).copied()
        }
        0x0467 => {
            const TBL: [&str; 12] = [
                "samwiee",
                "feeburyee",
                "marsa",
                "awril",
                "me",
                "suyeŋ",
                "sulyee",
                "ut",
                "satambara",
                "oktoobar",
                "nowamburu",
                "deesamburu",
            ];
            TBL.get(idx).copied()
        }
        0x0861 => match idx {
            1 => Some("फरवरी"),
            3 => Some("अप्रेल"),
            4 => Some("मई"),
            11 => Some("दिसम्बर"),
            _ => None,
        },
        0x09FF => match idx {
            3 => Some("أبريل"),
            7 => Some("أغسطس"),
            9 => Some("أكتوبر"),
            _ => None,
        },
        0x0C51 => match idx {
            9 => Some("སྤྱི་ཟླ་བཅུ་པ།"),
            _ => None,
        },
        _ => None,
    }
}

#[cfg(not(windows))]
pub(crate) fn query_windows_locale_picture(_lctype: u32) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_locale_ampm(_lcid: u32, _is_pm: bool) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_hijri_month(
    _lcid: u32,
    _month_zero_based: usize,
    _abbr: bool,
) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_hijri_weekday(_lcid: u32, _sun0: usize, _abbr: bool) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_locale_weekday(
    _lcid: u32,
    _sun0: usize,
    _abbr: bool,
) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_locale_month(
    _lcid: u32,
    _month_zero_based: usize,
    _abbr: bool,
) -> Option<String> {
    None
}

#[cfg(not(windows))]
pub(crate) fn query_windows_alt_calendar_ymd(
    _lcid: u32,
    _gy: i32,
    _gm: u32,
    _gd: u32,
    _sun0: u16,
) -> Option<(i32, u32, u32)> {
    None
}

#[cfg(not(windows))]
pub(crate) fn measure_calibri11_text_px(_text: &str) -> Option<u32> {
    None
}

#[cfg(windows)]
pub(crate) fn query_windows_local_ymdhms() -> Option<(i32, u32, u32, u32, u32, u32, u32)> {
    let mut st = WinSystemTime {
        w_year: 0,
        w_month: 0,
        w_day_of_week: 0,
        w_day: 0,
        w_hour: 0,
        w_minute: 0,
        w_second: 0,
        w_milliseconds: 0,
    };
    // SAFETY: `st` is a valid initialized stack `SYSTEMTIME` passed to Win32 `GetLocalTime`.
    unsafe {
        GetLocalTime(&mut st);
    }
    Some((
        i32::from(st.w_year),
        u32::from(st.w_month),
        u32::from(st.w_day),
        u32::from(st.w_hour),
        u32::from(st.w_minute),
        u32::from(st.w_second),
        u32::from(st.w_milliseconds),
    ))
}

#[cfg(not(windows))]
pub(crate) fn query_windows_local_ymdhms() -> Option<(i32, u32, u32, u32, u32, u32, u32)> {
    None
}

#[cfg(not(windows))]
pub(crate) fn compare_text_excel(a: &str, b: &str, case_sensitive: bool) -> std::cmp::Ordering {
    if case_sensitive {
        a.cmp(b)
    } else {
        a.to_lowercase().cmp(&b.to_lowercase())
    }
}

#[cfg(not(windows))]
pub(crate) fn compare_sheet_names_excel(a: &str, b: &str) -> std::cmp::Ordering {
    crate::formula::excel_formula_xll_calc::excel_compare_text_ci_excel_order(a, b)
}
