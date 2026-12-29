//! Digit widths of fonts, asked from Windows. Excel counts the width of columns in digits of the
//! Normal font, so a file in a Korean font has wider columns than the same numbers in Calibri.

/// Widest digit of a font: `(pixels on the screen, dots at 600 dpi)`; `None` if it is not installed.
pub(crate) fn digit_widths(font_name: &str, font_size_pt: f64) -> Option<(u16, u16)> {
    use std::collections::HashMap;
    use std::sync::{Mutex, OnceLock};

    type Known = Mutex<HashMap<(String, u32), Option<(u16, u16)>>>;
    static KNOWN: OnceLock<Known> = OnceLock::new();

    if !(1.0..=409.0).contains(&font_size_pt) {
        return None;
    }
    let key = (font_name.to_lowercase(), (font_size_pt * 20.0) as u32);
    let known = KNOWN.get_or_init(Default::default);
    if let Some(found) = known.lock().ok().and_then(|k| k.get(&key).copied()) {
        return found;
    }
    let found = measure(font_name, font_size_pt);
    if let Ok(mut k) = known.lock() {
        k.insert(key, found);
    }
    found
}

#[cfg(not(windows))]
fn measure(_font_name: &str, _font_size_pt: f64) -> Option<(u16, u16)> {
    None
}

#[cfg(windows)]
fn measure(font_name: &str, font_size_pt: f64) -> Option<(u16, u16)> {
    #[link(name = "gdi32")]
    extern "system" {
        fn CreateCompatibleDC(dc: isize) -> isize;
        fn DeleteDC(dc: isize) -> i32;
        fn CreateFontW(
            height: i32,
            width: i32,
            escapement: i32,
            orientation: i32,
            weight: i32,
            italic: u32,
            underline: u32,
            strike: u32,
            charset: u32,
            out_precision: u32,
            clip_precision: u32,
            quality: u32,
            pitch: u32,
            face: *const u16,
        ) -> isize;
        fn SelectObject(dc: isize, object: isize) -> isize;
        fn DeleteObject(object: isize) -> i32;
        fn GetCharWidth32W(dc: isize, first: u32, last: u32, widths: *mut i32) -> i32;
        fn GetTextFaceW(dc: isize, count: i32, face: *mut u16) -> i32;
    }
    const DEFAULT_CHARSET: u32 = 1;

    let mut wide: Vec<u16> = font_name.trim().encode_utf16().take(31).collect();
    wide.push(0);
    let digit_at = |dpi: f64| -> Option<u16> {
        let height = -(font_size_pt * dpi / 72.0).round() as i32;
        let mut widths = [0i32; 10];
        let mut face = [0u16; 64];
        // SAFETY: plain GDI calls on a memory device made and freed here; `wide` ends with 0 and
        // both buffers are as long as the calls are told.
        let ok = unsafe {
            let dc = CreateCompatibleDC(0);
            if dc == 0 {
                return None;
            }
            let font = CreateFontW(
                height,
                0,
                0,
                0,
                400,
                0,
                0,
                0,
                DEFAULT_CHARSET,
                0,
                0,
                0,
                0,
                wide.as_ptr(),
            );
            let mut ok = false;
            if font != 0 {
                let before = SelectObject(dc, font);
                ok = GetCharWidth32W(dc, 48, 57, widths.as_mut_ptr()) != 0;
                GetTextFaceW(dc, face.len() as i32, face.as_mut_ptr());
                SelectObject(dc, before);
                DeleteObject(font);
            }
            DeleteDC(dc);
            ok
        };
        let end = face.iter().position(|&c| c == 0).unwrap_or(face.len());
        let used = String::from_utf16_lossy(&face[..end]);
        // Another font stands in for one that is missing. (A Korean font may answer with its English name.)
        let stand_in =
            used.is_ascii() && font_name.is_ascii() && !used.eq_ignore_ascii_case(font_name.trim());
        let widest = widths.iter().copied().max().unwrap_or(0);
        (ok && !stand_in && widest > 0).then_some(widest as u16)
    };
    Some((digit_at(96.0)?, digit_at(600.0)?))
}
