use quick_xml::events::{BytesStart, Event};

use crate::grid::GridError;

use super::{for_each_xml_event, get_attr, get_attr_f64, get_attr_u32};

/// Standard 64-entry ECMA-376 indexed color palette (`0..=63`).
/// Indices `64` (system foreground) and `65` (system background) are automatic (`None`).
pub const DEFAULT_INDEXED_COLORS: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x000000,
    0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000,
    0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366, 0xFFFFCC,
    0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF,
    0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF,
    0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600,
    0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399,
    0x333333,
];

/// Standard Office theme `clrScheme` slot order:
/// `[dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink]`.
const DEFAULT_OFFICE_SCHEME: [u32; 12] = [
    0x000000, // 0: dk1
    0xFFFFFF, // 1: lt1
    0x1F497D, // 2: dk2
    0xEEECE1, // 3: lt2
    0x4F81BD, // 4: accent1
    0xC0504D, // 5: accent2
    0x9BBB59, // 6: accent3
    0x8064A2, // 7: accent4
    0x4BACC6, // 8: accent5
    0xF79646, // 9: accent6
    0x0000FF, // 10: hlink
    0x800080, // 11: folHlink
];

/// Palette of 12 theme colors parsed from `xl/theme/theme1.xml`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ThemePalette {
    /// Stored in XML `clrScheme` order: `[dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink]`.
    pub colors: [u32; 12],
    /// Latin fonts of headings and of the body.
    pub major_font: Option<String>,
    pub minor_font: Option<String>,
}

impl Default for ThemePalette {
    fn default() -> Self {
        Self::default_office()
    }
}

impl ThemePalette {
    pub const fn default_office() -> Self {
        Self {
            colors: DEFAULT_OFFICE_SCHEME,
            major_font: None,
            minor_font: None,
        }
    }

    /// Parses `xl/theme/theme1.xml` `<a:clrScheme>`, falling back to Office defaults for missing slots.
    pub fn from_xml(bytes: &[u8]) -> Result<Self, GridError> {
        let mut palette = Self::default_office();
        let mut in_clr_scheme = false;
        let mut current_slot: Option<usize> = None;
        // Inside `majorFont` (true) or `minorFont` (false).
        let mut in_font: Option<bool> = None;

        for_each_xml_event(bytes, "theme1.xml", |ev| {
            match ev {
                Event::Start(e) => {
                    let local = e.name().local_name();
                    match local.as_ref() {
                        "clrScheme" => in_clr_scheme = true,
                        "majorFont" => in_font = Some(true),
                        "minorFont" => in_font = Some(false),
                        "latin" if in_font.is_some() => palette.set_font(in_font, &e),
                        name if in_clr_scheme && current_slot.is_none() => {
                            current_slot = theme_slot_index(name);
                        }
                        "srgbClr" if current_slot.is_some() => {
                            if let (Some(slot), Some(rgb)) = (current_slot, extract_srgb_attr(&e)) {
                                palette.colors[slot] = rgb;
                            }
                        }
                        "sysClr" if current_slot.is_some() => {
                            if let (Some(slot), Some(rgb)) = (current_slot, extract_sys_clr(&e)) {
                                palette.colors[slot] = rgb;
                            }
                        }
                        _ => {}
                    }
                }
                Event::Empty(e)
                    if in_font.is_some() && e.name().local_name().as_ref() == "latin" =>
                {
                    palette.set_font(in_font, &e);
                }
                Event::Empty(e) if in_clr_scheme && current_slot.is_some() => {
                    let local = e.name().local_name();
                    match local.as_ref() {
                        "srgbClr" => {
                            if let (Some(slot), Some(rgb)) = (current_slot, extract_srgb_attr(&e)) {
                                palette.colors[slot] = rgb;
                            }
                        }
                        "sysClr" => {
                            if let (Some(slot), Some(rgb)) = (current_slot, extract_sys_clr(&e)) {
                                palette.colors[slot] = rgb;
                            }
                        }
                        _ => {}
                    }
                }
                Event::End(e) => {
                    let local = e.name().local_name();
                    if matches!(local.as_ref(), "majorFont" | "minorFont") {
                        in_font = None;
                    } else if local.as_ref() == "clrScheme" {
                        in_clr_scheme = false;
                        current_slot = None;
                    } else if in_clr_scheme && theme_slot_index(local.as_ref()).is_some() {
                        current_slot = None;
                    }
                }
                _ => {}
            }
            Ok(())
        })?;

        Ok(palette)
    }

    fn set_font(&mut self, major: Option<bool>, e: &BytesStart<'_>) {
        let name = get_attr(e, "typeface").filter(|n| !n.trim().is_empty());
        match major {
            Some(true) => self.major_font = name,
            Some(false) => self.minor_font = name,
            None => {}
        }
    }

    /// Resolves SpreadsheetML `theme="N"` index (`0..=11`) with optional ECMA-376 `tint`.
    /// SpreadsheetML swaps `(0=lt1, 1=dk1)` and `(2=lt2, 3=dk2)` relative to DrawingML `clrScheme`.
    pub fn resolve_theme(&self, theme_idx: u32, tint: Option<f64>) -> Option<u32> {
        let slot = match theme_idx {
            0 => 1,
            1 => 0,
            2 => 3,
            3 => 2,
            4..=11 => theme_idx as usize,
            _ => return None,
        };
        let base = self.colors[slot];
        Some(match tint {
            Some(t) => apply_tint(base, t),
            None => base,
        })
    }

    /// Resolves DrawingML `<a:schemeClr val="...">` slot names against `clrScheme` directly.
    pub fn resolve_drawingml_scheme(&self, name: &str) -> Option<u32> {
        let slot = match name.trim() {
            "dk1" | "tx1" => 0,
            "lt1" | "bg1" => 1,
            "dk2" | "tx2" => 2,
            "lt2" | "bg2" => 3,
            "accent1" => 4,
            "accent2" => 5,
            "accent3" => 6,
            "accent4" => 7,
            "accent5" => 8,
            "accent6" => 9,
            "hlink" => 10,
            "folHlink" => 11,
            _ => return None,
        };
        Some(self.colors[slot])
    }
}

/// Workbook indexed color table (`0..=63`, optionally overridden by `<colors><indexedColors>`).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct IndexedPalette {
    pub colors: Vec<u32>,
}

impl Default for IndexedPalette {
    fn default() -> Self {
        Self::default_ecmascript()
    }
}

impl IndexedPalette {
    pub fn default_ecmascript() -> Self {
        Self {
            colors: DEFAULT_INDEXED_COLORS.to_vec(),
        }
    }

    pub fn from_overrides(entries: Vec<u32>) -> Self {
        if entries.is_empty() {
            return Self::default_ecmascript();
        }
        let mut colors = DEFAULT_INDEXED_COLORS.to_vec();
        for (i, rgb) in entries.into_iter().enumerate() {
            if i < colors.len() {
                colors[i] = rgb;
            } else {
                colors.push(rgb);
            }
        }
        Self { colors }
    }

    /// Resolves an indexed color; indices `>= 64` (such as 64/65 system auto) return `None`.
    pub fn resolve(&self, index: u32) -> Option<u32> {
        if index >= 64 {
            return None;
        }
        self.colors.get(index as usize).copied()
    }
}

/// Unresolved OOXML `<color>` element before theme/indexed lookup.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum RawColorSpec {
    Auto,
    Rgb(u32),
    Theme(u32),
    Indexed(u32),
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct ColorSpec {
    pub kind: RawColorSpec,
    pub tint: Option<f64>,
}

impl ColorSpec {
    pub fn resolve(&self, theme: &ThemePalette, indexed: &IndexedPalette) -> Option<u32> {
        let base = match self.kind {
            RawColorSpec::Auto => return None,
            RawColorSpec::Rgb(rgb) => rgb,
            RawColorSpec::Theme(idx) => return theme.resolve_theme(idx, self.tint),
            RawColorSpec::Indexed(idx) => indexed.resolve(idx)?,
        };
        Some(match self.tint {
            Some(t) => apply_tint(base, t),
            None => base,
        })
    }
}

/// Parses an OOXML hex color string (`"AARRGGBB"` or `"RRGGBB"` or `"#RRGGBB"`) to `0xRRGGBB`.
pub fn parse_argb_hex(s: &str) -> Option<u32> {
    let hex = s.trim().strip_prefix('#').unwrap_or(s.trim());
    let rgb_part = match hex.len() {
        8 => &hex[2..8],
        6 => hex,
        _ => return None,
    };
    u32::from_str_radix(rgb_part, 16).ok()
}

/// Applies Microsoft Excel's 240-scale HLS luminance `tint` (`-1.0..=1.0`) to a 24-bit `0xRRGGBB` color.
pub fn apply_tint(rgb: u32, tint: f64) -> u32 {
    if !tint.is_finite() || tint.abs() < 1e-12 {
        return rgb & 0x00FF_FFFF;
    }
    const RGB_MAX: i32 = 255;
    const HLS_MAX: i32 = 240;

    let t = tint.clamp(-1.0, 1.0);
    let r = ((rgb >> 16) & 0xFF) as i32;
    let g = ((rgb >> 8) & 0xFF) as i32;
    let b = (rgb & 0xFF) as i32;

    let (h, l, s) = rgb_to_office_hls(r, g, b, RGB_MAX, HLS_MAX);
    let l_f = if t < 0.0 {
        (l as f64) * (1.0 + t)
    } else {
        (l as f64) * (1.0 - t) + (HLS_MAX as f64) * t
    };
    // Compensate for Excel's 15-bit fixed-point tint truncation (`int(t * 32767) / 32767`).
    let l_tinted = ((l_f + 0.01).floor() as i32).clamp(0, HLS_MAX);

    let (nr, ng, nb) = office_hls_to_rgb(h, l_tinted, s, RGB_MAX, HLS_MAX);
    ((nr.clamp(0, 255) as u32) << 16) | ((ng.clamp(0, 255) as u32) << 8) | (nb.clamp(0, 255) as u32)
}

fn rgb_to_office_hls(r: i32, g: i32, b: i32, rgb_max: i32, hls_max: i32) -> (i32, i32, i32) {
    let c_max = r.max(g).max(b);
    let c_min = r.min(g).min(b);
    let c_sum = c_max + c_min;
    let c_diff = c_max - c_min;

    let l = ((c_sum * hls_max) + rgb_max) / (2 * rgb_max);
    if c_diff == 0 {
        return ((hls_max * 2) / 3, l, 0);
    }

    let s = if l <= hls_max / 2 {
        ((c_diff * hls_max) + c_sum / 2) / c_sum
    } else {
        let denom = 2 * rgb_max - c_sum;
        ((c_diff * hls_max) + denom / 2) / denom
    };

    let sixth = hls_max / 6;
    let r_delta = ((c_max - r) * sixth + c_diff / 2) / c_diff;
    let g_delta = ((c_max - g) * sixth + c_diff / 2) / c_diff;
    let b_delta = ((c_max - b) * sixth + c_diff / 2) / c_diff;

    let mut h = if r == c_max {
        b_delta - g_delta
    } else if g == c_max {
        (hls_max / 3) + r_delta - b_delta
    } else {
        ((2 * hls_max) / 3) + g_delta - r_delta
    };
    if h < 0 {
        h += hls_max;
    } else if h > hls_max {
        h -= hls_max;
    }
    (h, l, s)
}

fn office_hls_to_rgb(h: i32, l: i32, s: i32, rgb_max: i32, hls_max: i32) -> (i32, i32, i32) {
    if s == 0 {
        let v = (l * rgb_max + hls_max / 2) / hls_max;
        return (v, v, v);
    }
    let m2 = if l <= hls_max / 2 {
        (l * (hls_max + s) + hls_max / 2) / hls_max
    } else {
        l + s - (l * s + hls_max / 2) / hls_max
    };
    let m1 = 2 * l - m2;

    let nr =
        (hue_to_office_rgb(m1, m2, h + hls_max / 3, hls_max) * rgb_max + hls_max / 2) / hls_max;
    let ng = (hue_to_office_rgb(m1, m2, h, hls_max) * rgb_max + hls_max / 2) / hls_max;
    let nb =
        (hue_to_office_rgb(m1, m2, h - hls_max / 3, hls_max) * rgb_max + hls_max / 2) / hls_max;
    (nr, ng, nb)
}

fn hue_to_office_rgb(n1: i32, n2: i32, mut hue: i32, hls_max: i32) -> i32 {
    if hue < 0 {
        hue += hls_max;
    } else if hue > hls_max {
        hue -= hls_max;
    }
    let sixth = hls_max / 6;
    let twelfth = hls_max / 12;
    let two_thirds = (hls_max * 2) / 3;
    if hue < sixth {
        n1 + (((n2 - n1) * hue + twelfth) / sixth)
    } else if hue < hls_max / 2 {
        n2
    } else if hue < two_thirds {
        n1 + (((n2 - n1) * (two_thirds - hue) + twelfth) / sixth)
    } else {
        n1
    }
}

fn theme_slot_index(local_name: &str) -> Option<usize> {
    match local_name {
        "dk1" => Some(0),
        "lt1" => Some(1),
        "dk2" => Some(2),
        "lt2" => Some(3),
        "accent1" => Some(4),
        "accent2" => Some(5),
        "accent3" => Some(6),
        "accent4" => Some(7),
        "accent5" => Some(8),
        "accent6" => Some(9),
        "hlink" => Some(10),
        "folHlink" => Some(11),
        _ => None,
    }
}

/// Parses an OOXML `CT_Color` element (`<color>`, `<fgColor>`, `<bgColor>`, `<tabColor>`).
pub fn parse_color_element(e: &BytesStart<'_>) -> Option<ColorSpec> {
    let tint = get_attr_f64(e, "tint");
    if let Some(rgb_str) = get_attr(e, "rgb") {
        if let Some(rgb) = parse_argb_hex(&rgb_str) {
            return Some(ColorSpec {
                kind: RawColorSpec::Rgb(rgb),
                tint,
            });
        }
    }
    if let Some(theme_idx) = get_attr_u32(e, "theme") {
        return Some(ColorSpec {
            kind: RawColorSpec::Theme(theme_idx),
            tint,
        });
    }
    if let Some(indexed) = get_attr_u32(e, "indexed") {
        return Some(ColorSpec {
            kind: RawColorSpec::Indexed(indexed),
            tint,
        });
    }
    if get_attr(e, "auto").is_some() {
        return Some(ColorSpec {
            kind: RawColorSpec::Auto,
            tint: None,
        });
    }
    None
}

fn extract_srgb_attr(e: &BytesStart<'_>) -> Option<u32> {
    get_attr(e, "val").and_then(|val| parse_argb_hex(&val))
}

fn extract_sys_clr(e: &BytesStart<'_>) -> Option<u32> {
    let last_clr = get_attr(e, "lastClr").and_then(|v| parse_argb_hex(&v));
    let val_name = get_attr(e, "val");
    last_clr.or(match val_name.as_deref() {
        Some("windowText") => Some(0x000000),
        Some("window") => Some(0xFFFFFF),
        _ => None,
    })
}
