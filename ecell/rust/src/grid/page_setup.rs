use std::collections::{BTreeMap, BTreeSet};
use std::path::Path;

use serde::{Deserialize, Serialize};

use super::coord::CellCoord;
use super::drawing::{px_to_anchor_point, resolve_drawing_rect, AnchorKind};
use super::filter_sort::AutoFilterState;
use super::screen_font::digit_widths;
use super::sheet::{SheetHiddenSnapshot, Worksheet};
use super::workbook::Workbook;
use super::{GridError, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT};
use crate::{MAX_COLS, MAX_ROWS};

const MM_PER_INCH: f64 = 25.4;
const PTS_PER_INCH: f64 = 72.0;
const PX_PER_INCH: f64 = 96.0;
const PTS_PER_PX: f64 = PTS_PER_INCH / PX_PER_INCH;

/// Digit of Calibri 11 on the screen, for a Normal font that is not known.
const SCREEN_DIGIT_PX: f64 = 7.0;
/// Printer dots per screen pixel at the 600 dpi that [`PAPER_METRICS`] was measured with.
const PRINTER_DOTS_PER_PX: f64 = 600.0 / PX_PER_INCH;

/// Points per printer dot at that resolution.
const PTS_PER_DOT: f64 = PTS_PER_INCH / 600.0;

/// What Excel leaves free at the edge of a page before it takes one more column or row.
const EDGE_SPARE_PT: f64 = 6.7 * PTS_PER_DOT;

/// Size on paper of a column or row at `scale`: a whole number of printer dots, like in Excel.
fn scaled_to_dots(size_pt: f64, scale: f64) -> f64 {
    ((size_pt / PTS_PER_DOT).round() * scale).round() * PTS_PER_DOT
}

/// How Excel sizes cells on paper, by the font of the Normal style, for 8 to 14 points:
/// see [`FontMetrics`].
/// Excel lays paper out with the metrics of the printer font, not with the screen pixels, so
/// a sheet in Calibri 11 prints 7 % wider and 3 % lower than on the screen. Measured with Excel.
#[rustfmt::skip]
const PAPER_METRICS: &[(&str, [FontMetrics; 7])] = &[
    (".vnarial", [(37, 983, 14, 6), (42, 960, 16, 7), (46, 979, 17, 7), (51, 968, 19, 8), (56, 1000, 20, 9), (60, 975, 22, 9), (65, 967, 24, 11)]),
    (".vntime", [(34, 949, 14, 6), (38, 910, 16, 6), (42, 941, 17, 7), (46, 926, 19, 8), (50, 952, 20, 8), (54, 924, 22, 9), (59, 913, 24, 10)]),
    ("aptos", [(36, 1014, 15, 6), (40, 1060, 16, 6), (44, 1031, 18, 7), (49, 1016, 20, 8), (53, 1043, 21, 9), (58, 1029, 23, 9), (62, 1017, 25, 10)]),
    ("aptos display", [(35, 1014, 15, 6), (39, 1060, 16, 6), (43, 1031, 18, 7), (48, 1016, 20, 8), (52, 1043, 21, 8), (56, 1029, 23, 9), (61, 1017, 25, 10)]),
    ("aptos narrow", [(34, 1014, 15, 6), (38, 1060, 16, 6), (42, 1031, 18, 7), (47, 1016, 20, 7), (51, 1043, 21, 8), (55, 1029, 23, 9), (59, 1017, 25, 10)]),
    ("arial", [(37, 907, 15, 6), (42, 930, 16, 7), (46, 969, 17, 7), (51, 960, 19, 8), (56, 984, 20, 9), (60, 960, 22, 9), (65, 953, 24, 11)]),
    ("calibri", [(34, 960, 15, 6), (38, 990, 16, 6), (42, 1026, 17, 7), (47, 968, 20, 7), (51, 990, 21, 8), (55, 974, 23, 9), (59, 960, 25, 10)]),
    ("calibri light", [(34, 960, 15, 6), (38, 990, 16, 6), (42, 1026, 17, 7), (47, 968, 20, 8), (51, 990, 21, 8), (55, 974, 23, 9), (59, 960, 25, 10)]),
    ("cambria", [(37, 994, 14, 6), (42, 960, 16, 7), (46, 988, 17, 7), (51, 968, 19, 8), (55, 952, 21, 9), (60, 982, 22, 9), (65, 967, 24, 11)]),
    ("consolas", [(37, 928, 15, 6), (41, 960, 16, 7), (46, 988, 17, 7), (51, 928, 20, 8), (55, 952, 21, 9), (59, 975, 22, 9), (64, 928, 25, 10)]),
    ("courier new", [(40, 843, 15, 7), (45, 880, 16, 7), (50, 853, 18, 8), (55, 856, 20, 9), (60, 876, 21, 10), (65, 863, 23, 10), (70, 851, 25, 11)]),
    ("georgia", [(41, 907, 15, 8), (46, 940, 16, 8), (51, 979, 17, 9), (56, 952, 19, 9), (61, 976, 20, 10), (66, 960, 22, 10), (72, 940, 24, 12)]),
    ("malgun gothic", [(37, 1088, 15, 6), (41, 1140, 16, 7), (46, 1102, 18, 7), (51, 1011, 22, 8), (55, 1036, 23, 9), (59, 1003, 26, 9), (64, 1019, 27, 10)]),
    ("ms sans serif", [(37, 971, 14, 6), (42, 1063, 14, 6), (46, 969, 17, 7), (51, 1073, 17, 7), (56, 937, 21, 9), (60, 1006, 21, 9), (65, 880, 26, 10)]),
    ("segoe ui", [(36, 1166, 14, 6), (40, 1140, 16, 6), (45, 1044, 19, 7), (50, 1004, 22, 8), (54, 1030, 23, 9), (58, 1037, 25, 9), (63, 1013, 27, 10)]),
    ("tahoma", [(37, 1017, 14, 6), (41, 1045, 15, 7), (45, 1016, 17, 7), (50, 1002, 19, 8), (55, 1032, 20, 9), (59, 1004, 22, 9), (64, 993, 24, 10)]),
    ("times new roman", [(34, 928, 15, 6), (38, 960, 16, 6), (42, 998, 17, 6), (46, 928, 20, 7), (50, 960, 21, 8), (54, 989, 22, 9), (59, 928, 25, 9)]),
    ("trebuchet ms", [(35, 818, 18, 6), (39, 824, 20, 6), (44, 904, 20, 7), (48, 902, 22, 8), (52, 887, 24, 8), (57, 947, 24, 9), (61, 986, 25, 10)]),
    ("verdana", [(43, 1006, 14, 7), (48, 1067, 15, 8), (53, 1016, 17, 8), (58, 1027, 19, 10), (64, 1032, 20, 10), (69, 1074, 21, 11), (74, 1000, 24, 12)]),
    ("vni-times", [(34, 951, 17, 6), (38, 987, 18, 6), (42, 1027, 19, 7), (47, 989, 22, 8), (51, 1009, 23, 8), (55, 1047, 24, 9), (60, 1034, 26, 10)]),
    ("바탕", [(40, 960, 14, 6), (45, 1000, 15, 6), (49, 1024, 16, 7), (55, 1000, 18, 8), (60, 1024, 19, 9), (64, 952, 22, 9), (70, 912, 25, 10)]),
    ("굴림", [(38, 960, 14, 6), (43, 1000, 15, 6), (48, 1024, 16, 7), (53, 1000, 18, 8), (57, 1024, 19, 9), (62, 952, 22, 9), (67, 912, 25, 10)]),
    ("굴림체", [(34, 960, 14, 6), (38, 1000, 15, 6), (42, 1024, 16, 7), (46, 1000, 18, 8), (50, 1024, 19, 8), (54, 952, 22, 9), (59, 912, 25, 10)]),
    ("돋움", [(39, 960, 14, 6), (44, 1000, 15, 6), (48, 1024, 16, 6), (54, 1000, 18, 9), (58, 1024, 19, 8), (63, 952, 22, 8), (68, 912, 25, 10)]),
];

/// Names a Korean font has in a file written by Excel in another language.
const FONT_ALIASES: &[(&str, &str)] = &[
    ("맑은 고딕", "malgun gothic"),
    ("batang", "바탕"),
    ("gulim", "굴림"),
    ("gulimche", "굴림체"),
    ("dotum", "돋움"),
];

/// Digit in 600 dpi dots, row height on paper per mille, row height and digit in screen pixels.
type FontMetrics = (u16, u16, u16, u16);

fn font_metrics(font_name: &str, font_size_pt: f64) -> Option<FontMetrics> {
    let size = font_size_pt.round();
    if !(8.0..=14.0).contains(&size) {
        return None;
    }
    let asked = font_name.trim();
    let name = FONT_ALIASES
        .iter()
        .find(|(alias, _)| alias.eq_ignore_ascii_case(asked))
        .map_or(asked, |(_, name)| name);
    PAPER_METRICS
        .iter()
        .find(|(known, _)| known.eq_ignore_ascii_case(name))
        .map(|(_, sizes)| sizes[size as usize - 8])
}

/// Pixels of the widest digit of the Normal font, the unit of column widths in a file.
pub fn screen_digit_px(font_name: &str, font_size_pt: f64) -> f64 {
    font_metrics(font_name, font_size_pt)
        .map(|(_, _, _, digit)| digit)
        .or_else(|| digit_widths(font_name, font_size_pt).map(|(digit, _)| digit))
        .map_or(SCREEN_DIGIT_PX, f64::from)
}

/// Factors `(x, y)` from the nominal size of columns and rows to their size on paper.
pub fn paper_cell_factors(font_name: &str, font_size_pt: f64) -> (f64, f64) {
    match font_metrics(font_name, font_size_pt) {
        Some((digit, row, _, screen)) => (
            f64::from(digit) / (f64::from(screen) * PRINTER_DOTS_PER_PX),
            f64::from(row) / 1000.0,
        ),
        None => match digit_widths(font_name, font_size_pt) {
            Some((screen, paper)) => (
                f64::from(paper) / (f64::from(screen) * PRINTER_DOTS_PER_PX),
                1.0,
            ),
            None => (1.0, 1.0),
        },
    }
}

/// Size `(column, row)` in pixels of the cells of a sheet that have none of their own, from its
/// Normal font and from what its file says.
pub fn default_cell_size(
    font_name: &str,
    font_size_pt: f64,
    file_col_px: Option<f64>,
    file_row_px: Option<f64>,
    base_col_chars: Option<u8>,
) -> (f64, f64) {
    let known = font_metrics(font_name, font_size_pt);
    let col = file_col_px.filter(|&w| w > 0.0).unwrap_or_else(|| {
        let digit = screen_digit_px(font_name, font_size_pt);
        let padding = 2.0 * (digit / 4.0).ceil() + 1.0;
        let pixels = f64::from(base_col_chars.unwrap_or(8)) * digit + padding;
        // Excel rounds this width up to a multiple of 8 pixels.
        (pixels / 8.0).ceil() * 8.0
    });
    // A file made on a screen of another density has another height; Excel follows the font.
    let row = known
        .map(|(_, _, row, _)| f64::from(row))
        .or_else(|| file_row_px.filter(|&h| h > 0.0))
        .unwrap_or(super::DEFAULT_ROW_HEIGHT);
    (col, row)
}

#[inline]
const fn mm_to_in(mm: f64) -> f64 {
    mm / MM_PER_INCH
}

typelib_enum! {
    /// Page orientation matching Excel `XlPageOrientation`.
    pub enum PageOrientation (default = Portrait) {
        Portrait => ("portrait", "xlPortrait", 1),
        Landscape => ("landscape", "xlLandscape", 2),
    }
}

impl PageOrientation {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Portrait => "portrait",
            Self::Landscape => "landscape",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "portrait" => Some(Self::Portrait),
            "landscape" => Some(Self::Landscape),
            _ => Self::parse_str(s),
        }
    }
}

typelib_enum! {
    /// Paper size matching all 42 Excel `XlPaperSize` variants.
    pub enum PaperSize (default = Letter) {
        Letter => ("letter", "xlPaperLetter", 1),
        LetterSmall => ("letter_small", "xlPaperLetterSmall", 2),
        Tabloid => ("tabloid", "xlPaperTabloid", 3),
        Ledger => ("ledger", "xlPaperLedger", 4),
        Legal => ("legal", "xlPaperLegal", 5),
        Statement => ("statement", "xlPaperStatement", 6),
        Executive => ("executive", "xlPaperExecutive", 7),
        A3 => ("a3", "xlPaperA3", 8),
        A4 => ("a4", "xlPaperA4", 9),
        A4Small => ("a4_small", "xlPaperA4Small", 10),
        A5 => ("a5", "xlPaperA5", 11),
        B4 => ("b4", "xlPaperB4", 12),
        B5 => ("b5", "xlPaperB5", 13),
        Folio => ("folio", "xlPaperFolio", 14),
        Quarto => ("quarto", "xlPaperQuarto", 15),
        Paper10x14 => ("10x14", "xlPaper10x14", 16),
        Paper11x17 => ("11x17", "xlPaper11x17", 17),
        Note => ("note", "xlPaperNote", 18),
        Envelope9 => ("envelope_9", "xlPaperEnvelope9", 19),
        Envelope10 => ("envelope_10", "xlPaperEnvelope10", 20),
        Envelope11 => ("envelope_11", "xlPaperEnvelope11", 21),
        Envelope12 => ("envelope_12", "xlPaperEnvelope12", 22),
        Envelope14 => ("envelope_14", "xlPaperEnvelope14", 23),
        Csheet => ("c_sheet", "xlPaperCsheet", 24),
        Dsheet => ("d_sheet", "xlPaperDsheet", 25),
        Esheet => ("e_sheet", "xlPaperEsheet", 26),
        EnvelopeDL => ("envelope_dl", "xlPaperEnvelopeDL", 27),
        EnvelopeC5 => ("envelope_c5", "xlPaperEnvelopeC5", 28),
        EnvelopeC3 => ("envelope_c3", "xlPaperEnvelopeC3", 29),
        EnvelopeC4 => ("envelope_c4", "xlPaperEnvelopeC4", 30),
        EnvelopeC6 => ("envelope_c6", "xlPaperEnvelopeC6", 31),
        EnvelopeC65 => ("envelope_c65", "xlPaperEnvelopeC65", 32),
        EnvelopeB4 => ("envelope_b4", "xlPaperEnvelopeB4", 33),
        EnvelopeB5 => ("envelope_b5", "xlPaperEnvelopeB5", 34),
        EnvelopeB6 => ("envelope_b6", "xlPaperEnvelopeB6", 35),
        EnvelopeItaly => ("envelope_italy", "xlPaperEnvelopeItaly", 36),
        EnvelopeMonarch => ("envelope_monarch", "xlPaperEnvelopeMonarch", 37),
        EnvelopePersonal => ("envelope_personal", "xlPaperEnvelopePersonal", 38),
        FanfoldUS => ("fanfold_us", "xlPaperFanfoldUS", 39),
        FanfoldStdGerman => ("fanfold_std_german", "xlPaperFanfoldStdGerman", 40),
        FanfoldLegalGerman => ("fanfold_legal_german", "xlPaperFanfoldLegalGerman", 41),
        User => ("user", "xlPaperUser", 256),
    }
}

impl PaperSize {
    /// Returns all 42 `XlPaperSize` variants in TypeLib order.
    pub const fn all_variants() -> &'static [PaperSize] {
        &[
            Self::Letter,
            Self::LetterSmall,
            Self::Tabloid,
            Self::Ledger,
            Self::Legal,
            Self::Statement,
            Self::Executive,
            Self::A3,
            Self::A4,
            Self::A4Small,
            Self::A5,
            Self::B4,
            Self::B5,
            Self::Folio,
            Self::Quarto,
            Self::Paper10x14,
            Self::Paper11x17,
            Self::Note,
            Self::Envelope9,
            Self::Envelope10,
            Self::Envelope11,
            Self::Envelope12,
            Self::Envelope14,
            Self::Csheet,
            Self::Dsheet,
            Self::Esheet,
            Self::EnvelopeDL,
            Self::EnvelopeC5,
            Self::EnvelopeC3,
            Self::EnvelopeC4,
            Self::EnvelopeC6,
            Self::EnvelopeC65,
            Self::EnvelopeB4,
            Self::EnvelopeB5,
            Self::EnvelopeB6,
            Self::EnvelopeItaly,
            Self::EnvelopeMonarch,
            Self::EnvelopePersonal,
            Self::FanfoldUS,
            Self::FanfoldStdGerman,
            Self::FanfoldLegalGerman,
            Self::User,
        ]
    }

    /// Physical `(width_in, height_in)` in Portrait orientation.
    pub const fn dimensions_inches(self) -> (f64, f64) {
        match self {
            Self::Letter | Self::LetterSmall | Self::Note | Self::User => (8.5, 11.0),
            Self::Tabloid | Self::Paper11x17 => (11.0, 17.0),
            Self::Ledger => (17.0, 11.0),
            Self::Legal => (8.5, 14.0),
            Self::Statement => (5.5, 8.5),
            Self::Executive => (7.25, 10.5),
            Self::A3 => (mm_to_in(297.0), mm_to_in(420.0)),
            Self::A4 | Self::A4Small => (mm_to_in(210.0), mm_to_in(297.0)),
            Self::A5 => (mm_to_in(148.0), mm_to_in(210.0)),
            Self::B4 | Self::EnvelopeB4 => (mm_to_in(250.0), mm_to_in(353.0)),
            Self::B5 | Self::EnvelopeB5 => (mm_to_in(176.0), mm_to_in(250.0)),
            Self::Folio => (8.5, 13.0),
            Self::Quarto => (mm_to_in(215.0), mm_to_in(275.0)),
            Self::Paper10x14 => (10.0, 14.0),
            Self::Envelope9 => (3.875, 8.875),
            Self::Envelope10 => (4.125, 9.5),
            Self::Envelope11 => (4.5, 10.375),
            Self::Envelope12 => (4.75, 11.0),
            Self::Envelope14 => (5.0, 11.5),
            Self::Csheet => (17.0, 22.0),
            Self::Dsheet => (22.0, 34.0),
            Self::Esheet => (34.0, 44.0),
            Self::EnvelopeDL => (mm_to_in(110.0), mm_to_in(220.0)),
            Self::EnvelopeC5 => (mm_to_in(162.0), mm_to_in(229.0)),
            Self::EnvelopeC3 => (mm_to_in(324.0), mm_to_in(458.0)),
            Self::EnvelopeC4 => (mm_to_in(229.0), mm_to_in(324.0)),
            Self::EnvelopeC6 => (mm_to_in(114.0), mm_to_in(162.0)),
            Self::EnvelopeC65 => (mm_to_in(114.0), mm_to_in(229.0)),
            Self::EnvelopeB6 => (mm_to_in(176.0), mm_to_in(125.0)),
            Self::EnvelopeItaly => (mm_to_in(110.0), mm_to_in(230.0)),
            Self::EnvelopeMonarch => (3.875, 7.5),
            Self::EnvelopePersonal => (3.625, 6.5),
            Self::FanfoldUS => (14.875, 11.0),
            Self::FanfoldStdGerman => (8.5, 12.0),
            Self::FanfoldLegalGerman => (8.5, 13.0),
        }
    }

    pub const fn dimensions_points(self) -> (f64, f64) {
        let (w, h) = self.dimensions_inches();
        (w * PTS_PER_INCH, h * PTS_PER_INCH)
    }

    pub const fn display_name(self) -> &'static str {
        match self {
            Self::Letter => "Letter",
            Self::LetterSmall => "Letter Small",
            Self::Tabloid => "Tabloid",
            Self::Ledger => "Ledger",
            Self::Legal => "Legal",
            Self::Statement => "Statement",
            Self::Executive => "Executive",
            Self::A3 => "A3",
            Self::A4 => "A4",
            Self::A4Small => "A4 Small",
            Self::A5 => "A5",
            Self::B4 => "B4",
            Self::B5 => "B5",
            Self::Folio => "Folio",
            Self::Quarto => "Quarto",
            Self::Paper10x14 => "10x14",
            Self::Paper11x17 => "11x17",
            Self::Note => "Note",
            Self::Envelope9 => "Envelope #9",
            Self::Envelope10 => "Envelope #10",
            Self::Envelope11 => "Envelope #11",
            Self::Envelope12 => "Envelope #12",
            Self::Envelope14 => "Envelope #14",
            Self::Csheet => "C size sheet",
            Self::Dsheet => "D size sheet",
            Self::Esheet => "E size sheet",
            Self::EnvelopeDL => "Envelope DL",
            Self::EnvelopeC5 => "Envelope C5",
            Self::EnvelopeC3 => "Envelope C3",
            Self::EnvelopeC4 => "Envelope C4",
            Self::EnvelopeC6 => "Envelope C6",
            Self::EnvelopeC65 => "Envelope C65",
            Self::EnvelopeB4 => "Envelope B4",
            Self::EnvelopeB5 => "Envelope B5",
            Self::EnvelopeB6 => "Envelope B6",
            Self::EnvelopeItaly => "Envelope Italy",
            Self::EnvelopeMonarch => "Envelope Monarch",
            Self::EnvelopePersonal => "Envelope Personal",
            Self::FanfoldUS => "US Std Fanfold",
            Self::FanfoldStdGerman => "German Std Fanfold",
            Self::FanfoldLegalGerman => "German Legal Fanfold",
            Self::User => "Custom",
        }
    }

    pub fn parse_flexible(s: &str) -> Option<Self> {
        let norm = s.trim();
        if let Some(p) = Self::parse_str(norm) {
            return Some(p);
        }
        if let Ok(code) = norm.parse::<i32>() {
            if let Some(p) = Self::from_typelib_i32(code) {
                return Some(p);
            }
        }
        for &cand in Self::all_variants() {
            if cand.display_name().eq_ignore_ascii_case(norm) {
                return Some(cand);
            }
        }
        match norm.to_ascii_lowercase().as_str() {
            "paper_10x14" => Some(Self::Paper10x14),
            "paper_11x17" => Some(Self::Paper11x17),
            _ => None,
        }
    }
}

typelib_enum! {
    /// Page print order matching Excel `XlOrder`.
    pub enum PrintOrder (default = DownThenOver) {
        DownThenOver => ("down_then_over", "xlDownThenOver", 1),
        OverThenDown => ("over_then_down", "xlOverThenDown", 2),
    }
}

impl PrintOrder {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::DownThenOver => "downThenOver",
            Self::OverThenDown => "overThenDown",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "downthenover" | "down_then_over" => Some(Self::DownThenOver),
            "overthendown" | "over_then_down" => Some(Self::OverThenDown),
            _ => Self::parse_str(s),
        }
    }
}

typelib_enum! {
    /// Error cell print display mode matching Excel `XlPrintErrors`.
    pub enum PrintErrorsMode (default = Displayed) {
        Displayed => ("displayed", "xlPrintErrorsDisplayed", 0),
        Blank => ("blank", "xlPrintErrorsBlank", 1),
        Dash => ("dash", "xlPrintErrorsDash", 2),
        Na => ("na", "xlPrintErrorsNA", 3),
    }
}

impl PrintErrorsMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Displayed => "displayed",
            Self::Blank => "blank",
            Self::Dash => "dash",
            Self::Na => "NA",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "displayed" => Some(Self::Displayed),
            "blank" => Some(Self::Blank),
            "dash" => Some(Self::Dash),
            "na" => Some(Self::Na),
            _ => Self::parse_str(s),
        }
    }
}

typelib_enum! {
    /// Comment print location matching Excel `XlPrintLocation`.
    pub enum PrintCommentsMode (default = None) {
        None => ("none", "xlPrintNoComments", -4142),
        End => ("at_end", "xlPrintSheetEnd", 1),
        InPlace => ("in_place", "xlPrintInPlace", 16),
    }
}

impl PrintCommentsMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::End => "atEnd",
            Self::InPlace => "asDisplayed",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "none" => Some(Self::None),
            "atend" | "at_end" | "end" => Some(Self::End),
            "asdisplayed" | "in_place" | "inplace" => Some(Self::InPlace),
            _ => Self::parse_str(s),
        }
    }
}

typelib_enum! {
    /// Worksheet window view mode matching Excel `XlWindowView`.
    pub enum WindowViewMode (default = Normal) {
        Normal => ("normal", "xlNormalView", 1),
        PageBreakPreview => ("page_break_preview", "xlPageBreakPreview", 2),
        PageLayout => ("page_layout", "xlPageLayoutView", 3),
    }
}

impl WindowViewMode {
    pub const fn as_ooxml_str(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::PageBreakPreview => "pageBreakPreview",
            Self::PageLayout => "pageLayout",
        }
    }

    pub fn parse_ooxml(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "normal" | "normalview" => Some(Self::Normal),
            "pagebreakpreview" | "page_break_preview" => Some(Self::PageBreakPreview),
            "pagelayout" | "page_layout" | "pagelayoutview" => Some(Self::PageLayout),
            _ => Self::parse_str(s),
        }
    }
}

/// Page margins in inches matching Excel OOXML defaults (`0.7`, `0.75`, `0.3`).
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct PageMarginsSpec {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for PageMarginsSpec {
    fn default() -> Self {
        Self {
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        }
    }
}

impl PageMarginsSpec {
    pub fn validate(&self) -> Result<(), GridError> {
        for (label, v) in [
            ("left", self.left),
            ("right", self.right),
            ("top", self.top),
            ("bottom", self.bottom),
            ("header", self.header),
            ("footer", self.footer),
        ] {
            if !v.is_finite() || v < 0.0 {
                return Err(GridError::InvalidPageSetup(format!(
                    "margin '{label}' must be finite and non-negative, got {v}"
                )));
            }
        }
        Ok(())
    }
}

/// Worksheet print options (`<printOptions>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(default)]
pub struct PrintOptionsSpec {
    pub gridlines: bool,
    pub headings: bool,
    pub horizontal_centered: bool,
    pub vertical_centered: bool,
}

/// Worksheet header/footer definitions (`<headerFooter>`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub struct HeaderFooterSpec {
    pub different_odd_even: bool,
    pub different_first: bool,
    pub scale_with_doc: bool,
    pub align_with_margins: bool,
    pub odd_header: String,
    pub odd_footer: String,
    pub even_header: String,
    pub even_footer: String,
    pub first_header: String,
    pub first_footer: String,
}

impl Default for HeaderFooterSpec {
    fn default() -> Self {
        Self {
            different_odd_even: false,
            different_first: false,
            scale_with_doc: true,
            align_with_margins: true,
            odd_header: String::new(),
            odd_footer: String::new(),
            even_header: String::new(),
            even_footer: String::new(),
            first_header: String::new(),
            first_footer: String::new(),
        }
    }
}

impl HeaderFooterSpec {
    pub fn is_default(&self) -> bool {
        !self.different_odd_even
            && !self.different_first
            && self.scale_with_doc
            && self.align_with_margins
            && self.odd_header.is_empty()
            && self.odd_footer.is_empty()
            && self.even_header.is_empty()
            && self.even_footer.is_empty()
            && self.first_header.is_empty()
            && self.first_footer.is_empty()
    }
}

/// Full worksheet page setup configuration (`<pageSetup>`, `<pageMargins>`, `<printOptions>`, `<headerFooter>`, `fitToPage`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct PageSetupSpec {
    pub orientation: PageOrientation,
    pub paper_size: PaperSize,
    pub scale: u16,
    pub fit_to_page: bool,
    pub fit_to_width: u16,
    pub fit_to_height: u16,
    pub page_order: PrintOrder,
    pub black_and_white: bool,
    pub draft: bool,
    pub print_comments: PrintCommentsMode,
    pub print_errors: PrintErrorsMode,
    pub first_page_number: Option<u32>,
    pub horizontal_dpi: Option<u32>,
    pub vertical_dpi: Option<u32>,
    pub copies: Option<u32>,
    pub use_printer_defaults: Option<bool>,
    pub paper_width_mm: Option<f64>,
    pub paper_height_mm: Option<f64>,
    pub margins: PageMarginsSpec,
    pub options: PrintOptionsSpec,
    pub header_footer: HeaderFooterSpec,
}

impl Default for PageSetupSpec {
    fn default() -> Self {
        Self {
            orientation: PageOrientation::Portrait,
            paper_size: PaperSize::Letter,
            scale: 100,
            fit_to_page: false,
            fit_to_width: 1,
            fit_to_height: 1,
            page_order: PrintOrder::DownThenOver,
            black_and_white: false,
            draft: false,
            print_comments: PrintCommentsMode::None,
            print_errors: PrintErrorsMode::Displayed,
            first_page_number: None,
            horizontal_dpi: None,
            vertical_dpi: None,
            copies: None,
            use_printer_defaults: None,
            paper_width_mm: None,
            paper_height_mm: None,
            margins: PageMarginsSpec::default(),
            options: PrintOptionsSpec::default(),
            header_footer: HeaderFooterSpec::default(),
        }
    }
}

impl PageSetupSpec {
    pub fn validate(&self) -> Result<(), GridError> {
        if !(10..=400).contains(&self.scale) {
            return Err(GridError::InvalidPageSetup(format!(
                "scale must be between 10 and 400, got {}",
                self.scale
            )));
        }
        self.margins.validate()?;
        let (pw, ph) = self.paper_size.dimensions_inches();
        if !pw.is_finite() || !ph.is_finite() || pw <= 0.0 || ph <= 0.0 {
            return Err(GridError::InvalidPageSetup(format!(
                "invalid paper dimensions ({pw}, {ph})"
            )));
        }
        if self.horizontal_dpi == Some(0) || self.vertical_dpi == Some(0) {
            return Err(GridError::InvalidPageSetup(
                "DPI must be positive when specified".to_string(),
            ));
        }
        if let Some(pw) = self.paper_width_mm {
            if !pw.is_finite() || pw <= 0.0 {
                return Err(GridError::InvalidPageSetup(format!(
                    "invalid paper_width_mm ({pw})"
                )));
            }
        }
        if let Some(ph) = self.paper_height_mm {
            if !ph.is_finite() || ph <= 0.0 {
                return Err(GridError::InvalidPageSetup(format!(
                    "invalid paper_height_mm ({ph})"
                )));
            }
        }
        Ok(())
    }

    /// Returns `(width_in, height_in)` accounting for `orientation`.
    pub const fn effective_paper_dimensions_inches(&self) -> (f64, f64) {
        let (w, h) = self.paper_size.dimensions_inches();
        match self.orientation {
            PageOrientation::Portrait => (w, h),
            PageOrientation::Landscape => (h, w),
        }
    }

    /// Returns `(printable_width_pt, printable_height_pt)` excluding page margins.
    pub fn printable_size_points(&self) -> (f64, f64) {
        let (pw_in, ph_in) = self.effective_paper_dimensions_inches();
        let w_pt = ((pw_in - self.margins.left - self.margins.right) * PTS_PER_INCH).max(18.0);
        let h_pt = ((ph_in - self.margins.top - self.margins.bottom) * PTS_PER_INCH).max(18.0);
        (w_pt, h_pt)
    }
}

/// Partial update patch for `PageSetupSpec` (used from JSON / PyO3).
#[derive(Debug, Clone, Default, Deserialize)]
#[serde(default)]
pub struct PageSetupPatch {
    pub orientation: Option<PageOrientation>,
    pub paper_size: Option<PaperSize>,
    pub scale: Option<u16>,
    pub fit_to_page: Option<bool>,
    pub fit_to_width: Option<u16>,
    pub fit_to_height: Option<u16>,
    pub page_order: Option<PrintOrder>,
    pub black_and_white: Option<bool>,
    pub draft: Option<bool>,
    pub print_comments: Option<PrintCommentsMode>,
    pub print_errors: Option<PrintErrorsMode>,
    #[serde(deserialize_with = "deserialize_double_option_u32")]
    pub first_page_number: Option<Option<u32>>,
    pub use_first_page_number: Option<bool>,
    #[serde(deserialize_with = "deserialize_double_option_u32")]
    pub horizontal_dpi: Option<Option<u32>>,
    #[serde(deserialize_with = "deserialize_double_option_u32")]
    pub vertical_dpi: Option<Option<u32>>,
    #[serde(deserialize_with = "deserialize_double_option_u32")]
    pub copies: Option<Option<u32>>,
    pub margins: Option<PageMarginsPatch>,
    pub options: Option<PrintOptionsPatch>,
    pub header_footer: Option<HeaderFooterPatch>,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(default)]
pub struct PageMarginsPatch {
    pub left: Option<f64>,
    pub right: Option<f64>,
    pub top: Option<f64>,
    pub bottom: Option<f64>,
    pub header: Option<f64>,
    pub footer: Option<f64>,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(default)]
pub struct PrintOptionsPatch {
    pub gridlines: Option<bool>,
    pub headings: Option<bool>,
    pub horizontal_centered: Option<bool>,
    pub vertical_centered: Option<bool>,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(default)]
pub struct HeaderFooterPatch {
    pub different_odd_even: Option<bool>,
    pub different_first: Option<bool>,
    pub scale_with_doc: Option<bool>,
    pub align_with_margins: Option<bool>,
    pub odd_header: Option<String>,
    pub odd_footer: Option<String>,
    pub even_header: Option<String>,
    pub even_footer: Option<String>,
    pub first_header: Option<String>,
    pub first_footer: Option<String>,
}

fn deserialize_double_option_u32<'de, D>(deserializer: D) -> Result<Option<Option<u32>>, D::Error>
where
    D: serde::Deserializer<'de>,
{
    Option::<u32>::deserialize(deserializer).map(Some)
}

impl PageSetupPatch {
    pub fn from_json(json_str: &str) -> Result<Self, GridError> {
        serde_json::from_str(json_str)
            .map_err(|e| GridError::InvalidPageSetup(format!("invalid page setup JSON: {e}")))
    }

    pub fn apply_to(&self, base: &PageSetupSpec) -> Result<PageSetupSpec, GridError> {
        let mut next = base.clone();
        if let Some(v) = self.orientation {
            next.orientation = v;
        }
        if let Some(v) = self.paper_size {
            next.paper_size = v;
        }
        if let Some(v) = self.scale {
            next.scale = v;
        }
        if let Some(v) = self.fit_to_page {
            next.fit_to_page = v;
        }
        if let Some(v) = self.fit_to_width {
            next.fit_to_width = v;
        }
        if let Some(v) = self.fit_to_height {
            next.fit_to_height = v;
        }
        if let Some(v) = self.page_order {
            next.page_order = v;
        }
        if let Some(v) = self.black_and_white {
            next.black_and_white = v;
        }
        if let Some(v) = self.draft {
            next.draft = v;
        }
        if let Some(v) = self.print_comments {
            next.print_comments = v;
        }
        if let Some(v) = self.print_errors {
            next.print_errors = v;
        }
        if let Some(v) = self.first_page_number {
            next.first_page_number = v;
        }
        if let Some(use_first) = self.use_first_page_number {
            if !use_first {
                next.first_page_number = None;
            } else if next.first_page_number.is_none() {
                next.first_page_number = Some(1);
            }
        }
        if let Some(v) = self.horizontal_dpi {
            next.horizontal_dpi = v;
        }
        if let Some(v) = self.vertical_dpi {
            next.vertical_dpi = v;
        }
        if let Some(v) = self.copies {
            next.copies = v.filter(|&c| c >= 1).map(|c| c.min(9999));
        }
        if let Some(mp) = &self.margins {
            if let Some(v) = mp.left {
                next.margins.left = v;
            }
            if let Some(v) = mp.right {
                next.margins.right = v;
            }
            if let Some(v) = mp.top {
                next.margins.top = v;
            }
            if let Some(v) = mp.bottom {
                next.margins.bottom = v;
            }
            if let Some(v) = mp.header {
                next.margins.header = v;
            }
            if let Some(v) = mp.footer {
                next.margins.footer = v;
            }
        }
        if let Some(op) = &self.options {
            if let Some(v) = op.gridlines {
                next.options.gridlines = v;
            }
            if let Some(v) = op.headings {
                next.options.headings = v;
            }
            if let Some(v) = op.horizontal_centered {
                next.options.horizontal_centered = v;
            }
            if let Some(v) = op.vertical_centered {
                next.options.vertical_centered = v;
            }
        }
        if let Some(hp) = &self.header_footer {
            if let Some(v) = hp.different_odd_even {
                next.header_footer.different_odd_even = v;
            }
            if let Some(v) = hp.different_first {
                next.header_footer.different_first = v;
            }
            if let Some(v) = hp.scale_with_doc {
                next.header_footer.scale_with_doc = v;
            }
            if let Some(v) = hp.align_with_margins {
                next.header_footer.align_with_margins = v;
            }
            if let Some(ref v) = hp.odd_header {
                next.header_footer.odd_header = v.clone();
            }
            if let Some(ref v) = hp.odd_footer {
                next.header_footer.odd_footer = v.clone();
            }
            if let Some(ref v) = hp.even_header {
                next.header_footer.even_header = v.clone();
            }
            if let Some(ref v) = hp.even_footer {
                next.header_footer.even_footer = v.clone();
            }
            if let Some(ref v) = hp.first_header {
                next.header_footer.first_header = v.clone();
            }
            if let Some(ref v) = hp.first_footer {
                next.header_footer.first_footer = v.clone();
            }
        }
        next.validate()?;
        Ok(next)
    }
}

/// Manual row/column page break record (`<rowBreaks><brk .../></rowBreaks>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct ManualPageBreak {
    /// 0-based row or column index where the next page starts (`>= 1`).
    /// Equals the 1-based OOXML `brk/@id` after which the break occurs.
    pub index: u32,
    pub min: u32,
    pub max: u32,
    pub manual: bool,
}

impl ManualPageBreak {
    pub const fn row(index: u32) -> Self {
        Self {
            index,
            min: 0,
            max: (MAX_COLS as u32) - 1,
            manual: true,
        }
    }

    pub const fn col(index: u16) -> Self {
        Self {
            index: index as u32,
            min: 0,
            max: MAX_ROWS - 1,
            manual: true,
        }
    }
}

/// Repeat rows and/or columns stored in `_xlnm.Print_Titles`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct PrintTitlesSpec {
    pub row_range: Option<(u32, u32)>,
    pub col_range: Option<(u16, u16)>,
}

/// Deterministic timestamp for `&D` / `&[Date]` and `&T` / `&[Time]` expansion.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct HeaderFooterTimestamp {
    pub year: i32,
    pub month: u8,
    pub day: u8,
    pub hour: u8,
    pub minute: u8,
    pub second: u8,
}

impl Default for HeaderFooterTimestamp {
    fn default() -> Self {
        Self {
            year: 2026,
            month: 1,
            day: 1,
            hour: 0,
            minute: 0,
            second: 0,
        }
    }
}

impl HeaderFooterTimestamp {
    pub fn format_date(&self) -> String {
        format!("{:04}-{:02}-{:02}", self.year, self.month, self.day)
    }

    pub fn format_time(&self) -> String {
        format!("{:02}:{:02}", self.hour, self.minute)
    }
}

/// Single styled text run within a rendered header or footer section.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct HeaderFooterRun {
    pub text: String,
    pub font_name: Option<String>,
    pub font_size_pt: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub double_underline: bool,
    pub strikethrough: bool,
    #[serde(default)]
    pub superscript: bool,
    #[serde(default)]
    pub subscript: bool,
    pub color_rgb: Option<u32>,
}

/// Stands for the picture of a section (`&G`) in the text of its runs.
pub const HEADER_FOOTER_PICTURE_MARK: char = '\u{FFFC}';

impl HeaderFooterRun {
    fn same_style(&self, other: &Self) -> bool {
        self.font_name == other.font_name
            && self.font_size_pt.map(f64::to_bits) == other.font_size_pt.map(f64::to_bits)
            && self.bold == other.bold
            && self.italic == other.italic
            && self.underline == other.underline
            && self.double_underline == other.double_underline
            && self.strikethrough == other.strikethrough
            && self.superscript == other.superscript
            && self.subscript == other.subscript
            && self.color_rgb == other.color_rgb
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct FormattedHeaderFooterLine {
    pub left: String,
    pub center: String,
    pub right: String,
    pub left_runs: Vec<HeaderFooterRun>,
    pub center_runs: Vec<HeaderFooterRun>,
    pub right_runs: Vec<HeaderFooterRun>,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize, Default)]
pub struct FormattedHeaderFooter {
    pub header: FormattedHeaderFooterLine,
    pub footer: FormattedHeaderFooterLine,
}

/// Splits an OOXML header/footer template (`&L...&C...&R...`) into `(left, center, right)` raw templates.
/// Text appearing before any `&L`/`&C`/`&R` marker defaults to the Center section (Excel behavior).
pub fn parse_header_footer_sections(raw: &str) -> (String, String, String) {
    let mut left = String::new();
    let mut center = String::new();
    let mut right = String::new();

    #[derive(Clone, Copy)]
    enum Section {
        Left,
        Center,
        Right,
    }
    let mut active = Section::Center;
    let bytes = raw.as_bytes();
    let mut i = 0usize;

    while i < bytes.len() {
        if bytes[i] == b'&' && i + 1 < bytes.len() {
            let next = bytes[i + 1];
            match next {
                b'&' => {
                    let target = match active {
                        Section::Left => &mut left,
                        Section::Center => &mut center,
                        Section::Right => &mut right,
                    };
                    target.push_str("&&");
                    i += 2;
                    continue;
                }
                b'"' => {
                    let start = i;
                    i += 2;
                    while i < bytes.len() && bytes[i] != b'"' {
                        i += 1;
                    }
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                    }
                    let target = match active {
                        Section::Left => &mut left,
                        Section::Center => &mut center,
                        Section::Right => &mut right,
                    };
                    target.push_str(&raw[start..i]);
                    continue;
                }
                b'L' | b'l' => {
                    active = Section::Left;
                    i += 2;
                    continue;
                }
                b'C' | b'c' => {
                    active = Section::Center;
                    i += 2;
                    continue;
                }
                b'R' | b'r' => {
                    active = Section::Right;
                    i += 2;
                    continue;
                }
                _ => {}
            }
        }
        let ch = raw[i..].chars().next().expect("valid utf8 boundary");
        let target = match active {
            Section::Left => &mut left,
            Section::Center => &mut center,
            Section::Right => &mut right,
        };
        target.push(ch);
        i += ch.len_utf8();
    }

    (left, center, right)
}

pub fn compose_header_footer_sections(left: &str, center: &str, right: &str) -> String {
    let mut out = String::new();
    if !left.is_empty() {
        out.push_str("&L");
        out.push_str(left);
    }
    if !center.is_empty() {
        out.push_str("&C");
        out.push_str(center);
    }
    if !right.is_empty() {
        out.push_str("&R");
        out.push_str(right);
    }
    out
}

fn directory_for_path_token(file_path: Option<&str>, workbook_name: &str) -> String {
    let Some(raw) = file_path.map(str::trim).filter(|s| !s.is_empty()) else {
        return String::new();
    };
    if raw.ends_with('\\') || raw.ends_with('/') {
        return raw.to_string();
    }
    if let Some(prefix_len) = raw
        .to_ascii_lowercase()
        .strip_suffix(&workbook_name.to_ascii_lowercase())
        .map(|p| p.len())
    {
        if prefix_len > 0 && matches!(raw.as_bytes()[prefix_len - 1], b'\\' | b'/') {
            return raw[..prefix_len].to_string();
        }
    }
    let path = Path::new(raw);
    let has_xl_ext = path.extension().and_then(|e| e.to_str()).is_some_and(|e| {
        matches!(
            e.to_ascii_lowercase().as_str(),
            "xlsx" | "xlsm" | "xlsb" | "xls" | "csv" | "tsv"
        )
    });
    if has_xl_ext {
        if let Some(sep_idx) = raw.rfind(['\\', '/']) {
            return raw[..=sep_idx].to_string();
        }
        return String::new();
    }
    raw.to_string()
}

fn apply_font_spec(style: &mut HeaderFooterRun, spec: &str) {
    let (font_part, style_part) = match spec.split_once(',') {
        Some((f, s)) => (f.trim(), Some(s.trim())),
        None => (spec.trim(), None),
    };
    if !font_part.is_empty() && font_part != "-" {
        style.font_name = Some(font_part.to_string());
    }
    if let Some(st) = style_part {
        let lower = st.to_ascii_lowercase();
        if lower == "regular" || lower == "normal" {
            style.bold = false;
            style.italic = false;
        } else {
            style.bold = lower.contains("bold");
            style.italic = lower.contains("italic") || lower.contains("oblique");
        }
    }
}

fn push_run_piece(runs: &mut Vec<HeaderFooterRun>, style: &HeaderFooterRun, piece: &str) {
    if piece.is_empty() {
        return;
    }
    if let Some(last) = runs.last_mut() {
        if last.same_style(style) {
            last.text.push_str(piece);
            return;
        }
    }
    let mut next = style.clone();
    next.text = piece.to_string();
    runs.push(next);
}

struct HeaderFooterEvalCtx<'a> {
    page: u32,
    total_pages: u32,
    workbook_name: &'a str,
    sheet_name: &'a str,
    dir_path: &'a str,
    date_str: &'a str,
    time_str: &'a str,
}

fn format_single_section(
    tpl: &str,
    ctx: &HeaderFooterEvalCtx<'_>,
) -> (String, Vec<HeaderFooterRun>) {
    let mut runs: Vec<HeaderFooterRun> = Vec::new();
    let mut style = HeaderFooterRun::default();
    let mut buf = String::new();
    let bytes = tpl.as_bytes();
    let mut i = 0usize;

    let flush = |buf: &mut String, runs: &mut Vec<HeaderFooterRun>, style: &HeaderFooterRun| {
        if !buf.is_empty() {
            push_run_piece(runs, style, buf);
            buf.clear();
        }
    };

    while i < bytes.len() {
        if bytes[i] == b'&' && i + 1 < bytes.len() {
            let next = bytes[i + 1];
            match next {
                b'&' => {
                    buf.push('&');
                    i += 2;
                    continue;
                }
                b'"' => {
                    flush(&mut buf, &mut runs, &style);
                    i += 2;
                    let start = i;
                    while i < bytes.len() && bytes[i] != b'"' {
                        i += 1;
                    }
                    let spec = &tpl[start..i];
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                    }
                    apply_font_spec(&mut style, spec);
                    continue;
                }
                b'[' => {
                    if let Some(rel_end) = tpl[i + 2..].find(']') {
                        let token = &tpl[i + 2..i + 2 + rel_end];
                        i = i + 2 + rel_end + 1;
                        match token.trim().to_ascii_lowercase().as_str() {
                            "page" => buf.push_str(&ctx.page.to_string()),
                            "pages" => buf.push_str(&ctx.total_pages.to_string()),
                            "date" => buf.push_str(ctx.date_str),
                            "time" => buf.push_str(ctx.time_str),
                            "file" => buf.push_str(ctx.workbook_name),
                            "tab" => buf.push_str(ctx.sheet_name),
                            "path" => buf.push_str(ctx.dir_path),
                            "picture" => {}
                            other => {
                                buf.push_str("&[");
                                buf.push_str(other);
                                buf.push(']');
                            }
                        }
                        continue;
                    }
                }
                b'0'..=b'9' => {
                    flush(&mut buf, &mut runs, &style);
                    let start = i + 1;
                    let mut end = start;
                    while end < bytes.len() && bytes[end].is_ascii_digit() && end - start < 3 {
                        end += 1;
                    }
                    if let Ok(sz) = tpl[start..end].parse::<f64>() {
                        if sz > 0.0 {
                            style.font_size_pt = Some(sz);
                        }
                    }
                    i = end;
                    continue;
                }
                b'K' | b'k' => {
                    flush(&mut buf, &mut runs, &style);
                    i += 2;
                    if i + 6 <= bytes.len() {
                        let raw_hex = &bytes[i..i + 6];
                        if raw_hex.iter().all(u8::is_ascii_hexdigit) {
                            if let Ok(hex) = std::str::from_utf8(raw_hex) {
                                if let Ok(rgb) = u32::from_str_radix(hex, 16) {
                                    style.color_rgb = Some(rgb);
                                }
                            }
                            i += 6;
                            continue;
                        }
                        if (raw_hex[2] == b'+' || raw_hex[2] == b'-')
                            && raw_hex[0..2].iter().all(u8::is_ascii_hexdigit)
                            && raw_hex[3..6].iter().all(u8::is_ascii_digit)
                        {
                            i += 6;
                            continue;
                        }
                    }
                    continue;
                }
                b'B' | b'b' => {
                    flush(&mut buf, &mut runs, &style);
                    style.bold = !style.bold;
                    i += 2;
                    continue;
                }
                b'I' | b'i' => {
                    flush(&mut buf, &mut runs, &style);
                    style.italic = !style.italic;
                    i += 2;
                    continue;
                }
                b'U' | b'u' => {
                    flush(&mut buf, &mut runs, &style);
                    style.underline = !style.underline;
                    i += 2;
                    continue;
                }
                b'E' | b'e' => {
                    flush(&mut buf, &mut runs, &style);
                    style.double_underline = !style.double_underline;
                    i += 2;
                    continue;
                }
                b'S' | b's' => {
                    flush(&mut buf, &mut runs, &style);
                    style.strikethrough = !style.strikethrough;
                    i += 2;
                    continue;
                }
                b'X' | b'x' => {
                    flush(&mut buf, &mut runs, &style);
                    style.superscript = !style.superscript;
                    style.subscript = false;
                    i += 2;
                    continue;
                }
                b'Y' | b'y' => {
                    flush(&mut buf, &mut runs, &style);
                    style.subscript = !style.subscript;
                    style.superscript = false;
                    i += 2;
                    continue;
                }
                b'G' | b'g' => {
                    buf.push(HEADER_FOOTER_PICTURE_MARK);
                    i += 2;
                    continue;
                }
                b'O' | b'o' | b'H' | b'h' => {
                    i += 2;
                    continue;
                }
                b'P' | b'p' => {
                    buf.push_str(&ctx.page.to_string());
                    i += 2;
                    continue;
                }
                b'N' | b'n' => {
                    buf.push_str(&ctx.total_pages.to_string());
                    i += 2;
                    continue;
                }
                b'D' | b'd' => {
                    buf.push_str(ctx.date_str);
                    i += 2;
                    continue;
                }
                b'T' | b't' => {
                    buf.push_str(ctx.time_str);
                    i += 2;
                    continue;
                }
                b'F' | b'f' => {
                    buf.push_str(ctx.workbook_name);
                    i += 2;
                    continue;
                }
                b'A' | b'a' => {
                    buf.push_str(ctx.sheet_name);
                    i += 2;
                    continue;
                }
                b'Z' | b'z' => {
                    buf.push_str(ctx.dir_path);
                    i += 2;
                    continue;
                }
                _ => {
                    let ch = tpl[i + 1..].chars().next().expect("valid utf8");
                    buf.push('&');
                    buf.push(ch);
                    i += 1 + ch.len_utf8();
                    continue;
                }
            }
        }
        let ch = tpl[i..].chars().next().expect("valid utf8");
        buf.push(ch);
        i += ch.len_utf8();
    }

    flush(&mut buf, &mut runs, &style);
    let plain = runs
        .iter()
        .flat_map(|r| r.text.chars())
        .filter(|c| *c != HEADER_FOOTER_PICTURE_MARK)
        .collect();
    (plain, runs)
}

fn format_line(raw: &str, ctx: &HeaderFooterEvalCtx<'_>) -> FormattedHeaderFooterLine {
    let (l_tpl, c_tpl, r_tpl) = parse_header_footer_sections(raw);
    let (left, left_runs) = format_single_section(&l_tpl, ctx);
    let (center, center_runs) = format_single_section(&c_tpl, ctx);
    let (right, right_runs) = format_single_section(&r_tpl, ctx);
    FormattedHeaderFooterLine {
        left,
        center,
        right,
        left_runs,
        center_runs,
        right_runs,
    }
}

/// Expands header/footer formatting codes and dynamic tokens for a given page.
pub fn format_header_footer_sections(
    spec: &HeaderFooterSpec,
    page: u32,
    total_pages: u32,
    workbook_name: &str,
    sheet_name: &str,
    file_path: Option<&str>,
    now: Option<&HeaderFooterTimestamp>,
) -> FormattedHeaderFooter {
    format_header_footer_sections_with_sequence(
        spec,
        page,
        page,
        total_pages,
        workbook_name,
        sheet_name,
        file_path,
        now,
    )
}

#[allow(clippy::too_many_arguments)]
pub fn format_header_footer_sections_with_sequence(
    spec: &HeaderFooterSpec,
    page_sequence_1based: u32,
    display_page_number: u32,
    total_pages: u32,
    workbook_name: &str,
    sheet_name: &str,
    file_path: Option<&str>,
    now: Option<&HeaderFooterTimestamp>,
) -> FormattedHeaderFooter {
    let (hdr_raw, ftr_raw) = if spec.different_first && page_sequence_1based == 1 {
        (spec.first_header.as_str(), spec.first_footer.as_str())
    } else if spec.different_odd_even && page_sequence_1based.is_multiple_of(2) {
        (spec.even_header.as_str(), spec.even_footer.as_str())
    } else {
        (spec.odd_header.as_str(), spec.odd_footer.as_str())
    };
    let ts = now.copied().unwrap_or_default();
    let date_str = ts.format_date();
    let time_str = ts.format_time();
    let dir_path = directory_for_path_token(file_path, workbook_name);
    let ctx = HeaderFooterEvalCtx {
        page: display_page_number,
        total_pages,
        workbook_name,
        sheet_name,
        dir_path: &dir_path,
        date_str: &date_str,
        time_str: &time_str,
    };

    FormattedHeaderFooter {
        header: format_line(hdr_raw, &ctx),
        footer: format_line(ftr_raw, &ctx),
    }
}

/// Single calculated print page in `PrintPaginationResult`.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PrintPageSpec {
    pub page_number: u32,
    pub area_index: usize,
    pub row_range: (u32, u32),
    pub col_range: (u16, u16),
    pub repeat_rows: Option<(u32, u32)>,
    pub repeat_cols: Option<(u16, u16)>,
    pub effective_scale: f64,
}

/// Result of paginating a worksheet according to its `PageSetupSpec`, margins, breaks,
/// `Print_Area`, `Print_Titles`, and hidden rows/columns.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PrintPaginationResult {
    pub pages: Vec<PrintPageSpec>,
    pub total_pages: u32,
    pub effective_scale: f64,
    /// Size of columns on paper relative to their nominal size (see [`paper_cell_factors`]).
    pub col_factor: f64,
    /// Size of rows on paper relative to their nominal size.
    pub row_factor: f64,
    /// Room for printed row headings (width) and column headings (height), before scaling.
    pub heading_size_pt: (f64, f64),
    pub printable_width_pt: f64,
    pub printable_height_pt: f64,
    pub manual_row_breaks: Vec<u32>,
    pub manual_col_breaks: Vec<u16>,
    pub auto_row_breaks: Vec<u32>,
    pub auto_col_breaks: Vec<u16>,
}

fn sheet_content_extent(ws: &Worksheet) -> Option<((u32, u16), (u32, u16))> {
    let mut bounds = ws.used_range();
    let mut expand = |r: u32, c: u16| match &mut bounds {
        Some((tl, br)) => {
            tl.0 = tl.0.min(r);
            tl.1 = tl.1.min(c);
            br.0 = br.0.max(r);
            br.1 = br.1.max(c);
        }
        None => bounds = Some(((r, c), (r, c))),
    };
    for &(m_tl, m_br) in ws.merged_ranges() {
        expand(m_tl.row, m_tl.col);
        expand(m_br.row, m_br.col);
    }
    for tbl in ws.tables() {
        expand(tbl.range.0.row, tbl.range.0.col);
        expand(tbl.range.1.row, tbl.range.1.col);
    }
    for &coord in ws.comments().keys() {
        expand(coord.row, coord.col);
    }
    for d in ws.drawings() {
        match &d.anchor {
            AnchorKind::TwoCell { from, to, .. } => {
                expand(from.row, from.col);
                expand(to.row, to.col);
            }
            _ => {
                let (x, y, w, h) =
                    resolve_drawing_rect(ws, d, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
                for (px, py) in [(x, y), (x + w, y + h)] {
                    let at = px_to_anchor_point(ws, px, py, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
                    expand(at.row, at.col);
                }
            }
        }
    }
    for &(x, y) in ws.ink_strokes().iter().flat_map(|s| &s.points) {
        let at = px_to_anchor_point(ws, x, y, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
        expand(at.row, at.col);
    }
    bounds
}

fn visible_row_items(ws: &Worksheet, r0: u32, r1: u32, factor: f64) -> Vec<(u32, f64)> {
    let mut out = Vec::new();
    for r in r0..=r1 {
        if ws.is_row_hidden(r).unwrap_or(false) {
            continue;
        }
        let h_px = ws.get_row_height(r).unwrap_or(super::DEFAULT_ROW_HEIGHT);
        out.push((r, (h_px * PTS_PER_PX * factor).max(1.0)));
    }
    out
}

fn visible_col_items(ws: &Worksheet, c0: u16, c1: u16, factor: f64) -> Vec<(u16, f64)> {
    let mut out = Vec::new();
    for c in c0..=c1 {
        if ws.is_col_hidden(c).unwrap_or(false) {
            continue;
        }
        let w_px = ws.get_col_width(c).unwrap_or(super::DEFAULT_COL_WIDTH);
        out.push((c, (w_px * PTS_PER_PX * factor).max(1.0)));
    }
    out
}

#[derive(Debug, Clone, Copy)]
struct AxisBand {
    start: u32,
    end: u32,
    is_manual_break_before: bool,
    has_repeat: bool,
}

fn paginate_axis(
    items: &[(u32, f64)],
    manual_breaks: &BTreeSet<u32>,
    avail_pt: f64,
    scale: f64,
    repeat_size_pt: f64,
    lead_pt: f64,
    repeat_always: bool,
) -> Vec<AxisBand> {
    if items.is_empty() {
        return Vec::new();
    }
    let mut bands = Vec::new();
    let mut band_start_idx = 0usize;
    let mut accum_pt = 0.0f64;

    for i in 0..items.len() {
        let (pos, nominal_pt) = items[i];
        let size_pt = scaled_to_dots(nominal_pt, scale);
        let band_has_repeat = repeat_always || !bands.is_empty();
        let eff_repeat = if band_has_repeat { repeat_size_pt } else { 0.0 };
        let limit_pt = (avail_pt - EDGE_SPARE_PT - (eff_repeat + lead_pt) * scale).max(size_pt);

        if i > band_start_idx {
            let prev_pos = items[i - 1].0;
            let manual_hit = manual_breaks.range((prev_pos + 1)..=pos).next().is_some();
            let auto_hit = accum_pt + size_pt > limit_pt + 1e-6;
            if manual_hit || auto_hit {
                let first_band_repeat = repeat_always || !bands.is_empty();
                bands.push(AxisBand {
                    start: items[band_start_idx].0,
                    end: prev_pos,
                    is_manual_break_before: !bands.is_empty()
                        && manual_breaks
                            .range(
                                (bands.last().map(|b: &AxisBand| b.end + 1).unwrap_or(0))
                                    ..=items[band_start_idx].0,
                            )
                            .next()
                            .is_some(),
                    has_repeat: first_band_repeat,
                });
                band_start_idx = i;
                accum_pt = size_pt;
                continue;
            }
        }
        accum_pt += size_pt;
    }

    let first_band_repeat = repeat_always || !bands.is_empty();
    let is_manual = !bands.is_empty()
        && manual_breaks
            .range((bands.last().map(|b| b.end + 1).unwrap_or(0))..=items[band_start_idx].0)
            .next()
            .is_some();
    bands.push(AxisBand {
        start: items[band_start_idx].0,
        end: items[items.len() - 1].0,
        is_manual_break_before: is_manual,
        has_repeat: first_band_repeat,
    });
    bands
}

fn solve_fit_scale(
    items: &[(u32, f64)],
    manual_breaks: &BTreeSet<u32>,
    avail_pt: f64,
    repeat_size_pt: f64,
    lead_pt: f64,
    repeat_always: bool,
    target_pages: u16,
) -> f64 {
    if target_pages == 0 || items.is_empty() {
        return 1.0;
    }
    let min_manual_pages = paginate_axis(
        items,
        manual_breaks,
        f64::INFINITY,
        1.0,
        repeat_size_pt,
        lead_pt,
        repeat_always,
    )
    .len();
    let effective_target = (target_pages as usize).max(min_manual_pages);

    if paginate_axis(
        items,
        manual_breaks,
        avail_pt,
        1.0,
        repeat_size_pt,
        lead_pt,
        repeat_always,
    )
    .len()
        <= effective_target
    {
        return 1.0;
    }

    let mut lo = 0.01f64;
    let mut hi = 1.0f64;
    for _ in 0..48 {
        let mid = 0.5 * (lo + hi);
        let count = paginate_axis(
            items,
            manual_breaks,
            avail_pt,
            mid,
            repeat_size_pt,
            lead_pt,
            repeat_always,
        )
        .len();
        if count <= effective_target {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    // Excel shrinks in whole per cent only; whole dots can make the best one a step lower.
    let fits = |percent: u32| {
        paginate_axis(
            items,
            manual_breaks,
            avail_pt,
            f64::from(percent) / 100.0,
            repeat_size_pt,
            lead_pt,
            repeat_always,
        )
        .len()
            <= effective_target
    };
    let mut percent = ((lo * 100.0).ceil() as u32).clamp(10, 100);
    while percent > 10 && !fits(percent) {
        percent -= 1;
    }
    f64::from(percent) / 100.0
}

/// Computes Excel-compatible print pagination for `sheet` without scanning empty cells.
pub fn compute_print_pages(wb: &Workbook, sheet: &str) -> Result<PrintPaginationResult, GridError> {
    compute_print_pages_with_areas(wb, sheet, None)
}

/// Inclusive `(top_left, bottom_right)` cell coordinate rectangle `(r, c)`.
pub type PrintAreaBounds = ((u32, u16), (u32, u16));

/// Computes Excel-compatible print pagination for `sheet`, optionally overriding
/// `_xlnm.Print_Area` with explicit `(tl, br)` ranges (for e.g. Print Selection).
pub fn compute_print_pages_with_areas(
    wb: &Workbook,
    sheet: &str,
    areas_override: Option<&[PrintAreaBounds]>,
) -> Result<PrintPaginationResult, GridError> {
    let ws = wb.sheet(sheet)?;
    let ps = ws.page_setup();
    ps.validate()?;
    let (printable_w_pt, printable_h_pt) = ps.printable_size_points();
    let normal = &wb.styles().get(ws.normal_style_id()).font;
    let (col_factor, row_factor) = paper_cell_factors(&normal.name, normal.size);

    let content_extent = sheet_content_extent(ws);
    let has_override = areas_override.is_some_and(|a| !a.is_empty());
    let raw_print_areas = match areas_override {
        Some(custom) if !custom.is_empty() => {
            let mut v = Vec::with_capacity(custom.len());
            for &((r0, c0), (r1, c1)) in custom {
                v.push((
                    CellCoord::new(r0.min(r1), c0.min(c1))?,
                    CellCoord::new(r0.max(r1), c0.max(c1))?,
                ));
            }
            v
        }
        _ => wb.get_print_area(sheet)?,
    };
    let areas: Vec<((u32, u16), (u32, u16))> = if raw_print_areas.is_empty() {
        match content_extent {
            Some(ext) => vec![ext],
            None => Vec::new(),
        }
    } else {
        raw_print_areas
            .into_iter()
            .filter_map(|(tl, br)| {
                let r0 = tl.row.min(br.row);
                let mut r1 = tl.row.max(br.row);
                let c0 = tl.col.min(br.col);
                let mut c1 = tl.col.max(br.col);
                if r0 == 0 && r1 == MAX_ROWS - 1 {
                    if let Some((_, (cr1, _))) = content_extent {
                        r1 = cr1;
                    } else if has_override {
                        r1 = 0;
                    } else {
                        return None;
                    }
                }
                if c0 == 0 && c1 == MAX_COLS - 1 {
                    if let Some((_, (_, cc1))) = content_extent {
                        c1 = cc1;
                    } else if has_override {
                        c1 = 0;
                    } else {
                        return None;
                    }
                }
                (r0 <= r1 && c0 <= c1).then_some(((r0, c0), (r1, c1)))
            })
            .collect()
    };

    let manual_rows_all: Vec<u32> = ws.manual_row_breaks().iter().copied().collect();
    let manual_cols_all: Vec<u16> = ws.manual_col_breaks().iter().copied().collect();

    if areas.is_empty() {
        let base_scale = if ps.fit_to_page {
            1.0
        } else {
            (ps.scale as f64) / 100.0
        };
        return Ok(PrintPaginationResult {
            pages: Vec::new(),
            total_pages: 0,
            effective_scale: base_scale,
            col_factor,
            row_factor,
            heading_size_pt: (0.0, 0.0),
            printable_width_pt: printable_w_pt,
            printable_height_pt: printable_h_pt,
            manual_row_breaks: manual_rows_all,
            manual_col_breaks: manual_cols_all,
            auto_row_breaks: Vec::new(),
            auto_col_breaks: Vec::new(),
        });
    }

    let titles = wb.get_print_titles(sheet)?;
    let repeat_row_items = titles
        .row_range
        .map(|(r0, r1)| visible_row_items(ws, r0.min(r1), r0.max(r1), row_factor));
    let repeat_row_height_pt: f64 = repeat_row_items
        .as_ref()
        .map_or(0.0, |v| v.iter().map(|(_, h)| *h).sum());

    let repeat_col_items = titles
        .col_range
        .map(|(c0, c1)| visible_col_items(ws, c0.min(c1), c0.max(c1), col_factor));
    let repeat_col_width_pt: f64 = repeat_col_items
        .as_ref()
        .map_or(0.0, |v| v.iter().map(|(_, w)| *w).sum());

    let manual_col_u32: BTreeSet<u32> = ws.manual_col_breaks().iter().map(|&c| c as u32).collect();

    struct AreaData {
        row_items: Vec<(u32, f64)>,
        col_items: Vec<(u32, f64)>,
        repeat_rows_always: bool,
        repeat_cols_always: bool,
    }
    let mut prepared: Vec<AreaData> = Vec::with_capacity(areas.len());
    for ((ar0, ac0), (ar1, ac1)) in &areas {
        let row_items = visible_row_items(ws, *ar0, *ar1, row_factor);
        let col_items: Vec<(u32, f64)> = visible_col_items(ws, *ac0, *ac1, col_factor)
            .into_iter()
            .map(|(c, w)| (c as u32, w))
            .collect();
        let repeat_rows_always = titles
            .row_range
            .is_some_and(|(tr0, tr1)| tr1.max(tr0) < *ar0 || tr0.min(tr1) > *ar1);
        let repeat_cols_always = titles
            .col_range
            .is_some_and(|(tc0, tc1)| tc1.max(tc0) < *ac0 || tc0.min(tc1) > *ac1);
        prepared.push(AreaData {
            row_items,
            col_items,
            repeat_rows_always,
            repeat_cols_always,
        });
    }

    // Printed row and column headings take room beside the cells.
    let (heading_width_pt, heading_height_pt) = if ps.options.headings {
        let last_row = areas.iter().map(|&(_, (r1, _))| r1 + 1).max().unwrap_or(1);
        let digits = last_row.to_string().len().max(3) as f64;
        (
            (digits * ws.digit_px() * PTS_PER_PX + 3.6) * col_factor,
            ws.default_row_px() * PTS_PER_PX * row_factor,
        )
    } else {
        (0.0, 0.0)
    };

    let effective_scale = if ps.fit_to_page {
        let mut min_s = 1.0f64;
        for area in &prepared {
            if ps.fit_to_width > 0 {
                let sw = solve_fit_scale(
                    &area.col_items,
                    &manual_col_u32,
                    printable_w_pt,
                    repeat_col_width_pt,
                    heading_width_pt,
                    area.repeat_cols_always,
                    ps.fit_to_width,
                );
                min_s = min_s.min(sw);
            }
            if ps.fit_to_height > 0 {
                let sh = solve_fit_scale(
                    &area.row_items,
                    ws.manual_row_breaks(),
                    printable_h_pt,
                    repeat_row_height_pt,
                    heading_height_pt,
                    area.repeat_rows_always,
                    ps.fit_to_height,
                );
                min_s = min_s.min(sh);
            }
        }
        min_s
    } else {
        (ps.scale as f64) / 100.0
    };

    let mut pages = Vec::new();
    let mut auto_row_set = BTreeSet::new();
    let mut auto_col_set = BTreeSet::new();
    let mut next_page_num = ps.first_page_number.unwrap_or(1);

    for (area_index, area) in prepared.iter().enumerate() {
        let row_bands = paginate_axis(
            &area.row_items,
            ws.manual_row_breaks(),
            printable_h_pt,
            effective_scale,
            repeat_row_height_pt,
            heading_height_pt,
            area.repeat_rows_always,
        );
        let col_bands = paginate_axis(
            &area.col_items,
            &manual_col_u32,
            printable_w_pt,
            effective_scale,
            repeat_col_width_pt,
            heading_width_pt,
            area.repeat_cols_always,
        );
        if row_bands.is_empty() || col_bands.is_empty() {
            continue;
        }
        for rb in row_bands.iter().skip(1) {
            if !rb.is_manual_break_before {
                auto_row_set.insert(rb.start);
            }
        }
        for cb in col_bands.iter().skip(1) {
            if !cb.is_manual_break_before {
                auto_col_set.insert(cb.start as u16);
            }
        }

        let norm_repeat_rows = titles.row_range.map(|(a, b)| (a.min(b), a.max(b)));
        let norm_repeat_cols = titles.col_range.map(|(a, b)| (a.min(b), a.max(b)));

        let push_page =
            |pages: &mut Vec<PrintPageSpec>, next_num: &mut u32, rb: &AxisBand, cb: &AxisBand| {
                let pnum = *next_num;
                *next_num = next_num.saturating_add(1);
                pages.push(PrintPageSpec {
                    page_number: pnum,
                    area_index,
                    row_range: (rb.start, rb.end),
                    col_range: (cb.start as u16, cb.end as u16),
                    repeat_rows: if rb.has_repeat {
                        norm_repeat_rows
                    } else {
                        None
                    },
                    repeat_cols: if cb.has_repeat {
                        norm_repeat_cols
                    } else {
                        None
                    },
                    effective_scale,
                });
            };

        match ps.page_order {
            PrintOrder::DownThenOver => {
                for cb in &col_bands {
                    for rb in &row_bands {
                        push_page(&mut pages, &mut next_page_num, rb, cb);
                    }
                }
            }
            PrintOrder::OverThenDown => {
                for rb in &row_bands {
                    for cb in &col_bands {
                        push_page(&mut pages, &mut next_page_num, rb, cb);
                    }
                }
            }
        }
    }

    let total_pages = pages.len() as u32;
    Ok(PrintPaginationResult {
        pages,
        total_pages,
        effective_scale,
        col_factor,
        row_factor,
        heading_size_pt: (heading_width_pt, heading_height_pt),
        printable_width_pt: printable_w_pt,
        printable_height_pt: printable_h_pt,
        manual_row_breaks: manual_rows_all,
        manual_col_breaks: manual_cols_all,
        auto_row_breaks: auto_row_set.into_iter().collect(),
        auto_col_breaks: auto_col_set.into_iter().collect(),
    })
}

/// Formats `_xlnm.Print_Area` reference formula from one or more ranges.
pub fn format_print_area_formula(sheet: &str, areas: &[(CellCoord, CellCoord)]) -> String {
    areas
        .iter()
        .map(|&(tl, br)| super::chart::format_sheet_range_formula(sheet, tl, br))
        .collect::<Vec<_>>()
        .join(",")
}

/// Formats `_xlnm.Print_Titles` reference formula (`Sheet!$A:$B,Sheet!$1:$2`).
pub fn format_print_titles_formula(sheet: &str, titles: &PrintTitlesSpec) -> Option<String> {
    let prefix = super::chart::format_sheet_prefix(sheet);
    let mut parts = Vec::new();
    if let Some((c0, c1)) = titles.col_range {
        let lo = c0.min(c1);
        let hi = c0.max(c1);
        parts.push(format!(
            "{prefix}!${}:${}",
            super::coord::col_to_letters(lo),
            super::coord::col_to_letters(hi)
        ));
    }
    if let Some((r0, r1)) = titles.row_range {
        let lo = r0.min(r1) + 1;
        let hi = r0.max(r1) + 1;
        parts.push(format!("{prefix}!${lo}:${hi}"));
    }
    if parts.is_empty() {
        None
    } else {
        Some(parts.join(","))
    }
}

fn check_print_area_sheet(
    target: &crate::formula::SheetRefTarget,
    expected_sheet: Option<&str>,
) -> Result<(), GridError> {
    let Some(expected) = expected_sheet else {
        return Ok(());
    };
    use crate::formula::SheetRefTarget;
    match target {
        SheetRefTarget::Current => Ok(()),
        SheetRefTarget::Sheet(name) if name.to_lowercase() == expected.to_lowercase() => Ok(()),
        SheetRefTarget::Sheet(name) => Err(GridError::InvalidPageSetup(format!(
            "Print_Area references foreign sheet '{name}', expected '{expected}'"
        ))),
        SheetRefTarget::SheetRange(a, b) => Err(GridError::InvalidPageSetup(format!(
            "Print_Area cannot reference 3D sheet range '{a}:{b}'"
        ))),
        SheetRefTarget::External { workbook, sheet } => Err(GridError::InvalidPageSetup(format!(
            "Print_Area cannot reference external workbook '[{workbook}]{sheet}'"
        ))),
    }
}

fn collect_print_area_expr_checked(
    expr: &crate::formula::Expr,
    expected_sheet: Option<&str>,
    strict: bool,
    out: &mut Vec<(CellCoord, CellCoord)>,
) -> Result<(), GridError> {
    use crate::formula::Expr;
    match expr {
        Expr::Union(items) => {
            if strict && items.is_empty() {
                return Err(GridError::InvalidPageSetup(
                    "Print_Area union cannot be empty".to_string(),
                ));
            }
            for item in items {
                collect_print_area_expr_checked(item, expected_sheet, strict, out)?;
            }
        }
        Expr::CellRef { sheet, coord } => {
            check_print_area_sheet(sheet, expected_sheet)?;
            let c = CellCoord::new(coord.row, coord.col)?;
            out.push((c, c));
        }
        Expr::RangeRef { sheet, start, end } => {
            check_print_area_sheet(sheet, expected_sheet)?;
            let tl = CellCoord::new(start.row.min(end.row), start.col.min(end.col))?;
            let br = CellCoord::new(start.row.max(end.row), start.col.max(end.col))?;
            out.push((tl, br));
        }
        Expr::RowRange {
            sheet,
            start_row,
            end_row,
            ..
        } => {
            check_print_area_sheet(sheet, expected_sheet)?;
            let tl = CellCoord::new((*start_row).min(*end_row), 0)?;
            let br = CellCoord::new((*start_row).max(*end_row), MAX_COLS - 1)?;
            out.push((tl, br));
        }
        Expr::ColRange {
            sheet,
            start_col,
            end_col,
            ..
        } => {
            check_print_area_sheet(sheet, expected_sheet)?;
            let tl = CellCoord::new(0, (*start_col).min(*end_col))?;
            let br = CellCoord::new(MAX_ROWS - 1, (*start_col).max(*end_col))?;
            out.push((tl, br));
        }
        _ if strict => {
            return Err(GridError::InvalidPageSetup(
                "Print_Area must be a cell or range reference (or comma-separated union)"
                    .to_string(),
            ));
        }
        _ => {}
    }
    Ok(())
}

/// Parses `_xlnm.Print_Area` formula string into normalized `(tl, br)` rectangles.
pub fn parse_print_area_formula(formula: &str) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
    let expr = crate::formula::parser::parse_defined_name_formula(formula).map_err(|e| {
        GridError::InvalidPageSetup(format!("invalid Print_Area formula '{formula}': {e}"))
    })?;
    let mut out = Vec::new();
    collect_print_area_expr_checked(&expr, None, false, &mut out)?;
    Ok(out)
}

/// Strictly parses a user-supplied `Print_Area` string for `sheet`, accepting optional
/// matching sheet prefixes (quoted or unquoted), whole-row/whole-column ranges, and
/// comma-separated unions while rejecting foreign sheet prefixes or non-range formulas.
pub fn parse_print_area_for_sheet(
    sheet: &str,
    formula: &str,
) -> Result<Vec<(CellCoord, CellCoord)>, GridError> {
    if formula.trim().is_empty() {
        return Ok(Vec::new());
    }
    let expr = crate::formula::parser::parse_defined_name_formula(formula).map_err(|e| {
        GridError::InvalidPageSetup(format!("invalid Print_Area formula '{formula}': {e}"))
    })?;
    let mut out = Vec::new();
    collect_print_area_expr_checked(&expr, Some(sheet), true, &mut out)?;
    if out.is_empty() {
        return Err(GridError::InvalidPageSetup(format!(
            "Print_Area formula '{formula}' yielded no cell ranges"
        )));
    }
    Ok(out)
}

fn collect_print_titles_expr(expr: &crate::formula::Expr, out: &mut PrintTitlesSpec) {
    use crate::formula::Expr;
    match expr {
        Expr::Union(items) => {
            for item in items {
                collect_print_titles_expr(item, out);
            }
        }
        Expr::RowRange {
            start_row, end_row, ..
        } => {
            out.row_range = Some(((*start_row).min(*end_row), (*start_row).max(*end_row)));
        }
        Expr::ColRange {
            start_col, end_col, ..
        } => {
            out.col_range = Some(((*start_col).min(*end_col), (*start_col).max(*end_col)));
        }
        _ => {}
    }
}

/// Parses `_xlnm.Print_Titles` formula string into `PrintTitlesSpec`.
pub fn parse_print_titles_formula(formula: &str) -> Result<PrintTitlesSpec, GridError> {
    let expr = crate::formula::parser::parse_defined_name_formula(formula).map_err(|e| {
        GridError::InvalidPageSetup(format!("invalid Print_Titles formula '{formula}': {e}"))
    })?;
    let mut out = PrintTitlesSpec::default();
    collect_print_titles_expr(&expr, &mut out);
    Ok(out)
}

const fn default_view_scale() -> u16 {
    100
}

const fn default_view_true() -> bool {
    true
}

/// Generates an uppercase braced UUIDv4 GUID matching Excel `{XXXXXXXX-XXXX-4XXX-YXXX-XXXXXXXXXXXX}`.
pub fn generate_custom_view_guid() -> String {
    let mut b = [0u8; 16];
    let _ = getrandom::getrandom(&mut b);
    b[6] = (b[6] & 0x0f) | 0x40;
    b[8] = (b[8] & 0x3f) | 0x80;
    format!(
        "{{{:02X}{:02X}{:02X}{:02X}-{:02X}{:02X}-{:02X}{:02X}-{:02X}{:02X}-{:02X}{:02X}{:02X}{:02X}{:02X}{:02X}}}",
        b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7],
        b[8], b[9], b[10], b[11], b[12], b[13], b[14], b[15]
    )
}

/// Normalizes a GUID into `{UPPERCASE-HEX}` form for OOXML comparison.
pub fn normalize_custom_view_guid(raw: &str) -> String {
    let trimmed = raw.trim().trim_start_matches('{').trim_end_matches('}');
    if trimmed.is_empty() {
        generate_custom_view_guid()
    } else {
        format!("{{{}}}", trimmed.to_ascii_uppercase())
    }
}

/// Per-worksheet state captured inside a workbook Custom View (`<customSheetView>`).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct CustomSheetViewSpec {
    pub guid: String,
    pub window_view: WindowViewMode,
    #[serde(default = "default_view_scale")]
    pub scale: u16,
    #[serde(default = "default_view_true")]
    pub show_gridlines: bool,
    #[serde(default = "default_view_true")]
    pub show_headings: bool,
    #[serde(default = "default_view_true")]
    pub show_outline_symbols: bool,
    pub right_to_left: bool,
    pub freeze_panes: (u32, u16),
    pub split_panes: (u32, u16),
    pub split_active_pane: Option<String>,
    pub top_left_cell: Option<(u32, u16)>,
    pub selection: Option<(u32, u16)>,
    pub hidden_state: SheetHiddenSnapshot,
    pub auto_filter: Option<AutoFilterState>,
    pub page_setup: Option<PageSetupSpec>,
    pub manual_row_breaks: BTreeSet<u32>,
    pub manual_col_breaks: BTreeSet<u16>,
}

impl Default for CustomSheetViewSpec {
    fn default() -> Self {
        Self {
            guid: String::new(),
            window_view: WindowViewMode::Normal,
            scale: 100,
            show_gridlines: true,
            show_headings: true,
            show_outline_symbols: true,
            right_to_left: false,
            freeze_panes: (0, 0),
            split_panes: (0, 0),
            split_active_pane: None,
            top_left_cell: None,
            selection: None,
            hidden_state: SheetHiddenSnapshot::default(),
            auto_filter: None,
            page_setup: None,
            manual_row_breaks: BTreeSet::new(),
            manual_col_breaks: BTreeSet::new(),
        }
    }
}

impl CustomSheetViewSpec {
    pub fn capture_from_sheet(
        ws: &Worksheet,
        guid: &str,
        include_print_settings: bool,
        include_hidden: bool,
        scale: u16,
        top_left_cell: Option<(u32, u16)>,
        selection: Option<(u32, u16)>,
    ) -> Self {
        Self {
            guid: normalize_custom_view_guid(guid),
            window_view: ws.window_view(),
            scale: scale.clamp(10, 400),
            show_gridlines: ws.show_gridlines(),
            show_headings: ws.show_headings(),
            show_outline_symbols: true,
            right_to_left: ws.right_to_left(),
            freeze_panes: ws.freeze_panes(),
            split_panes: ws.split_panes(),
            split_active_pane: ws.split_active_pane().map(ToString::to_string),
            top_left_cell,
            selection,
            hidden_state: if include_hidden {
                ws.capture_hidden_snapshot()
            } else {
                SheetHiddenSnapshot::default()
            },
            auto_filter: if include_hidden {
                ws.auto_filter().cloned()
            } else {
                None
            },
            page_setup: if include_print_settings {
                Some(ws.page_setup().clone())
            } else {
                None
            },
            manual_row_breaks: if include_print_settings {
                ws.manual_row_breaks().clone()
            } else {
                BTreeSet::new()
            },
            manual_col_breaks: if include_print_settings {
                ws.manual_col_breaks().clone()
            } else {
                BTreeSet::new()
            },
        }
    }
}

/// Workbook-level Custom View entry (`<customWorkbookView>` + per-sheet snapshots).
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct CustomWorkbookViewSpec {
    pub name: String,
    pub guid: String,
    pub active_sheet: String,
    #[serde(default = "default_view_true")]
    pub include_print_settings: bool,
    #[serde(default = "default_view_true")]
    pub include_hidden_rows_cols_filter: bool,
    #[serde(default = "default_view_true")]
    pub show_formula_bar: bool,
    #[serde(default = "default_view_true")]
    pub show_status_bar: bool,
    #[serde(default = "default_view_true")]
    pub show_horizontal_scroll: bool,
    #[serde(default = "default_view_true")]
    pub show_vertical_scroll: bool,
    #[serde(default = "default_view_true")]
    pub show_sheet_tabs: bool,
    pub sheets: BTreeMap<String, CustomSheetViewSpec>,
}

impl Default for CustomWorkbookViewSpec {
    fn default() -> Self {
        Self {
            name: String::new(),
            guid: generate_custom_view_guid(),
            active_sheet: String::new(),
            include_print_settings: true,
            include_hidden_rows_cols_filter: true,
            show_formula_bar: true,
            show_status_bar: true,
            show_horizontal_scroll: true,
            show_vertical_scroll: true,
            show_sheet_tabs: true,
            sheets: BTreeMap::new(),
        }
    }
}

impl CustomWorkbookViewSpec {
    pub fn sheet_view_ci(&self, sheet_name: &str) -> Option<&CustomSheetViewSpec> {
        self.sheets
            .iter()
            .find(|(k, _)| k.eq_ignore_ascii_case(sheet_name))
            .map(|(_, v)| v)
    }

    pub fn rename_sheet_ci(&mut self, old_name: &str, new_name: &str) {
        if self.active_sheet.eq_ignore_ascii_case(old_name) {
            self.active_sheet = new_name.to_string();
        }
        let matched_key = self
            .sheets
            .keys()
            .find(|k| k.eq_ignore_ascii_case(old_name))
            .cloned();
        if let Some(key) = matched_key {
            if let Some(sv) = self.sheets.remove(&key) {
                self.sheets.insert(new_name.to_string(), sv);
            }
        }
    }
}
