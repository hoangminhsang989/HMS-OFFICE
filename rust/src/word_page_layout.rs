//! 1:1 Rust reconstruction of Microsoft Word 16 `PAGELAYOUT.DLL` (`16.0.20326.20318`)
//! page layout, section merge, column break, odd/even blank-page skip, vertical alignment
//! consensus, mirror/bookFold/RTL margin & gutter rotation, twips conversion, and footnote
//! break-record compatibility rules.
//!
//! Target SHA-256: `62F913E4BB851E56F10D0ACDAAEBB50075A068026635B19CE1CAAB7A1696EC76`
//! Obligations:  `OBL-WPL-001` .. `OBL-WPL-008`

use quick_xml::events::Event;
use quick_xml::Reader;
use serde::{Deserialize, Serialize};
use std::fs::File;
use std::io::{Cursor, Read};
use std::path::Path;
use thiserror::Error;
use zip::ZipArchive;

/// Exact constant from `PAGELAYOUT.DLL` (`FUN_10008b61` @ `0x10008b61`, `ev_94812acf...`).
pub const TWIPS_PER_INCH: i32 = 0x5a0; // 1440
/// Exact half-unit rounding bias from `PAGELAYOUT.DLL` (`FUN_10008b61` @ `0x10008b61`).
pub const HALF_TWIPS_PER_INCH: i64 = 0x2d0; // 720
/// Exact upper bound guard from `PAGELAYOUT.DLL` (`LD::FserrFSkipPage` @ `0x10004c6f`).
pub const MAX_SKIP_PAGE_NUMBER_EXCLUSIVE: i32 = 0x7fff_fffe;

/// Error tags reported by `PAGELAYOUT.DLL` `LD::ReportErrorTag` (`ev_df9cf86a...`, `ev_20dd231e...`, `ev_3748a4e5...`).
pub const ERR_TAG_TEXTBOX_NONZERO_JUSTIFICATION: u32 = 0x1e19_5802;
pub const ERR_TAG_EMPTY_JUSTIFICATION_SECTIONS: u32 = 0x1e19_5803;
pub const ERR_TAG_CONT_FTN_BAD_KIND: u32 = 0x1e19_57e2;
pub const ERR_TAG_MAIN_ENDED_NULL_LIST: u32 = 0x1e19_5800;
pub const ERR_TAG_MAIN_ENDED_NULL_INNER: u32 = 0x1e19_57e3;
pub const ERR_TAG_MAIN_ENDED_BAD_KIND: u32 = 0x1e19_5801;

/// Custom page-rect entry from `LD::STATE + 0x74..0x78` (`FUN_10005969` @ `0x10005989`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct CustomPageRect {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

#[derive(Debug, Error, Clone, PartialEq, Eq)]
pub enum LayoutError {
    #[error("page justification requires at least one section (PAGELAYOUT tag 0x{tag:08x})")]
    EmptyPageSections { tag: u32 },
    #[error("invalid DPI for twips conversion: {0} (must be non-zero)")]
    InvalidDpi(i32),
    #[error("I/O error reading DOCX: {0}")]
    Io(String),
    #[error("ZIP archive error reading DOCX: {0}")]
    Zip(String),
    #[error("XML parse error in {part}: {message}")]
    Xml { part: String, message: String },
    #[error("DOCX missing required part: {0}")]
    MissingPart(String),
}

/// Section break code (`CM::SEP + 0x00`, `bkc`, `ev_90d85d31...`, `ev_2851ca2f...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum SectionBreakKind {
    Continuous = 0,
    NextColumn = 1,
    #[default]
    NextPage = 2,
    EvenPage = 3,
    OddPage = 4,
}

impl SectionBreakKind {
    pub fn as_i32(self) -> i32 {
        self as i32
    }

    pub fn from_ooxml_val(val: &str) -> Self {
        match val.trim() {
            "continuous" => Self::Continuous,
            "nextColumn" => Self::NextColumn,
            "evenPage" => Self::EvenPage,
            "oddPage" => Self::OddPage,
            _ => Self::NextPage,
        }
    }
}

/// Page orientation (`CM::SEP + 0x1c6` / `DOCPROPS + 0x30`, `ev_077b45c2...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PageOrientation {
    #[default]
    Portrait = 1,
    Landscape = 2,
}

impl PageOrientation {
    pub fn as_u8(self) -> u8 {
        self as u8
    }

    /// Word 16 COM `WdOrientation`: `0 = wdOrientPortrait`, `1 = wdOrientLandscape`.
    pub fn to_word_com_enum(self) -> i32 {
        match self {
            Self::Portrait => 0,
            Self::Landscape => 1,
        }
    }
}

/// Section vertical alignment (`CM::SEP + 0x3c`, `vjc`, `ev_df9cf86a...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum VerticalJc {
    #[default]
    Top = 0,
    Center = 1,
    Both = 2,
    Bottom = 3,
}

impl VerticalJc {
    pub fn to_word_com_enum(self) -> i32 {
        self as i32
    }

    pub fn from_ooxml_val(val: &str) -> Self {
        match val.trim() {
            "center" => Self::Center,
            "both" => Self::Both,
            "bottom" => Self::Bottom,
            _ => Self::Top,
        }
    }
}

/// PTLS7 `fskalignpage` enum output of `LD::FserrGetJustificationProperties` (`0x100050d9`).
/// Note swapped numeric mapping vs `VerticalJc`: `Top=0`, `Both=1`, `Center=2`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum PageAlignKind {
    Top = 0,
    Both = 1,
    Center = 2,
}

/// Gutter side output of `FUN_10005d40` (`0x10005d40`, `ev_077b45c2...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum GutterSide {
    Horizontal = 0,
    Top = 1,
    Bottom = 2,
}

/// Mirror of `CM::SEP` fields inspected in `PAGELAYOUT.DLL` (`ev_64c393af...`, `ev_779266ec...`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SectionProps {
    /// `+0x00`: section break code (`bkc`).
    pub bkc: SectionBreakKind,
    /// `+0x04`: paper size code (`0` = wildcard).
    pub paper_code: u8,
    /// `+0x08`: page width in twips (`12240` = 8.5 in Letter).
    pub xa_page: i32,
    /// `+0x0c`: page height in twips (`15840` = 11.0 in Letter).
    pub ya_page: i32,
    /// `+0x10`: left/inside margin in twips.
    pub dxa_left: i32,
    /// `+0x14`: right/outside margin in twips.
    pub dxa_right: i32,
    /// `+0x18`: top margin in twips (negative = exact fixed height; abs used for geometry).
    pub dya_top: i32,
    /// `+0x1c`: bottom margin in twips (negative = exact fixed height; abs used for geometry).
    pub dya_bottom: i32,
    /// `+0x20`: binding gutter in twips.
    pub dza_gutter: i32,
    /// `+0x24`: column count minus 1 (`0` = 1 column, `1` = 2 columns).
    pub ccol_m1: i16,
    /// `+0x30`: page geometry property checked in `FCanMergeSectL` (tracks `xa_page` for OOXML).
    pub prop_30: i32,
    /// `+0x38`: PTLS7 flow direction flags (`bit 1 = 0x2` vertical/flipped flow).
    pub fswdir: u32,
    /// `+0x3c`: vertical page alignment (`vjc`).
    pub vjc: VerticalJc,
    /// `+0x1b0`: right-side RTL gutter flag (`<w:rtlGutter/>`, verified live against Word 16
    /// `D1`–`D9`/`Q1`–`Q12`; serialized as `f_bidi` for JSON compatibility with alias `f_rtl_gutter`).
    #[serde(default, alias = "f_rtl_gutter")]
    pub f_bidi: bool,
    /// `+0x1b4`: left border inset in twips.
    pub dxa_left_border: i32,
    /// `+0x1b8`: right border inset in twips.
    pub dxa_right_border: i32,
    /// `+0x1c6`: page orientation (`1` = Portrait, `2` = Landscape).
    pub orient: PageOrientation,
}

impl Default for SectionProps {
    fn default() -> Self {
        Self {
            bkc: SectionBreakKind::NextPage,
            paper_code: 0,
            xa_page: 12240,
            ya_page: 15840,
            dxa_left: 1440,
            dxa_right: 1440,
            dya_top: 1440,
            dya_bottom: 1440,
            dza_gutter: 0,
            ccol_m1: 0,
            prop_30: 12240,
            fswdir: 0,
            vjc: VerticalJc::Top,
            f_bidi: false,
            dxa_left_border: 0,
            dxa_right_border: 0,
            orient: PageOrientation::Portrait,
        }
    }
}

/// Mirror of `LD::DOCPROPS` & `LD::STATE` flags inspected in `PAGELAYOUT.DLL` (`ev_5003f192...`, `ev_779266ec...`).
///
/// Verified against `FUN_10005b1e` (`0x10005c34` vs `0x10005c62`) AND live Word 16 COM:
/// - `DOCPROPS + 0x2d` (`mirror_margins`): swaps inside/outside margins AND gutter on even pages.
/// - `DOCPROPS + 0x2c` (`facing_gutter_only` / `book_fold`): gutter-only facing swap on even pages.
/// - `DOCPROPS + 0x2e` (`book_fold_rev`): reverses odd/even parity inside `STATE + 0x20` two-up mode.
/// - `STATE + 0x20` (`two_pages_per_sheet`): enabled by `<w:printTwoOnOne/>`, `<w:bookFoldPrinting/>`,
///   and `<w:bookFoldRevPrinting/>`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DocLayoutProps {
    /// `STATE + 0x20`: two pages per sheet / booklet fold sheet mode.
    #[serde(default)]
    pub two_pages_per_sheet: bool,
    /// `DOCPROPS + 0x2d`: `<w:mirrorMargins/>` (swaps left/right margins + gutter on even pages).
    #[serde(default)]
    pub mirror_margins: bool,
    /// `DOCPROPS + 0x2c`: `<w:bookFoldPrinting/>` facing flag (paired with `two_pages_per_sheet` for booklet DOCX).
    #[serde(default)]
    pub book_fold: bool,
    /// `DOCPROPS + 0x2c`: explicit gutter-only facing swap flag (without setting `two_pages_per_sheet`).
    #[serde(default)]
    pub facing_gutter_only: bool,
    /// `DOCPROPS + 0x2e`: `<w:bookFoldRevPrinting/>` (reverses odd/even parity in `STATE + 0x20` mode).
    #[serde(default)]
    pub book_fold_rev: bool,
    /// `DOCPROPS + 0x2f`: `<w:gutterAtTop/>`.
    #[serde(default)]
    pub gutter_at_top: bool,
    /// `DOCPROPS + 0x30`: base document orientation (`1` = Portrait, `2` = Landscape).
    #[serde(default)]
    pub doc_orient: PageOrientation,
    /// `STATE + 0x38 + 0x03`: disable horizontal gutter adjustment compat flag.
    #[serde(default)]
    pub compat_no_horiz_gutter: bool,
    /// `STATE + 0x38 + 0x38`: swap rotated gutter side compat flag (`FUN_10005d40` param_5).
    #[serde(default)]
    pub compat_swap_gutter: bool,
    /// `STATE + 0x58`: horizontal DPI (`1440` = twips identity).
    #[serde(default = "default_twips_dpi")]
    pub dpi_x: i32,
    /// `STATE + 0x5c`: vertical DPI (`1440` = twips identity).
    #[serde(default = "default_twips_dpi")]
    pub dpi_y: i32,
    /// `STATE + 0x80`: enable custom page-rect array (`FUN_10005969` @ `0x10005989`).
    #[serde(default)]
    pub use_custom_page_rects: bool,
    /// `STATE + 0x74..0x78`: custom page-rect array in twips (empty falls back to `(100, 0, 100, 0)`).
    #[serde(default)]
    pub custom_page_rects: Vec<CustomPageRect>,
    /// `STATE + 0xfc`: selected index into `custom_page_rects` (clamped to last element when out of range).
    #[serde(default)]
    pub custom_page_rect_index: usize,
    /// `STATE + 0x84`: textbox top margin override.
    #[serde(default)]
    pub textbox_top_override: i32,
}

fn default_twips_dpi() -> i32 {
    TWIPS_PER_INCH
}

impl Default for DocLayoutProps {
    fn default() -> Self {
        Self {
            two_pages_per_sheet: false,
            mirror_margins: false,
            book_fold: false,
            facing_gutter_only: false,
            book_fold_rev: false,
            gutter_at_top: false,
            doc_orient: PageOrientation::Portrait,
            compat_no_horiz_gutter: false,
            compat_swap_gutter: false,
            dpi_x: TWIPS_PER_INCH,
            dpi_y: TWIPS_PER_INCH,
            use_custom_page_rects: false,
            custom_page_rects: Vec::new(),
            custom_page_rect_index: 0,
            textbox_top_override: 0,
        }
    }
}

/// Inputs to `LD::FserrFSkipPage` (`0x10004c6f`, `ev_90d85d31...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct PageSkipState {
    pub page_number: u32,
    pub is_textbox: bool,
    pub suppress_skip: bool,
    pub force_parity_enabled: bool,
    pub forced_parity: u8,
}

/// Result of `LD::FserrGetJustificationProperties` (`0x100050d9`, `ev_df9cf86a...`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct VerticalPageAlignmentResult {
    pub align: PageAlignKind,
    pub bottom_align: bool,
    /// Non-null (`0x1e195802`) when `STATE+0xa5` (textbox mode) has non-zero alignment (`0x10005264`).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub reported_error_tag: Option<u32>,
}

/// Printable box & page dimensions computed by `LD::FserrGetPageDimensions` (`0x1000562f`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct PageDimensionsResult {
    pub fswdir: u32,
    pub is_horizontal_flow: bool,
    pub page_width: i32,
    pub page_height: i32,
    pub content_left: i32,
    pub content_top: i32,
    pub content_right: i32,
    pub content_bottom: i32,
    pub content_width: i32,
    pub content_height: i32,
    pub gutter_side: GutterSide,
}

/// Obligation `OBL-WPL-001` — `PAGELAYOUT.DLL` @ `0x10004c4c` (`LD::FPaperCodesEq`).
/// Evidence: `ev_c57925eb974285d49aaf4be2c451801372153c3fcc71742a2e9198fee776d252`.
///
/// Exact compiled semantics: returns `false` when codes are equal OR either code is `0`;
/// returns `true` when both are non-zero and unequal (paper mismatch).
pub fn paper_codes_mismatch(code_a: u16, code_b: u16) -> bool {
    !(code_a == code_b || code_a == 0 || code_b == 0)
}

/// Obligation `OBL-WPL-002` — `PAGELAYOUT.DLL` @ `0x10004bd1` (`LD::FCanMergeSectL`).
/// Evidence: `ev_64c393af79ad68eddb21fc0a72ab72fd7e72cf72e9934a26e21eea1e6ecdc4fd`,
///           `ev_9709c94170263540a3317c01d8777c2add3c969f750c4b7b28701824c453d289`.
pub fn can_merge_sections(prev: &SectionProps, next: &SectionProps, allow_diff_cols: bool) -> bool {
    let mismatch = (!allow_diff_cols && prev.ccol_m1 != next.ccol_m1)
        || prev.orient != next.orient
        || paper_codes_mismatch(u16::from(prev.paper_code), u16::from(next.paper_code))
        || prev.fswdir != next.fswdir
        || prev.prop_30 != next.prop_30
        || prev.ya_page != next.ya_page;
    !mismatch
}

/// Obligation `OBL-WPL-003` — `PAGELAYOUT.DLL` @ `0x10004c31` (`LD::FColumnSectionBreak`).
/// Evidence: `ev_2851ca2f716991fdab4d6d5507bb128b30b00b9fb249c191bb932de5ec24efb2`.
pub fn is_column_section_break(sep: &SectionProps) -> bool {
    sep.bkc == SectionBreakKind::NextColumn && sep.ccol_m1 >= 1
}

/// Obligation `OBL-WPL-004` — `PAGELAYOUT.DLL` @ `0x10004c6f` (`LD::FserrFSkipPage`).
/// Evidence: `ev_90d85d315cd79bf6f1af35f6cba5a479b3285336b2c6f2b6edfd7afd8d532548`,
///           `ev_70b0fcb241cf5aadba1a8626490077b1b7b8a60c48bbbface75adbc93aaa34fd`.
pub fn should_skip_blank_page(bkc: SectionBreakKind, state: &PageSkipState) -> bool {
    if state.is_textbox {
        return false;
    }
    let signed_page = state.page_number as i32;
    if signed_page >= MAX_SKIP_PAGE_NUMBER_EXCLUSIVE || state.suppress_skip {
        return false;
    }
    let parity = (state.page_number & 1) as u8; // 0 = even, 1 = odd
    let break_requires_skip = if parity == 0 {
        bkc == SectionBreakKind::OddPage
    } else {
        bkc == SectionBreakKind::EvenPage
    };
    break_requires_skip || (state.force_parity_enabled && state.forced_parity != parity)
}

/// Obligation `OBL-WPL-005` — `PAGELAYOUT.DLL` @ `0x100050d9` (`LD::FserrGetJustificationProperties`).
/// Evidence: `ev_df9cf86a169e312d5e729850fd27222386e8b4bc564cad544bef3853335a46f9`.
pub fn resolve_vertical_alignment(
    page_sections: &[SectionProps],
    next_section: Option<&SectionProps>,
    not_at_doc_end: bool,
) -> Result<VerticalPageAlignmentResult, LayoutError> {
    resolve_vertical_alignment_for_flow(page_sections, next_section, not_at_doc_end, false)
}

/// Full `LD::FserrGetJustificationProperties` (`0x100050d9`) including `STATE+0xa5` textbox
/// diagnostic tag `0x1e195802` (`0x10005264..0x10005281`).
pub fn resolve_vertical_alignment_for_flow(
    page_sections: &[SectionProps],
    next_section: Option<&SectionProps>,
    not_at_doc_end: bool,
    is_textbox: bool,
) -> Result<VerticalPageAlignmentResult, LayoutError> {
    if page_sections.is_empty() {
        return Err(LayoutError::EmptyPageSections {
            tag: ERR_TAG_EMPTY_JUSTIFICATION_SECTIONS,
        });
    }

    let mut align = PageAlignKind::Top;
    let mut bottom_align = false;

    let mut apply_vjc = |idx: usize, vjc: VerticalJc| match vjc {
        VerticalJc::Top => {
            align = PageAlignKind::Top;
        }
        VerticalJc::Center => {
            if idx == 0 || align == PageAlignKind::Center {
                align = PageAlignKind::Center;
            } else {
                align = PageAlignKind::Top;
            }
        }
        VerticalJc::Both => {
            if idx == 0 || align == PageAlignKind::Both {
                align = PageAlignKind::Both;
            } else {
                align = PageAlignKind::Top;
            }
        }
        VerticalJc::Bottom => {
            align = PageAlignKind::Top;
            bottom_align = true;
        }
    };

    for (idx, sec) in page_sections.iter().enumerate() {
        apply_vjc(idx, sec.vjc);
    }

    // Lookahead to next section when not_at_doc_end != 0 and next section is continuous (bkc == 0)
    if not_at_doc_end {
        if let Some(nxt) = next_section {
            if nxt.bkc == SectionBreakKind::Continuous {
                apply_vjc(page_sections.len(), nxt.vjc);
            }
        }
    }

    let reported_error_tag = if is_textbox && (align != PageAlignKind::Top || bottom_align) {
        Some(ERR_TAG_TEXTBOX_NONZERO_JUSTIFICATION)
    } else {
        None
    };

    Ok(VerticalPageAlignmentResult {
        align,
        bottom_align,
        reported_error_tag,
    })
}

/// Obligation `OBL-WPL-006` — `PAGELAYOUT.DLL` @ `0x10005d40` (`FUN_10005d40`, 0 callees leaf).
/// Evidence: `ev_077b45c200cc9eb005f374f02423acaace13e2aa5732033a9b523a09c0936181`,
///           `ev_fec148a9e7db3b9a4afffee5abfdcdc37a2aa76f3a73d8535b98e47b32d569de`.
pub fn resolve_gutter_side(
    doc_orient: PageOrientation,
    sec_orient: PageOrientation,
    gutter_at_top: bool,
    dza_gutter: i32,
    compat_swap_gutter: bool,
) -> GutterSide {
    let p1 = doc_orient.as_u8();
    let p2 = sec_orient.as_u8();
    if !gutter_at_top {
        if p2 != p1 {
            if dza_gutter != 0 {
                if !compat_swap_gutter {
                    if p2 == 2 {
                        return if p1 == 1 {
                            GutterSide::Top
                        } else {
                            GutterSide::Bottom
                        };
                    }
                } else if p2 == 1 && p1 == 2 {
                    return GutterSide::Top;
                }
            }
            return GutterSide::Bottom;
        }
    } else if p2 == p1 {
        return GutterSide::Top;
    }
    GutterSide::Horizontal
}

/// Obligation `OBL-WPL-007` helper — `PAGELAYOUT.DLL` @ `0x10005f55` (`LD::FFacingPages`).
/// Evidence: `ev_5003f1926dfc42fcb04ae254ebf9aef70c0ad08698ba506ffbe983e69278de19`.
/// Returns `DOCPROPS+0x2c || DOCPROPS+0x2d`.
pub fn is_facing_pages(doc: &DocLayoutProps) -> bool {
    doc.mirror_margins || doc.facing_gutter_only || doc.book_fold
}

/// Obligation `OBL-WPL-007` helper — `PAGELAYOUT.DLL` @ `0x10008b61` (`FUN_10008b61`).
/// Evidence: `ev_94812acf6f885ea098e5b6de233db6c3eb4ff2c244eef14df2d25e9f94bfe8cc`.
///
/// Exact 64-bit signed arithmetic with half-away-from-zero rounding (`±720 / 1440`)
/// and saturating clamp to `i32::MIN..=i32::MAX`.
pub fn twips_to_device_units(twips: i32, dpi: i32) -> Result<i32, LayoutError> {
    if dpi == 0 {
        return Err(LayoutError::InvalidDpi(dpi));
    }
    if twips == 0 {
        return Ok(0);
    }
    if dpi == TWIPS_PER_INCH {
        return Ok(twips);
    }
    let bias: i64 = if (twips ^ dpi ^ TWIPS_PER_INCH) < 0 {
        -HALF_TWIPS_PER_INCH
    } else {
        HALF_TWIPS_PER_INCH
    };
    let prod = i64::from(twips) * i64::from(dpi) + bias;
    let q = prod / i64::from(TWIPS_PER_INCH);
    Ok(q.clamp(i64::from(i32::MIN), i64::from(i32::MAX)) as i32)
}

/// Obligation `OBL-WPL-007` helper — `PAGELAYOUT.DLL` @ `0x10005b1e` (`FUN_10005b1e`).
/// Evidence: `ev_779266ec1b508b8bbea698d08fced443073f5bb9163ca9317f05cf3e38bcae7a`.
pub fn compute_horizontal_margins(
    sep: &SectionProps,
    doc: &DocLayoutProps,
    is_odd_page: bool,
    is_textbox: bool,
) -> (i32, i32) {
    let xa_page = sep.xa_page;
    let mut left_border = sep.dxa_left_border;
    let base_right_edge = xa_page.wrapping_sub(sep.dxa_right);
    let mut left_edge = sep.dxa_left;
    let inner_left_minus_border = left_edge.wrapping_sub(left_border);
    let right_border = sep.dxa_right_border;
    let inner_right_minus_border = sep.dxa_right.wrapping_sub(right_border);
    let mut right_edge = base_right_edge;

    if is_textbox {
        return (left_edge, right_edge);
    }

    let gutter = sep.dza_gutter;
    if !doc.two_pages_per_sheet {
        let gutter_side = resolve_gutter_side(
            doc.doc_orient,
            sep.orient,
            doc.gutter_at_top,
            gutter,
            doc.compat_swap_gutter,
        );
        if gutter_side != GutterSide::Horizontal {
            return (left_edge, right_edge);
        }
        if (sep.fswdir & 2) == 0 {
            if doc.compat_no_horiz_gutter {
                return (left_edge, right_edge);
            }
            if !is_odd_page {
                // DOCPROPS+0x2d (`mirror_margins`): swaps left/right margins + gutter on even pages
                // (verified against FUN_10005b1e @ 0x10005c34 & live Word 16 adv_09 / mirror_sec1_even).
                if doc.mirror_margins {
                    if !sep.f_bidi {
                        right_edge = xa_page
                            .wrapping_sub(right_border)
                            .wrapping_sub(gutter)
                            .wrapping_sub(inner_left_minus_border);
                    } else {
                        right_edge = xa_page
                            .wrapping_sub(right_border)
                            .wrapping_sub(inner_left_minus_border);
                        left_border = left_border.wrapping_add(gutter);
                    }
                    left_edge = inner_right_minus_border.wrapping_add(left_border);
                    return (left_edge, right_edge);
                }
                // DOCPROPS+0x2c (`facing_gutter_only` / `book_fold`): gutter-only facing swap
                // without swapping left/right margins (FUN_10005b1e @ 0x10005c62).
                if doc.facing_gutter_only || doc.book_fold {
                    if sep.f_bidi {
                        left_edge = left_edge.wrapping_add(gutter);
                        right_edge = base_right_edge;
                    } else {
                        right_edge = base_right_edge.wrapping_sub(gutter);
                    }
                    return (left_edge, right_edge);
                }
            }
            if !sep.f_bidi {
                left_edge = left_edge.wrapping_add(gutter);
                return (left_edge, right_edge);
            }
            right_edge = base_right_edge.wrapping_sub(gutter);
            (left_edge, right_edge)
        } else {
            // Vertical/flipped text flow (`fswdir & 2 != 0`)
            if !is_odd_page {
                if doc.mirror_margins {
                    left_edge = left_border
                        .wrapping_add(gutter)
                        .wrapping_add(inner_right_minus_border);
                    right_edge = xa_page
                        .wrapping_sub(right_border)
                        .wrapping_sub(inner_left_minus_border);
                    return (left_edge, right_edge);
                }
                if doc.facing_gutter_only || doc.book_fold {
                    left_edge = left_edge.wrapping_add(gutter);
                    return (left_edge, right_edge);
                }
            }
            right_edge = base_right_edge.wrapping_sub(gutter);
            (left_edge, right_edge)
        }
    } else {
        if sep.orient != PageOrientation::Landscape {
            return (left_edge, right_edge);
        }
        let mut odd = is_odd_page;
        if doc.book_fold_rev {
            odd = !odd;
        }
        if (sep.fswdir & 2) != 0 {
            odd = !odd;
        }
        if !odd {
            right_edge = base_right_edge.wrapping_sub(gutter);
            return (left_edge, right_edge);
        }
        left_edge = left_border
            .wrapping_add(gutter)
            .wrapping_add(inner_right_minus_border);
        right_edge = xa_page
            .wrapping_sub(right_border)
            .wrapping_sub(inner_left_minus_border);
        (left_edge, right_edge)
    }
}

/// Obligation `OBL-WPL-007` helper — `PAGELAYOUT.DLL` @ `0x10005c9d` (`FUN_10005c9d`).
/// Evidence: `ev_8fac928bab7a57759711d3fd74f25db0f6f73f3ae702ccc884cfd7341b305855`.
pub fn compute_vertical_margins(
    sep: &SectionProps,
    doc: &DocLayoutProps,
    is_odd_page: bool,
    is_textbox: bool,
) -> (i32, i32) {
    // Exact Word 16 x86 rule (`0x10005caa..0x10005cb7`, `cdq; xor; sub`):
    // negative top/bottom margins represent exact fixed height; geometry takes two's-complement
    // wrapping absolute value (`i32::MIN.wrapping_abs() == i32::MIN`).
    let mut top_edge = sep.dya_top.wrapping_abs();
    let bottom_abs = sep.dya_bottom.wrapping_abs();
    let ya_page = sep.ya_page;
    let mut bottom_edge = ya_page.wrapping_sub(bottom_abs);
    let gutter = sep.dza_gutter;
    let gutter_side = resolve_gutter_side(
        doc.doc_orient,
        sep.orient,
        doc.gutter_at_top,
        gutter,
        doc.compat_swap_gutter,
    );

    if !doc.two_pages_per_sheet || sep.orient != PageOrientation::Portrait || is_textbox {
        match gutter_side {
            GutterSide::Top => {
                top_edge = top_edge.wrapping_add(gutter);
            }
            GutterSide::Bottom => {
                bottom_edge = bottom_edge.wrapping_sub(gutter);
            }
            GutterSide::Horizontal => {}
        }
    } else if !is_odd_page {
        bottom_edge = bottom_edge.wrapping_sub(gutter);
    } else {
        let orig_top = top_edge;
        top_edge = bottom_abs.wrapping_add(gutter);
        bottom_edge = ya_page.wrapping_sub(orig_top);
    }

    (top_edge, bottom_edge)
}

/// Obligation `OBL-WPL-007` — `PAGELAYOUT.DLL` @ `0x1000562f` (`LD::FserrGetPageDimensions`)
/// & `0x10005969` (`FUN_10005969`).
/// Evidence: `ev_ef2dd5fd72dc843a0d709f1128aec235d971d3e77508f3911708b9922df53204`,
///           `ev_4c5b804a1c4bde99a6c7fc79ece34fa7e76d57aa203fdbe308aa32030a97d756`,
///           `ev_779266ec1b508b8bbea698d08fced443073f5bb9163ca9317f05cf3e38bcae7a`,
///           `ev_8fac928bab7a57759711d3fd74f25db0f6f73f3ae702ccc884cfd7341b305855`.
///
/// Computes pre-`PTLS7::FsTransformRectangle` page box and printable content rectangle
/// (matching `FUN_10005969`, including `STATE+0x80 != 0` custom page-rect array & `(100,0,100,0)`
/// fallback, plus `FserrGetPageDimensions` `0x10005735`/`0x10005761` wrapping-sub clamp).
pub fn compute_page_dimensions(
    sep: &SectionProps,
    doc: &DocLayoutProps,
    page_number: u32,
    is_textbox: bool,
) -> Result<PageDimensionsResult, LayoutError> {
    let (page_width, page_height, content_left, content_top, content_right, content_bottom) = if doc
        .use_custom_page_rects
    {
        // Exact `FUN_10005969` (`0x10005989..0x10005a53`) `STATE+0x80 != 0` branch:
        // select `custom_rects[idx]` if `idx < len`, else last rect if non-empty,
        // else fallback `(left=100, top=0, right=100, bottom=0)`; `page_width=right, page_height=bottom`.
        let selected = if doc.custom_page_rect_index < doc.custom_page_rects.len() {
            Some(doc.custom_page_rects[doc.custom_page_rect_index])
        } else {
            doc.custom_page_rects.last().copied()
        };
        if let Some(rect) = selected {
            let c_left = twips_to_device_units(rect.left, doc.dpi_x)?;
            let c_top = twips_to_device_units(rect.top, doc.dpi_y)?;
            let c_right = twips_to_device_units(rect.right, doc.dpi_x)?;
            let c_bottom = twips_to_device_units(rect.bottom, doc.dpi_y)?;
            (c_right, c_bottom, c_left, c_top, c_right, c_bottom)
        } else {
            // Validate DPI even on fallback? Binary does NOT call FUN_10008b61 on empty fallback!
            (100, 0, 100, 0, 100, 0)
        }
    } else {
        let pw = twips_to_device_units(sep.xa_page, doc.dpi_x)?;
        let ph = twips_to_device_units(sep.ya_page, doc.dpi_y)?;
        let is_odd_page = (page_number & 1) != 0;

        let (h_left_tw, h_right_tw) = compute_horizontal_margins(sep, doc, is_odd_page, is_textbox);
        let (v_top_tw, v_bottom_tw) = compute_vertical_margins(sep, doc, is_odd_page, is_textbox);

        let c_left = twips_to_device_units(h_left_tw, doc.dpi_x)?;
        let c_right = twips_to_device_units(h_right_tw, doc.dpi_x)?;
        let mut c_top = twips_to_device_units(v_top_tw, doc.dpi_y)?;
        let c_bottom = twips_to_device_units(v_bottom_tw, doc.dpi_y)?;
        if is_textbox {
            c_top = doc.textbox_top_override;
        }
        (pw, ph, c_left, c_top, c_right, c_bottom)
    };

    // Exact x86 clamp from FserrGetPageDimensions (`0x10005735`, `0x10005761`, `sub; test; cmovle`):
    // two's-complement wrapping subtraction clamped `< 1 -> 0`.
    let raw_w = content_right.wrapping_sub(content_left);
    let content_width = if raw_w < 1 { 0 } else { raw_w };
    let raw_h = content_bottom.wrapping_sub(content_top);
    let content_height = if raw_h < 1 { 0 } else { raw_h };

    let gutter_side = resolve_gutter_side(
        doc.doc_orient,
        sep.orient,
        doc.gutter_at_top,
        sep.dza_gutter,
        doc.compat_swap_gutter,
    );

    Ok(PageDimensionsResult {
        fswdir: sep.fswdir,
        is_horizontal_flow: ((sep.fswdir >> 1) & 1) == 0,
        page_width,
        page_height,
        content_left,
        content_top,
        content_right,
        content_bottom,
        content_width,
        content_height,
        gutter_side,
    })
}

/// Safe Rust representation of `PTLS7::fsbreakrecpage` / `fsbreakrecsection` chain
/// (`PAGELAYOUT.DLL` @ `0x10004495`, `0x10005f15`, `0x10005f71`, `ev_f7163340...`, `ev_20dd231e...`, `ev_3748a4e5...`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SectionBreakInner {
    /// `+0x04`: `0` indicates main story has ended.
    pub main_story_remaining: i32,
    /// `+0x1c`: non-zero indicates footnotes continue onto next page.
    pub continuing_footnotes: i32,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SectionBreakRecord {
    /// `+0x00`: section break kind (`0` expected by compat clients).
    pub kind: i32,
    /// `+0x04`: optional nested section record (used when `page_kind != 0`).
    pub nested: Option<Box<SectionBreakRecord>>,
    /// `+0x04` -> `*inner`: optional inner payload (used when `kind == 0`).
    pub inner_list: Option<Option<SectionBreakInner>>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PageBreakRecord {
    /// `+0x00`: page break kind (`0` = direct section record, non-zero = indirect nested).
    pub page_kind: i32,
    /// `+0x08` -> `+0x04`: optional root section break record.
    pub section_record: Option<SectionBreakRecord>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct BreakCompatOutcome {
    pub value: bool,
    pub reported_error_tag: Option<u32>,
}

/// Obligation `OBL-WPL-008` helper — `PAGELAYOUT.DLL` @ `0x10004495` (`LD::PfsbrsectFromFsbrpg`).
/// Evidence: `ev_f716334001142c34d161f5b67ca544475c7be8548bd7e3bd396a19436206ce95`.
pub fn extract_section_break_record(page: Option<&PageBreakRecord>) -> Option<&SectionBreakRecord> {
    let pg = page?;
    let root = pg.section_record.as_ref()?;
    if pg.page_kind == 0 {
        Some(root)
    } else {
        root.nested.as_deref()
    }
}

/// Obligation `OBL-WPL-008` — `PAGELAYOUT.DLL` @ `0x10005f15` (`LD::FContFtns_CompatClient`).
/// Evidence: `ev_20dd231e56f5dfdd7c2c29328819a9ac459b6bd4b52d9f74049018d4533e8e79`.
pub fn has_continuing_footnotes(page: Option<&PageBreakRecord>) -> BreakCompatOutcome {
    let Some(sect) = extract_section_break_record(page) else {
        return BreakCompatOutcome {
            value: false,
            reported_error_tag: None,
        };
    };
    let tag = if sect.kind != 0 {
        Some(ERR_TAG_CONT_FTN_BAD_KIND)
    } else {
        None
    };
    let value = match sect.inner_list.as_ref() {
        Some(Some(inner)) => inner.continuing_footnotes != 0,
        _ => false,
    };
    BreakCompatOutcome {
        value,
        reported_error_tag: tag,
    }
}

/// Obligation `OBL-WPL-008` — `PAGELAYOUT.DLL` @ `0x10005f71` (`LD::FMainEnded_CompatClient`).
/// Evidence: `ev_3748a4e5971b1bef360eafc6c0a10b8c0fb28c45558701ca0b6f1cc3b9d55b11`.
pub fn has_main_story_ended(page: Option<&PageBreakRecord>) -> BreakCompatOutcome {
    let Some(sect) = extract_section_break_record(page) else {
        return BreakCompatOutcome {
            value: false,
            reported_error_tag: None,
        };
    };
    if sect.kind != 0 {
        return BreakCompatOutcome {
            value: false,
            reported_error_tag: Some(ERR_TAG_MAIN_ENDED_BAD_KIND),
        };
    }
    match sect.inner_list.as_ref() {
        None => BreakCompatOutcome {
            value: false,
            reported_error_tag: Some(ERR_TAG_MAIN_ENDED_NULL_LIST),
        },
        Some(None) => BreakCompatOutcome {
            value: false,
            reported_error_tag: Some(ERR_TAG_MAIN_ENDED_NULL_INNER),
        },
        Some(Some(inner)) => BreakCompatOutcome {
            value: inner.main_story_remaining == 0,
            reported_error_tag: None,
        },
    }
}

/// Paginated section evaluation matching Word 16 COM `Section` pagination telemetry.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct EvaluatedSectionLayout {
    pub section_index: usize,
    pub section_start_enum: i32,
    pub orientation: i32,
    pub page_width_pt: f64,
    pub page_height_pt: f64,
    pub top_margin_pt: f64,
    pub bottom_margin_pt: f64,
    pub left_margin_pt: f64,
    pub right_margin_pt: f64,
    pub gutter_pt: f64,
    pub gutter_pos_enum: i32,
    pub mirror_margins: i32,
    pub book_fold_printing: i32,
    pub book_fold_rev_printing: i32,
    pub two_pages_on_one: i32,
    pub vertical_alignment_enum: i32,
    pub text_columns_count: i32,
    pub start_physical_page: u32,
    pub start_adjusted_page: u32,
    pub start_column: i32,
    pub merged_with_previous: bool,
    pub column_break_in_place: bool,
    pub skipped_blank_page: bool,
    pub dimensions_twips: PageDimensionsResult,
    pub page_vertical_alignment: VerticalPageAlignmentResult,
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct EvaluatedDocxLayout {
    pub section_count: usize,
    pub facing_pages: bool,
    pub sections: Vec<EvaluatedSectionLayout>,
}

fn round2(v: f64) -> f64 {
    (v * 100.0).round() / 100.0
}

/// Paginate consecutive Word sections using the exact decompiled `PAGELAYOUT.DLL` predicates:
/// `can_merge_sections` (`0x10004bd1`), `is_column_section_break` (`0x10004c31`),
/// `should_skip_blank_page` (`0x10004c6f`), `resolve_vertical_alignment` (`0x100050d9`),
/// and `compute_page_dimensions` (`0x1000562f`).
pub fn evaluate_document_layout(
    sections: &[SectionProps],
    doc: &DocLayoutProps,
) -> Result<EvaluatedDocxLayout, LayoutError> {
    if sections.is_empty() {
        return Err(LayoutError::EmptyPageSections {
            tag: ERR_TAG_EMPTY_JUSTIFICATION_SECTIONS,
        });
    }

    let mut cur_phys_page: u32 = 1;
    let mut cur_adj_page: u32 = 1;
    let mut cur_col: i32 = 1;
    let mut page_groups: Vec<Vec<usize>> = Vec::new();
    let mut start_phys_pages: Vec<u32> = Vec::with_capacity(sections.len());
    let mut start_adj_pages: Vec<u32> = Vec::with_capacity(sections.len());
    let mut start_cols: Vec<i32> = Vec::with_capacity(sections.len());
    let mut merged_flags: Vec<bool> = Vec::with_capacity(sections.len());
    let mut colbreak_flags: Vec<bool> = Vec::with_capacity(sections.len());
    let mut skip_flags: Vec<bool> = Vec::with_capacity(sections.len());

    for (idx, sec) in sections.iter().enumerate() {
        if idx == 0 {
            cur_phys_page = 1;
            cur_adj_page = 1;
            cur_col = 1;
            // Live Word 16 (`adv_10`, `sec1_even_then_even`, `mirror_sec1_even`):
            // Section 1 `evenPage` evaluates `LD::FserrFSkipPage` at `page_number = 1`,
            // advancing `adj_page` to `2` while keeping `phys_page = 1`.
            let skip_state = PageSkipState {
                page_number: cur_adj_page,
                is_textbox: false,
                suppress_skip: false,
                force_parity_enabled: false,
                forced_parity: 0,
            };
            let sec0_skipped = matches!(
                sec.bkc,
                SectionBreakKind::EvenPage | SectionBreakKind::OddPage
            ) && should_skip_blank_page(sec.bkc, &skip_state);
            if sec0_skipped {
                cur_adj_page = cur_adj_page.saturating_add(1);
            }
            page_groups.push(vec![0]);
            start_phys_pages.push(cur_phys_page);
            start_adj_pages.push(cur_adj_page);
            start_cols.push(cur_col);
            merged_flags.push(false);
            colbreak_flags.push(false);
            skip_flags.push(sec0_skipped);
            continue;
        }
        let prev = &sections[idx - 1];
        let mut merged = false;
        let mut col_in_place = false;
        let mut skipped = false;

        match sec.bkc {
            SectionBreakKind::Continuous => {
                // Continuous sections merge onto the same page iff LD::FCanMergeSectL(..., allow_diff_cols=true)
                if can_merge_sections(prev, sec, true) {
                    merged = true;
                    cur_col = 1;
                    if let Some(last_grp) = page_groups.last_mut() {
                        last_grp.push(idx);
                    }
                } else {
                    cur_phys_page = cur_phys_page.saturating_add(1);
                    cur_adj_page = cur_adj_page.saturating_add(1);
                    cur_col = 1;
                    page_groups.push(vec![idx]);
                }
            }
            SectionBreakKind::NextColumn => {
                // NextColumn stays on the current page iff:
                // 1) LD::FColumnSectionBreak(sec) (bkc==1 && ccolM1>=1),
                // 2) LD::FCanMergeSectL(prev, sec, fAllowDiffCols=false) (same column count & page geom),
                // 3) current page still has a free column slot (`cur_col < cols`).
                let cols = i32::from(sec.ccol_m1).saturating_add(1);
                if is_column_section_break(sec)
                    && can_merge_sections(prev, sec, false)
                    && cur_col < cols
                {
                    col_in_place = true;
                    merged = true;
                    cur_col = cur_col.saturating_add(1);
                    if let Some(last_grp) = page_groups.last_mut() {
                        last_grp.push(idx);
                    }
                } else {
                    cur_phys_page = cur_phys_page.saturating_add(1);
                    cur_adj_page = cur_adj_page.saturating_add(1);
                    cur_col = 1;
                    page_groups.push(vec![idx]);
                }
            }
            SectionBreakKind::NextPage => {
                cur_phys_page = cur_phys_page.saturating_add(1);
                cur_adj_page = cur_adj_page.saturating_add(1);
                cur_col = 1;
                page_groups.push(vec![idx]);
            }
            SectionBreakKind::EvenPage | SectionBreakKind::OddPage => {
                // Advance to candidate next page, then apply LD::FserrFSkipPage on adjusted page parity.
                cur_phys_page = cur_phys_page.saturating_add(1);
                cur_adj_page = cur_adj_page.saturating_add(1);
                cur_col = 1;
                let skip_state = PageSkipState {
                    page_number: cur_adj_page,
                    is_textbox: false,
                    suppress_skip: false,
                    force_parity_enabled: false,
                    forced_parity: 0,
                };
                if should_skip_blank_page(sec.bkc, &skip_state) {
                    skipped = true;
                    cur_phys_page = cur_phys_page.saturating_add(1);
                    cur_adj_page = cur_adj_page.saturating_add(1);
                }
                page_groups.push(vec![idx]);
            }
        }

        start_phys_pages.push(cur_phys_page);
        start_adj_pages.push(cur_adj_page);
        start_cols.push(cur_col);
        merged_flags.push(merged);
        colbreak_flags.push(col_in_place);
        skip_flags.push(skipped);
    }

    // Compute per-page vertical alignment consensus via LD::FserrGetJustificationProperties
    let mut section_valigns: Vec<VerticalPageAlignmentResult> = vec![
        VerticalPageAlignmentResult {
            align: PageAlignKind::Top,
            bottom_align: false,
            reported_error_tag: None,
        };
        sections.len()
    ];
    for (g_idx, grp) in page_groups.iter().enumerate() {
        let grp_secs: Vec<SectionProps> = grp.iter().map(|&i| sections[i].clone()).collect();
        let next_sec = grp.last().and_then(|&last_i| sections.get(last_i + 1));
        let not_at_end = g_idx + 1 < page_groups.len();
        let res = resolve_vertical_alignment(&grp_secs, next_sec, not_at_end)?;
        for &i in grp {
            section_valigns[i] = res;
        }
    }

    let mut out_sections = Vec::with_capacity(sections.len());
    for (idx, sec) in sections.iter().enumerate() {
        let phys_page = start_phys_pages[idx];
        let adj_page = start_adj_pages[idx];
        // Live Word 16 (`mirror_sec1_even`): margin/gutter parity uses adjusted page number (`adj_page`).
        let dims = compute_page_dimensions(sec, doc, adj_page, false)?;
        // Live Word 16 (`adv_06`, `adv_12`, `two_port`, `two_land`): COM `PageSetup.PageWidth`/
        // `PageHeight` reports the doubled physical sheet axis when `two_pages_per_sheet` is active
        // (width*2 for Landscape, height*2 for Portrait), while `dimensions_twips` preserves the
        // logical half-page geometry computed by `PAGELAYOUT.DLL`.
        let (sheet_w_tw, sheet_h_tw) = if doc.two_pages_per_sheet {
            match sec.orient {
                PageOrientation::Landscape => {
                    (f64::from(sec.xa_page) * 2.0, f64::from(sec.ya_page))
                }
                PageOrientation::Portrait => (f64::from(sec.xa_page), f64::from(sec.ya_page) * 2.0),
            }
        } else {
            (f64::from(sec.xa_page), f64::from(sec.ya_page))
        };
        out_sections.push(EvaluatedSectionLayout {
            section_index: idx + 1,
            section_start_enum: sec.bkc.as_i32(),
            orientation: sec.orient.to_word_com_enum(),
            page_width_pt: round2(sheet_w_tw / 20.0),
            page_height_pt: round2(sheet_h_tw / 20.0),
            top_margin_pt: round2(f64::from(sec.dya_top) / 20.0),
            bottom_margin_pt: round2(f64::from(sec.dya_bottom) / 20.0),
            left_margin_pt: round2(f64::from(sec.dxa_left) / 20.0),
            right_margin_pt: round2(f64::from(sec.dxa_right) / 20.0),
            gutter_pt: round2(f64::from(sec.dza_gutter) / 20.0),
            // Live Word 16 COM (`Q1`, `Q9`, `Q10`, `Q12`): `PageSetup.GutterPos` returns
            // `2` (`wdGutterPosRight`) whenever `<w:rtlGutter/>` (`SEP+0x1b0`) is active,
            // taking precedence over `<w:gutterAtTop/>` (`1`), else `0` (`wdGutterPosLeft`).
            gutter_pos_enum: if sec.f_bidi {
                2
            } else if doc.gutter_at_top {
                1
            } else {
                0
            },
            mirror_margins: if doc.mirror_margins { -1 } else { 0 },
            book_fold_printing: if doc.book_fold { 1 } else { 0 },
            book_fold_rev_printing: if doc.book_fold_rev { 1 } else { 0 },
            two_pages_on_one: if doc.two_pages_per_sheet && !doc.book_fold {
                1
            } else {
                0
            },
            vertical_alignment_enum: sec.vjc.to_word_com_enum(),
            text_columns_count: i32::from(sec.ccol_m1) + 1,
            start_physical_page: phys_page,
            start_adjusted_page: adj_page,
            start_column: start_cols[idx],
            merged_with_previous: merged_flags[idx],
            column_break_in_place: colbreak_flags[idx],
            skipped_blank_page: skip_flags[idx],
            dimensions_twips: dims,
            page_vertical_alignment: section_valigns[idx],
        });
    }

    Ok(EvaluatedDocxLayout {
        section_count: out_sections.len(),
        facing_pages: is_facing_pages(doc),
        sections: out_sections,
    })
}

fn local_name(raw: &str) -> &str {
    match raw.rfind(':') {
        Some(pos) => &raw[pos + 1..],
        None => raw,
    }
}

fn attr_str(e: &quick_xml::events::BytesStart<'_>, target: &str) -> Option<String> {
    for attr in e.attributes().flatten() {
        if local_name(attr.key.as_ref()) == target {
            return Some(attr.value.to_string());
        }
    }
    None
}

fn parse_i32_attr(e: &quick_xml::events::BytesStart<'_>, target: &str) -> Option<i32> {
    attr_str(e, target).and_then(|s| s.trim().parse::<i32>().ok())
}

fn parse_settings_xml(xml: &str) -> Result<DocLayoutProps, LayoutError> {
    let mut doc = DocLayoutProps::default();
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) | Ok(Event::Empty(e)) => {
                let qn = e.name();
                let name = local_name(qn.as_ref());
                let val_off = attr_str(&e, "val")
                    .map(|v| matches!(v.trim(), "0" | "false" | "off"))
                    .unwrap_or(false);
                if val_off {
                    continue;
                }
                match name {
                    "mirrorMargins" => doc.mirror_margins = true,
                    "bookFoldPrinting" => {
                        doc.book_fold = true;
                        doc.two_pages_per_sheet = true;
                    }
                    "bookFoldRevPrinting" => {
                        doc.book_fold = true;
                        doc.book_fold_rev = true;
                        doc.two_pages_per_sheet = true;
                    }
                    "gutterAtTop" => doc.gutter_at_top = true,
                    "printTwoOnOne" => doc.two_pages_per_sheet = true,
                    _ => {}
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => {
                return Err(LayoutError::Xml {
                    part: "word/settings.xml".to_string(),
                    message: err.to_string(),
                });
            }
            _ => {}
        }
        buf.clear();
    }
    Ok(doc)
}

fn parse_text_direction_fswdir(val: &str) -> u32 {
    // Maps OOXML `ST_TextDirection` to `SEP + 0x38` (`fswdir`) where bit `0x2` signals
    // vertical/flipped flow (`FUN_10005b1e` @ `0x10005bb0`) and each direction has a distinct
    // value for `LD::FCanMergeSectL` (`0x10004c0a`, verified live on `tbRl` vs `btLr` vs `lrTb`).
    match val.trim() {
        "tbRl" => 2,
        "btLr" => 3,
        "lrTbV" => 4,
        "tbRlV" => 6,
        "tbLrV" => 7,
        _ => 0, // "lrTb" and default horizontal LTR
    }
}

fn parse_document_sections_xml(xml: &str) -> Result<Vec<SectionProps>, LayoutError> {
    let mut sections: Vec<SectionProps> = Vec::new();
    let mut current: Option<SectionProps> = None;
    let mut sect_pr_change_depth: usize = 0;
    let mut reader = Reader::from_str(xml);
    let mut buf = Vec::new();

    let apply_child =
        |sec: &mut SectionProps, e: &quick_xml::events::BytesStart<'_>| match local_name(
            e.name().as_ref(),
        ) {
            "type" => {
                if let Some(v) = attr_str(e, "val") {
                    sec.bkc = SectionBreakKind::from_ooxml_val(&v);
                }
            }
            "pgSz" => {
                if let Some(w) = parse_i32_attr(e, "w") {
                    sec.xa_page = w;
                    sec.prop_30 = w;
                }
                if let Some(h) = parse_i32_attr(e, "h") {
                    sec.ya_page = h;
                }
                if let Some(orient) = attr_str(e, "orient") {
                    sec.orient = if orient.trim().eq_ignore_ascii_case("landscape") {
                        PageOrientation::Landscape
                    } else {
                        PageOrientation::Portrait
                    };
                }
                // `SEP+0x04` stores 1-byte `dmPaper` (`0x10004bfa`: `movzx eax, byte ptr [esi+4]`).
                if let Some(code) = parse_i32_attr(e, "code") {
                    sec.paper_code = code.clamp(0, i32::from(u8::MAX)) as u8;
                }
            }
            "pgMar" => {
                if let Some(v) = parse_i32_attr(e, "top") {
                    sec.dya_top = v;
                }
                if let Some(v) = parse_i32_attr(e, "right") {
                    sec.dxa_right = v;
                }
                if let Some(v) = parse_i32_attr(e, "bottom") {
                    sec.dya_bottom = v;
                }
                if let Some(v) = parse_i32_attr(e, "left") {
                    sec.dxa_left = v;
                }
                if let Some(v) = parse_i32_attr(e, "gutter") {
                    sec.dza_gutter = v;
                }
            }
            "cols" => {
                // Live Word 16 COM verified (`cols_no_num_eq0`, `cols_no_num_3col`):
                // Word 16 reads column count strictly from `w:num` (defaulting to 1 when `w:num`
                // is absent, even when child `<w:col>` nodes are present).
                if let Some(num) = parse_i32_attr(e, "num") {
                    let clamped = num.clamp(1, i32::from(i16::MAX) + 1);
                    sec.ccol_m1 = (clamped - 1) as i16;
                }
            }
            "textDirection" => {
                if let Some(v) = attr_str(e, "val") {
                    sec.fswdir = parse_text_direction_fswdir(&v);
                }
            }
            "vAlign" => {
                if let Some(v) = attr_str(e, "val") {
                    sec.vjc = VerticalJc::from_ooxml_val(&v);
                }
            }
            "rtlGutter" => {
                // Live Word 16 COM (`D1`–`D9`, `Q1`–`Q5`, `Q9`–`Q12`): `CM::SEP + 0x1b0` is
                // controlled strictly by `<w:rtlGutter/>` (NOT `<w:bidi/>`), shifting horizontal
                // gutter to the right edge and setting COM `PageSetup.GutterPos = 2`.
                let off = attr_str(e, "val")
                    .map(|v| matches!(v.trim(), "0" | "false" | "off"))
                    .unwrap_or(false);
                if !off {
                    sec.f_bidi = true;
                }
            }
            _ => {}
        };

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                let qn = e.name();
                let tag = local_name(qn.as_ref());
                if tag == "sectPrChange" {
                    sect_pr_change_depth = sect_pr_change_depth.saturating_add(1);
                } else if sect_pr_change_depth > 0 {
                    // Ignore historical Track-Changes `<w:sectPrChange><w:sectPr>...</w:sectPr>`
                    // subtrees (verified live on Word 16 `sectprchange_and_child_cols`).
                } else if tag == "sectPr" {
                    current = Some(SectionProps::default());
                } else if let Some(sec) = current.as_mut() {
                    apply_child(sec, &e);
                }
            }
            Ok(Event::Empty(e)) => {
                let qn = e.name();
                let tag = local_name(qn.as_ref());
                if sect_pr_change_depth > 0 || tag == "sectPrChange" {
                    // Skip Track-Changes subtrees
                } else if tag == "sectPr" {
                    sections.push(SectionProps::default());
                } else if let Some(sec) = current.as_mut() {
                    apply_child(sec, &e);
                }
            }
            Ok(Event::End(e)) => {
                let qn = e.name();
                let tag = local_name(qn.as_ref());
                if tag == "sectPrChange" {
                    sect_pr_change_depth = sect_pr_change_depth.saturating_sub(1);
                } else if sect_pr_change_depth == 0 && tag == "sectPr" {
                    if let Some(sec) = current.take() {
                        sections.push(sec);
                    }
                }
            }
            Ok(Event::Eof) => break,
            Err(err) => {
                return Err(LayoutError::Xml {
                    part: "word/document.xml".to_string(),
                    message: err.to_string(),
                });
            }
            _ => {}
        }
        buf.clear();
    }

    if sections.is_empty() {
        sections.push(SectionProps::default());
    }
    Ok(sections)
}

/// Parse `word/document.xml` & `word/settings.xml` from a DOCX byte slice and evaluate full layout.
pub fn evaluate_docx_bytes_layout(data: &[u8]) -> Result<EvaluatedDocxLayout, LayoutError> {
    let mut archive =
        ZipArchive::new(Cursor::new(data)).map_err(|e| LayoutError::Zip(e.to_string()))?;

    let mut doc_xml = String::new();
    {
        let mut entry = archive
            .by_name("word/document.xml")
            .map_err(|_| LayoutError::MissingPart("word/document.xml".to_string()))?;
        entry
            .read_to_string(&mut doc_xml)
            .map_err(|e| LayoutError::Io(e.to_string()))?;
    }

    let mut doc_props = match archive.by_name("word/settings.xml") {
        Ok(mut entry) => {
            let mut s_xml = String::new();
            entry
                .read_to_string(&mut s_xml)
                .map_err(|e| LayoutError::Io(e.to_string()))?;
            parse_settings_xml(&s_xml)?
        }
        Err(_) => DocLayoutProps::default(),
    };

    let sections = parse_document_sections_xml(&doc_xml)?;
    if let Some(first) = sections.first() {
        doc_props.doc_orient = first.orient;
    }

    evaluate_document_layout(&sections, &doc_props)
}

/// Parse a `.docx` file on disk and evaluate Word 16 `PAGELAYOUT.DLL` pagination & dimensions.
pub fn evaluate_docx_file_layout(path: &Path) -> Result<EvaluatedDocxLayout, LayoutError> {
    let mut f = File::open(path).map_err(|e| LayoutError::Io(e.to_string()))?;
    let mut raw = Vec::new();
    f.read_to_end(&mut raw)
        .map_err(|e| LayoutError::Io(e.to_string()))?;
    evaluate_docx_bytes_layout(&raw)
}

/// JSON request envelope for direct PyO3 evaluation of layout rules.
#[derive(Debug, Clone, Deserialize)]
pub struct LayoutRulesRequest {
    pub doc: DocLayoutProps,
    pub sections: Vec<SectionProps>,
}

pub fn evaluate_layout_rules_json(req_json: &str) -> Result<EvaluatedDocxLayout, LayoutError> {
    let req: LayoutRulesRequest =
        serde_json::from_str(req_json).map_err(|e| LayoutError::Io(e.to_string()))?;
    evaluate_document_layout(&req.sections, &req.doc)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn obl_wpl_001_paper_codes_mismatch_exact_inverted_semantics() {
        assert!(!paper_codes_mismatch(0, 0));
        assert!(!paper_codes_mismatch(0, 9));
        assert!(!paper_codes_mismatch(1, 0));
        assert!(!paper_codes_mismatch(1, 1));
        assert!(paper_codes_mismatch(1, 9));
        assert!(paper_codes_mismatch(9, 1));
    }

    #[test]
    fn obl_wpl_002_can_merge_sections_all_six_predicates() {
        let base = SectionProps::default();
        let mut s2 = base.clone();
        s2.ccol_m1 = 1;
        assert!(!can_merge_sections(&base, &s2, false));
        assert!(can_merge_sections(&base, &s2, true));

        let mut orient_diff = base.clone();
        orient_diff.orient = PageOrientation::Landscape;
        assert!(!can_merge_sections(&base, &orient_diff, true));

        let mut code_diff = base.clone();
        let mut base_letter = base.clone();
        base_letter.paper_code = 1;
        code_diff.paper_code = 9;
        assert!(!can_merge_sections(&base_letter, &code_diff, true));
        code_diff.paper_code = 0; // wildcard paper code allows merge!
        assert!(can_merge_sections(&base_letter, &code_diff, true));

        let mut fsw_diff = base.clone();
        fsw_diff.fswdir = 2;
        assert!(!can_merge_sections(&base, &fsw_diff, true));

        let mut p30_diff = base.clone();
        p30_diff.prop_30 = 11906;
        assert!(!can_merge_sections(&base, &p30_diff, true));

        let mut h_diff = base.clone();
        h_diff.ya_page = 16838;
        assert!(!can_merge_sections(&base, &h_diff, true));
    }

    #[test]
    fn obl_wpl_003_column_section_break_requires_multi_column() {
        let mut s1 = SectionProps {
            bkc: SectionBreakKind::NextColumn,
            ccol_m1: 0, // 1 column -> degrades to page break
            ..Default::default()
        };
        assert!(!is_column_section_break(&s1));

        s1.ccol_m1 = 1; // 2 columns -> real column break
        assert!(is_column_section_break(&s1));

        s1.bkc = SectionBreakKind::NextPage;
        assert!(!is_column_section_break(&s1));

        // FIX-002: NextColumn with differing column counts (1->2, 2->3, 3->2) forces new page
        let one_col = SectionProps {
            ccol_m1: 0,
            ..Default::default()
        };
        let two_col_nc = SectionProps {
            bkc: SectionBreakKind::NextColumn,
            ccol_m1: 1,
            ..Default::default()
        };
        let three_col_nc = SectionProps {
            bkc: SectionBreakKind::NextColumn,
            ccol_m1: 2,
            ..Default::default()
        };
        let doc = DocLayoutProps::default();
        if let Ok(r) = evaluate_document_layout(&[one_col, two_col_nc.clone()], &doc) {
            assert_eq!(r.sections[0].start_physical_page, 1);
            assert_eq!(r.sections[1].start_physical_page, 2);
            assert!(!r.sections[1].column_break_in_place);
        } else {
            panic!("expected ok layout");
        }
        let two_col_start = SectionProps {
            ccol_m1: 1,
            ..Default::default()
        };
        if let Ok(r) = evaluate_document_layout(&[two_col_start.clone(), three_col_nc], &doc) {
            assert_eq!(r.sections[1].start_physical_page, 2);
        } else {
            panic!("expected ok layout");
        }

        // FIX-003: 3 sections all 2-col (`nextPage -> nextColumn -> nextColumn`) -> Pages [1, 1, 2], cols [1, 2, 1]
        if let Ok(r) =
            evaluate_document_layout(&[two_col_start, two_col_nc.clone(), two_col_nc], &doc)
        {
            assert_eq!(
                r.sections
                    .iter()
                    .map(|s| (s.start_physical_page, s.start_column))
                    .collect::<Vec<_>>(),
                vec![(1, 1), (1, 2), (2, 1)]
            );
        } else {
            panic!("expected ok layout");
        }
    }

    #[test]
    fn obl_wpl_004_skip_blank_page_parity_and_overflow_guard() {
        // Candidate page 2 (even) with oddPage break -> skip!
        let st2 = PageSkipState {
            page_number: 2,
            ..Default::default()
        };
        assert!(should_skip_blank_page(SectionBreakKind::OddPage, &st2));
        assert!(!should_skip_blank_page(SectionBreakKind::EvenPage, &st2));

        // Candidate page 3 (odd) with evenPage break -> skip!
        let st3 = PageSkipState {
            page_number: 3,
            ..Default::default()
        };
        assert!(should_skip_blank_page(SectionBreakKind::EvenPage, &st3));
        assert!(!should_skip_blank_page(SectionBreakKind::OddPage, &st3));

        // Upper bound 0x7ffffffe guard disables skip
        let st_max = PageSkipState {
            page_number: 0x7fff_fffe,
            ..Default::default()
        };
        assert!(!should_skip_blank_page(SectionBreakKind::OddPage, &st_max));

        // Textbox mode & suppress_skip disable skip
        let st_tb = PageSkipState {
            page_number: 2,
            is_textbox: true,
            ..Default::default()
        };
        assert!(!should_skip_blank_page(SectionBreakKind::OddPage, &st_tb));

        let st_sup = PageSkipState {
            page_number: 2,
            suppress_skip: true,
            ..Default::default()
        };
        assert!(!should_skip_blank_page(SectionBreakKind::OddPage, &st_sup));

        // Forced parity override
        let st_fp = PageSkipState {
            page_number: 2,
            force_parity_enabled: true,
            forced_parity: 1,
            ..Default::default()
        };
        assert!(should_skip_blank_page(SectionBreakKind::NextPage, &st_fp));

        // FIX-004: Section 1 `evenPage` -> phys=1, adj=2; Sec 2 `nextPage` -> phys=2, adj=3;
        // Sec 1 `evenPage` -> Sec 2 `evenPage` -> phys=[1,3], adj=[2,4].
        let sec1_even = SectionProps {
            bkc: SectionBreakKind::EvenPage,
            ..Default::default()
        };
        let sec2_next = SectionProps {
            bkc: SectionBreakKind::NextPage,
            ..Default::default()
        };
        let doc = DocLayoutProps::default();
        if let Ok(r) = evaluate_document_layout(&[sec1_even.clone(), sec2_next], &doc) {
            assert_eq!(
                r.sections
                    .iter()
                    .map(|s| (
                        s.start_physical_page,
                        s.start_adjusted_page,
                        s.skipped_blank_page
                    ))
                    .collect::<Vec<_>>(),
                vec![(1, 2, true), (2, 3, false)]
            );
        } else {
            panic!("expected ok layout");
        }
        if let Ok(r) = evaluate_document_layout(&[sec1_even.clone(), sec1_even], &doc) {
            assert_eq!(
                r.sections
                    .iter()
                    .map(|s| (
                        s.start_physical_page,
                        s.start_adjusted_page,
                        s.skipped_blank_page
                    ))
                    .collect::<Vec<_>>(),
                vec![(1, 2, true), (3, 4, true)]
            );
        } else {
            panic!("expected ok layout");
        }
    }

    #[test]
    fn obl_wpl_005_vertical_alignment_consensus_and_lookahead() {
        assert_eq!(
            resolve_vertical_alignment(&[], None, false),
            Err(LayoutError::EmptyPageSections {
                tag: ERR_TAG_EMPTY_JUSTIFICATION_SECTIONS
            })
        );

        let mk = |vjc: VerticalJc, bkc: SectionBreakKind| SectionProps {
            vjc,
            bkc,
            ..Default::default()
        };

        // Swapped codes: Center(1)->PageAlignKind::Center(2), Both(2)->PageAlignKind::Both(1), Bottom(3)->Top+bottom_align
        let r_center = resolve_vertical_alignment(
            &[mk(VerticalJc::Center, SectionBreakKind::NextPage)],
            None,
            false,
        );
        assert_eq!(
            r_center,
            Ok(VerticalPageAlignmentResult {
                align: PageAlignKind::Center,
                bottom_align: false,
                reported_error_tag: None,
            })
        );
        let r_both = resolve_vertical_alignment(
            &[mk(VerticalJc::Both, SectionBreakKind::NextPage)],
            None,
            false,
        );
        assert_eq!(
            r_both,
            Ok(VerticalPageAlignmentResult {
                align: PageAlignKind::Both,
                bottom_align: false,
                reported_error_tag: None,
            })
        );
        let r_bottom = resolve_vertical_alignment(
            &[mk(VerticalJc::Bottom, SectionBreakKind::NextPage)],
            None,
            false,
        );
        assert_eq!(
            r_bottom,
            Ok(VerticalPageAlignmentResult {
                align: PageAlignKind::Top,
                bottom_align: true,
                reported_error_tag: None,
            })
        );

        // MINOR-003: Textbox mode (`STATE+0xa5`) with non-zero justification reports tag `0x1e195802`
        let r_tb = resolve_vertical_alignment_for_flow(
            &[mk(VerticalJc::Center, SectionBreakKind::NextPage)],
            None,
            false,
            true,
        );
        assert_eq!(
            r_tb,
            Ok(VerticalPageAlignmentResult {
                align: PageAlignKind::Center,
                bottom_align: false,
                reported_error_tag: Some(ERR_TAG_TEXTBOX_NONZERO_JUSTIFICATION),
            })
        );

        // Multi-section consensus: Center + Center -> Center; Center + Both -> Top
        let r_same = resolve_vertical_alignment(
            &[
                mk(VerticalJc::Center, SectionBreakKind::NextPage),
                mk(VerticalJc::Center, SectionBreakKind::Continuous),
            ],
            None,
            false,
        );
        assert_eq!(r_same.map(|x| x.align), Ok(PageAlignKind::Center));
        let r_mixed = resolve_vertical_alignment(
            &[
                mk(VerticalJc::Center, SectionBreakKind::NextPage),
                mk(VerticalJc::Both, SectionBreakKind::Continuous),
            ],
            None,
            false,
        );
        assert_eq!(r_mixed.map(|x| x.align), Ok(PageAlignKind::Top));

        // Lookahead into continuous next section when not_at_doc_end == true
        let nxt_cont_bottom = mk(VerticalJc::Bottom, SectionBreakKind::Continuous);
        let r_look = resolve_vertical_alignment(
            &[mk(VerticalJc::Center, SectionBreakKind::NextPage)],
            Some(&nxt_cont_bottom),
            true,
        );
        assert_eq!(
            r_look,
            Ok(VerticalPageAlignmentResult {
                align: PageAlignKind::Top,
                bottom_align: true,
                reported_error_tag: None,
            })
        );
    }

    #[test]
    fn obl_wpl_006_gutter_side_all_rotation_branches() {
        // Same orientation, gutter_at_top=false -> Horizontal
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Portrait,
                PageOrientation::Portrait,
                false,
                720,
                false
            ),
            GutterSide::Horizontal
        );
        // Same orientation, gutter_at_top=true -> Top
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Portrait,
                PageOrientation::Portrait,
                true,
                720,
                false
            ),
            GutterSide::Top
        );
        // Portrait doc + Landscape sec + gutter!=0 + compat=false -> Top
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Portrait,
                PageOrientation::Landscape,
                false,
                720,
                false
            ),
            GutterSide::Top
        );
        // Landscape doc + Portrait sec + gutter!=0 + compat=false -> Bottom
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Landscape,
                PageOrientation::Portrait,
                false,
                720,
                false
            ),
            GutterSide::Bottom
        );
        // Landscape doc + Portrait sec + gutter!=0 + compat=true -> Top
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Landscape,
                PageOrientation::Portrait,
                false,
                720,
                true
            ),
            GutterSide::Top
        );
        // Portrait doc + Landscape sec + gutter==0 -> Bottom
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Portrait,
                PageOrientation::Landscape,
                false,
                0,
                false
            ),
            GutterSide::Bottom
        );
        // Different orientation with gutter_at_top=true -> Horizontal
        assert_eq!(
            resolve_gutter_side(
                PageOrientation::Portrait,
                PageOrientation::Landscape,
                true,
                720,
                false
            ),
            GutterSide::Horizontal
        );
    }

    #[test]
    fn obl_wpl_007_twips_conversion_negative_margins_and_clamp() {
        assert_eq!(twips_to_device_units(0, 96), Ok(0));
        assert_eq!(twips_to_device_units(1440, 1440), Ok(1440));
        assert_eq!(twips_to_device_units(1440, 96), Ok(96));
        assert_eq!(twips_to_device_units(1440, 72), Ok(72));
        // Half-away-from-zero: 15 * 96 = 1440 -> 1; 8 * 96 = 768 >= 720 -> 1; -8 * 96 = -768 <= -720 -> -1
        assert_eq!(twips_to_device_units(8, 96), Ok(1));
        assert_eq!(twips_to_device_units(-8, 96), Ok(-1));
        // Saturation at i32::MAX / i32::MIN
        assert_eq!(twips_to_device_units(i32::MAX, 2880), Ok(i32::MAX));
        assert_eq!(twips_to_device_units(i32::MIN + 1, 2880), Ok(i32::MIN));
        assert_eq!(
            twips_to_device_units(1440, 0),
            Err(LayoutError::InvalidDpi(0))
        );

        // Negative exact top/bottom margins use absolute values + mirror margin swaps gutter on even page
        let sep = SectionProps {
            dya_top: -1440,
            dya_bottom: -1080,
            dxa_left: 1440,
            dxa_right: 1080,
            dza_gutter: 720,
            ..Default::default()
        };
        let doc = DocLayoutProps {
            mirror_margins: true,
            ..Default::default()
        };
        assert!(is_facing_pages(&doc));

        let d_odd = compute_page_dimensions(&sep, &doc, 1, false);
        assert!(d_odd.is_ok());
        if let Ok(r) = d_odd {
            // Odd page: left = 1440 + 720 = 2160, right = 12240 - 1080 = 11160
            assert_eq!(r.content_left, 2160);
            assert_eq!(r.content_right, 11160);
            assert_eq!(r.content_top, 1440);
            assert_eq!(r.content_bottom, 15840 - 1080);
        }
        let d_even = compute_page_dimensions(&sep, &doc, 2, false);
        assert!(d_even.is_ok());
        if let Ok(r) = d_even {
            // FIX-001 (`DOCPROPS+0x2d` mirrorMargins): even page swaps left/right margins + gutter:
            // left = dxaRight = 1080, right = 12240 - 720 - 1440 = 10080 (content_width = 9000).
            assert_eq!(r.content_left, 1080);
            assert_eq!(r.content_right, 10080);
            assert_eq!(r.content_width, 9000);
        }

        // `DOCPROPS+0x2c` (`facing_gutter_only`): even page shifts gutter to right without swapping left/right
        let doc_gutter_only = DocLayoutProps {
            facing_gutter_only: true,
            ..Default::default()
        };
        assert!(is_facing_pages(&doc_gutter_only));
        if let Ok(r) = compute_page_dimensions(&sep, &doc_gutter_only, 2, false) {
            assert_eq!(r.content_left, 1440);
            assert_eq!(r.content_right, 12240 - 1080 - 720);
        } else {
            panic!("expected ok dimensions");
        }

        // FIX-005: bookFoldPrinting / bookFoldRevPrinting activate `STATE+0x20` & 2x COM sheet size
        let parsed_bf_rev = parse_settings_xml(
            r#"<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:bookFoldRevPrinting/></w:settings>"#,
        );
        assert!(parsed_bf_rev.is_ok());
        if let Ok(bf_doc) = parsed_bf_rev {
            assert!(bf_doc.two_pages_per_sheet);
            assert!(bf_doc.book_fold);
            assert!(bf_doc.book_fold_rev);
            let land_sec = SectionProps {
                xa_page: 15840,
                ya_page: 12240,
                dxa_left: 1440,
                dxa_right: 2880,
                dza_gutter: 720,
                orient: PageOrientation::Landscape,
                ..Default::default()
            };
            if let Ok(eval) = evaluate_document_layout(&[land_sec], &bf_doc) {
                assert!((eval.sections[0].page_width_pt - 1584.0).abs() < 0.01);
                assert!((eval.sections[0].page_height_pt - 612.0).abs() < 0.01);
                // Reversed book fold flips odd page 1 to even branch: left=1440, right=15840-2880-720=12240
                assert_eq!(eval.sections[0].dimensions_twips.content_left, 1440);
                assert_eq!(eval.sections[0].dimensions_twips.content_right, 12240);
            } else {
                panic!("expected ok layout");
            }
        }

        // FIX-007: `STATE+0x80 != 0` custom page-rect array + `(100, 0, 100, 0)` empty fallback
        let doc_custom_empty = DocLayoutProps {
            use_custom_page_rects: true,
            ..Default::default()
        };
        if let Ok(r) = compute_page_dimensions(&sep, &doc_custom_empty, 1, false) {
            assert_eq!(r.content_left, 100);
            assert_eq!(r.content_top, 0);
            assert_eq!(r.content_right, 100);
            assert_eq!(r.content_bottom, 0);
            assert_eq!(r.page_width, 100);
            assert_eq!(r.page_height, 0);
            assert_eq!(r.content_width, 0);
            assert_eq!(r.content_height, 0);
        } else {
            panic!("expected ok custom fallback");
        }
        let doc_custom_vec = DocLayoutProps {
            use_custom_page_rects: true,
            custom_page_rects: vec![
                CustomPageRect {
                    left: 720,
                    top: 360,
                    right: 10080,
                    bottom: 14400,
                },
                CustomPageRect {
                    left: 1440,
                    top: 720,
                    right: 8640,
                    bottom: 12240,
                },
            ],
            custom_page_rect_index: 99, // clamps to last rect
            ..Default::default()
        };
        if let Ok(r) = compute_page_dimensions(&sep, &doc_custom_vec, 1, false) {
            assert_eq!(r.content_left, 1440);
            assert_eq!(r.content_top, 720);
            assert_eq!(r.content_right, 8640);
            assert_eq!(r.content_bottom, 12240);
            assert_eq!(r.page_width, 8640);
            assert_eq!(r.page_height, 12240);
            assert_eq!(r.content_width, 7200);
            assert_eq!(r.content_height, 11520);
        } else {
            panic!("expected ok custom rect");
        }

        // FIX-008: `<w:textDirection w:val="tbRl"/>` sets `fswdir & 2`, and `<w:sectPrChange>` is ignored
        let xml_fix008 = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:p><w:pPr><w:sectPr>
                <w:pgSz w:w="12240" w:h="15840"/>
                <w:sectPrChange w:id="1"><w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr></w:sectPrChange>
            </w:sectPr></w:pPr><w:r><w:t>S1</w:t></w:r></w:p>
            <w:p><w:r><w:t>S2</w:t></w:r></w:p>
            <w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/><w:textDirection w:val="tbRl"/></w:sectPr>
        </w:body></w:document>"#;
        if let Ok(secs) = parse_document_sections_xml(xml_fix008) {
            assert_eq!(secs.len(), 2);
            assert_eq!(secs[0].orient, PageOrientation::Portrait);
            assert_eq!(secs[0].fswdir, 0);
            assert_eq!(secs[1].fswdir, 2);
            assert!(!can_merge_sections(&secs[0], &secs[1], true));
        } else {
            panic!("expected ok parse");
        }

        // FIX-009: `<w:rtlGutter/>` (NOT `<w:bidi/>`) sets `SEP+0x1b0` & COM `gutter_pos_enum=2`
        let xml_fix009 = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
            <w:p><w:pPr><w:sectPr>
                <w:pgSz w:w="12240" w:h="15840"/>
                <w:pgMar w:top="1440" w:right="2880" w:bottom="1440" w:left="1440" w:gutter="720"/>
                <w:rtlGutter/>
            </w:sectPr></w:pPr><w:r><w:t>S1 rtlGutter</w:t></w:r></w:p>
            <w:p><w:pPr><w:sectPr>
                <w:type w:val="nextPage"/>
                <w:pgSz w:w="12240" w:h="15840"/>
                <w:pgMar w:top="1440" w:right="2880" w:bottom="1440" w:left="1440" w:gutter="720"/>
                <w:rtlGutter/>
            </w:sectPr></w:pPr><w:r><w:t>S2 rtlGutter even mirror</w:t></w:r></w:p>
            <w:p><w:r><w:t>S3 bidi only</w:t></w:r></w:p>
            <w:sectPr>
                <w:type w:val="nextPage"/>
                <w:pgSz w:w="12240" w:h="15840"/>
                <w:pgMar w:top="1440" w:right="2880" w:bottom="1440" w:left="1440" w:gutter="720"/>
                <w:bidi/>
                <w:rtlGutter w:val="0"/>
            </w:sectPr>
        </w:body></w:document>"#;
        if let Ok(secs) = parse_document_sections_xml(xml_fix009) {
            assert!(secs[0].f_bidi);
            assert!(secs[1].f_bidi);
            assert!(!secs[2].f_bidi);
            let doc_m = DocLayoutProps {
                mirror_margins: true,
                ..Default::default()
            };
            if let Ok(ev) = evaluate_document_layout(&secs, &doc_m) {
                // Page 1 odd + rtlGutter: left=1440 (72pt), gpos=2
                assert_eq!(ev.sections[0].dimensions_twips.content_left, 1440);
                assert_eq!(ev.sections[0].gutter_pos_enum, 2);
                // Page 2 even + mirror + rtlGutter: left=2880+720=3600 (180pt), gpos=2
                assert_eq!(ev.sections[1].dimensions_twips.content_left, 3600);
                assert_eq!(ev.sections[1].gutter_pos_enum, 2);
                // Page 3 odd + bidi only (rtlGutter=0): left=1440+720=2160 (108pt), gpos=0
                assert_eq!(ev.sections[2].dimensions_twips.content_left, 2160);
                assert_eq!(ev.sections[2].gutter_pos_enum, 0);
            } else {
                panic!("expected ok layout for FIX-009");
            }
        } else {
            panic!("expected ok parse for FIX-009");
        }

        // MINOR-001: x86 `cdq; xor; sub` wrapping abs keeps `i32::MIN` as `i32::MIN`
        let min_sec = SectionProps {
            dya_top: i32::MIN,
            dya_bottom: i32::MIN,
            ..Default::default()
        };
        let (v_top, _) =
            compute_vertical_margins(&min_sec, &DocLayoutProps::default(), true, false);
        assert_eq!(v_top, i32::MIN);

        // Over-wide margins clamp content_width/content_height to 0
        let huge_mar = SectionProps {
            dxa_left: 9000,
            dxa_right: 9000,
            dya_top: 10000,
            dya_bottom: 10000,
            ..Default::default()
        };
        let d_clamp = compute_page_dimensions(&huge_mar, &DocLayoutProps::default(), 1, false);
        if let Ok(r) = d_clamp {
            assert_eq!(r.content_width, 0);
            assert_eq!(r.content_height, 0);
        }
    }

    #[test]
    fn obl_wpl_008_footnote_and_main_story_compat_records() {
        assert_eq!(
            has_continuing_footnotes(None),
            BreakCompatOutcome {
                value: false,
                reported_error_tag: None
            }
        );
        let pg_cont = PageBreakRecord {
            page_kind: 0,
            section_record: Some(SectionBreakRecord {
                kind: 0,
                nested: None,
                inner_list: Some(Some(SectionBreakInner {
                    main_story_remaining: 0,
                    continuing_footnotes: 1,
                })),
            }),
        };
        assert_eq!(
            has_continuing_footnotes(Some(&pg_cont)),
            BreakCompatOutcome {
                value: true,
                reported_error_tag: None
            }
        );
        assert_eq!(
            has_main_story_ended(Some(&pg_cont)),
            BreakCompatOutcome {
                value: true,
                reported_error_tag: None
            }
        );

        // Indirect nested record (page_kind != 0) + malformed bad kind reports exact tags
        let pg_bad = PageBreakRecord {
            page_kind: 1,
            section_record: Some(SectionBreakRecord {
                kind: 0,
                nested: Some(Box::new(SectionBreakRecord {
                    kind: 2,
                    nested: None,
                    inner_list: None,
                })),
                inner_list: None,
            }),
        };
        assert_eq!(
            has_continuing_footnotes(Some(&pg_bad)),
            BreakCompatOutcome {
                value: false,
                reported_error_tag: Some(ERR_TAG_CONT_FTN_BAD_KIND)
            }
        );
        assert_eq!(
            has_main_story_ended(Some(&pg_bad)),
            BreakCompatOutcome {
                value: false,
                reported_error_tag: Some(ERR_TAG_MAIN_ENDED_BAD_KIND)
            }
        );

        // Null inner_list & null inner pointer exact error tags
        let pg_null_list = PageBreakRecord {
            page_kind: 0,
            section_record: Some(SectionBreakRecord {
                kind: 0,
                nested: None,
                inner_list: None,
            }),
        };
        assert_eq!(
            has_main_story_ended(Some(&pg_null_list)).reported_error_tag,
            Some(ERR_TAG_MAIN_ENDED_NULL_LIST)
        );
        let pg_null_inner = PageBreakRecord {
            page_kind: 0,
            section_record: Some(SectionBreakRecord {
                kind: 0,
                nested: None,
                inner_list: Some(None),
            }),
        };
        assert_eq!(
            has_main_story_ended(Some(&pg_null_inner)).reported_error_tag,
            Some(ERR_TAG_MAIN_ENDED_NULL_INNER)
        );
    }
}
