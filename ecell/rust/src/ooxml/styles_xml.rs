use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};

use crate::grid::{
    AlignmentStyle, BorderEdge, BorderLineStyle, BorderWeight, BordersStyle, CellStyle,
    DxfBorderEdge, DxfBorders, DxfFill, DxfFont, DxfStyle, FillPattern, FillStyle, FontScheme,
    FontStyle, FontVertAlign, GridError, HorizontalAlign, ProtectionStyle, StyleTable,
    UnderlineStyle, VerticalAlign,
};

use super::theme::{
    parse_argb_hex, parse_color_element, ColorSpec, IndexedPalette, RawColorSpec, ThemePalette,
};
use super::{
    builtin_num_fmt, for_each_xml_event, get_attr, get_attr_bool, get_attr_f64, get_attr_u32,
};

#[derive(Debug, Clone)]
struct RawFont {
    name: String,
    size: f64,
    bold: bool,
    italic: bool,
    underline: UnderlineStyle,
    strikethrough: bool,
    vert_align: FontVertAlign,
    color: Option<ColorSpec>,
    outline: bool,
    shadow: bool,
    family: Option<u8>,
    charset: Option<u8>,
    scheme: Option<FontScheme>,
}

impl Default for RawFont {
    fn default() -> Self {
        Self {
            name: "Calibri".to_string(),
            size: 11.0,
            bold: false,
            italic: false,
            underline: UnderlineStyle::None,
            strikethrough: false,
            vert_align: FontVertAlign::None,
            color: None,
            outline: false,
            shadow: false,
            family: None,
            charset: None,
            scheme: None,
        }
    }
}

#[derive(Debug, Clone, Default)]
struct RawFill {
    pattern: FillPattern,
    fg: Option<ColorSpec>,
    bg: Option<ColorSpec>,
    gradient_degree: u16,
}

#[derive(Debug, Clone, Copy, Default)]
struct RawBorderEdge {
    line_style: BorderLineStyle,
    weight: BorderWeight,
    color: Option<ColorSpec>,
}

#[derive(Debug, Clone, Copy, Default)]
struct RawBorders {
    left: RawBorderEdge,
    right: RawBorderEdge,
    top: RawBorderEdge,
    bottom: RawBorderEdge,
    diagonal: RawBorderEdge,
    diagonal_up: bool,
    diagonal_down: bool,
}

#[derive(Debug, Clone, Default)]
struct RawXf {
    num_fmt_id: Option<u32>,
    font_id: Option<u32>,
    fill_id: Option<u32>,
    border_id: Option<u32>,
    xf_id: Option<u32>,
    apply_num_fmt: Option<bool>,
    apply_font: Option<bool>,
    apply_fill: Option<bool>,
    apply_border: Option<bool>,
    apply_alignment: Option<bool>,
    alignment: Option<AlignmentStyle>,
    apply_protection: Option<bool>,
    protection: Option<ProtectionStyle>,
    quote_prefix: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct DxfColorEntry {
    pub fill_rgb: Option<u32>,
    pub font_rgb: Option<u32>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum StylesSection {
    Root,
    NumFmts,
    Fonts,
    Fills,
    Borders,
    CellStyleXfs,
    CellXfs,
    CellStyles,
    Dxfs,
    IndexedColors,
    MruColors,
}

#[derive(Debug, Clone)]
struct RawCellStyle {
    name: String,
    xf_id: u32,
    builtin_id: Option<u32>,
    custom_builtin: bool,
    hidden: bool,
}

#[derive(Debug, Clone, Default)]
struct RawDxfFont {
    name: Option<String>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<UnderlineStyle>,
    strikethrough: Option<bool>,
    color: Option<ColorSpec>,
}

#[derive(Debug, Clone, Default)]
struct RawDxfFill {
    pattern: Option<FillPattern>,
    fg: Option<ColorSpec>,
    bg: Option<ColorSpec>,
    grad_stop_count: usize,
}

#[derive(Debug, Clone, Copy, Default)]
struct RawDxfBorderEdge {
    line_style: Option<BorderLineStyle>,
    weight: Option<BorderWeight>,
    color: Option<ColorSpec>,
}

impl RawDxfBorderEdge {
    fn is_empty(&self) -> bool {
        self.line_style.is_none() && self.weight.is_none() && self.color.is_none()
    }
}

#[derive(Debug, Clone, Copy, Default)]
struct RawDxfBorders {
    left: Option<RawDxfBorderEdge>,
    right: Option<RawDxfBorderEdge>,
    top: Option<RawDxfBorderEdge>,
    bottom: Option<RawDxfBorderEdge>,
    diagonal: Option<RawDxfBorderEdge>,
    diagonal_up: bool,
    diagonal_down: bool,
}

#[derive(Debug, Clone, Default)]
struct RawDxf {
    font: Option<RawDxfFont>,
    fill: Option<RawDxfFill>,
    borders: Option<RawDxfBorders>,
    num_fmt: Option<String>,
    in_font: bool,
    in_fill: bool,
    in_border: bool,
    border_side: Option<BorderSideSlot>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum BorderSideSlot {
    Left,
    Right,
    Top,
    Bottom,
    Diagonal,
}

/// Parses `xl/styles.xml`, interns every `<cellXfs>` entry into `styles`,
/// and returns `(xf_style_ids, effective_indexed_palette)`.
pub fn parse_styles_xml(
    bytes: &[u8],
    theme: &ThemePalette,
    styles: &mut StyleTable,
) -> Result<(Vec<u32>, IndexedPalette), GridError> {
    let (xf_ids, indexed, _) = parse_styles_xml_full(bytes, theme, styles)?;
    Ok((xf_ids, indexed))
}

/// Parses `xl/styles.xml`, returning `(xf_style_ids, effective_indexed_palette, dxf_colors)`.
pub fn parse_styles_xml_with_dxfs(
    bytes: &[u8],
    theme: &ThemePalette,
    styles: &mut StyleTable,
) -> Result<(Vec<u32>, IndexedPalette, Vec<DxfColorEntry>), GridError> {
    let (xf_ids, indexed, dxf_styles) = parse_styles_xml_full(bytes, theme, styles)?;
    let dxf_colors = dxf_styles
        .into_iter()
        .map(|d| DxfColorEntry {
            fill_rgb: d.effective_fill_rgb(),
            font_rgb: d.effective_font_color_rgb(),
        })
        .collect();
    Ok((xf_ids, indexed, dxf_colors))
}

/// Parses `xl/styles.xml`, returning `(xf_style_ids, effective_indexed_palette, full_dxf_styles)`.
pub fn parse_styles_xml_full(
    bytes: &[u8],
    theme: &ThemePalette,
    styles: &mut StyleTable,
) -> Result<(Vec<u32>, IndexedPalette, Vec<DxfStyle>), GridError> {
    let (xf_ids, indexed, dxf_styles, _, _) =
        parse_styles_xml_full_with_num_fmts(bytes, theme, styles)?;
    Ok((xf_ids, indexed, dxf_styles))
}

#[derive(Debug, Clone, Default)]
pub(crate) struct ParsedTableStyleDefaults {
    pub default_table_style: Option<String>,
    pub default_pivot_style: Option<String>,
    pub indexed_overrides: Vec<u32>,
    pub mru_colors: Vec<u32>,
    pub named_cell_styles: Vec<crate::grid::NamedCellStyleSpec>,
}

pub(crate) type ParsedStylesWithNumFmts = (
    Vec<u32>,
    IndexedPalette,
    Vec<DxfStyle>,
    HashMap<u32, String>,
    ParsedTableStyleDefaults,
);

/// Parses `xl/styles.xml`, returning `(xf_style_ids, effective_indexed_palette, full_dxf_styles, custom_num_fmts)`.
pub(crate) fn parse_styles_xml_full_with_num_fmts(
    bytes: &[u8],
    theme: &ThemePalette,
    styles: &mut StyleTable,
) -> Result<ParsedStylesWithNumFmts, GridError> {
    let mut num_fmts: HashMap<u32, String> = HashMap::new();
    let mut fonts: Vec<RawFont> = Vec::new();
    let mut fills: Vec<RawFill> = Vec::new();
    let mut borders: Vec<RawBorders> = Vec::new();
    let mut cell_style_xfs: Vec<RawXf> = Vec::new();
    let mut cell_xfs: Vec<RawXf> = Vec::new();
    let mut raw_cell_styles: Vec<RawCellStyle> = Vec::new();
    let mut raw_dxfs: Vec<RawDxf> = Vec::new();
    let mut indexed_overrides: Vec<u32> = Vec::new();
    let mut mru_colors: Vec<u32> = Vec::new();
    let mut table_style_defaults = ParsedTableStyleDefaults::default();

    let mut section = StylesSection::Root;
    let mut cur_font: Option<RawFont> = None;
    let mut cur_fill: Option<RawFill> = None;
    let mut cur_border: Option<RawBorders> = None;
    let mut cur_border_side: Option<BorderSideSlot> = None;
    let mut cur_xf: Option<(bool, RawXf)> = None; // (is_cell_xf, RawXf)
    let mut cur_dxf: Option<RawDxf> = None;
    let mut grad_stop_count = 0usize;

    for_each_xml_event(bytes, "styles.xml", |ev| {
        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "numFmts" => section = StylesSection::NumFmts,
                    "fonts" => section = StylesSection::Fonts,
                    "fills" => section = StylesSection::Fills,
                    "borders" => section = StylesSection::Borders,
                    "cellStyleXfs" => section = StylesSection::CellStyleXfs,
                    "cellXfs" => section = StylesSection::CellXfs,
                    "cellStyles" => section = StylesSection::CellStyles,
                    "cellStyle" if section == StylesSection::CellStyles => {
                        if let Some(name) = get_attr(&e, "name").filter(|s| !s.is_empty()) {
                            raw_cell_styles.push(RawCellStyle {
                                name,
                                xf_id: get_attr_u32(&e, "xfId").unwrap_or(0),
                                builtin_id: get_attr_u32(&e, "builtinId"),
                                custom_builtin: get_attr_bool(&e, "customBuiltin").unwrap_or(false),
                                hidden: get_attr_bool(&e, "hidden").unwrap_or(false),
                            });
                        }
                    }
                    "dxfs" => section = StylesSection::Dxfs,
                    "tableStyles" => {
                        if let Some(v) = get_attr(&e, "defaultTableStyle") {
                            table_style_defaults.default_table_style = Some(v);
                        }
                        if let Some(v) = get_attr(&e, "defaultPivotStyle") {
                            table_style_defaults.default_pivot_style = Some(v);
                        }
                    }
                    "indexedColors" => section = StylesSection::IndexedColors,
                    "mruColors" => section = StylesSection::MruColors,
                    "dxf" if section == StylesSection::Dxfs => {
                        cur_dxf = Some(RawDxf::default());
                    }
                    _ if section == StylesSection::Dxfs && cur_dxf.is_some() => {
                        if let Some(d) = cur_dxf.as_mut() {
                            handle_dxf_start_or_empty(d, &e, true);
                        }
                    }
                    "numFmt" if section == StylesSection::NumFmts => {
                        record_num_fmt(&e, &mut num_fmts);
                    }
                    "font" if section == StylesSection::Fonts => {
                        cur_font = Some(RawFont::default());
                    }
                    "fill" if section == StylesSection::Fills => {
                        cur_fill = Some(RawFill::default());
                        grad_stop_count = 0;
                    }
                    "patternFill" if section == StylesSection::Fills => {
                        if let Some(fill) = cur_fill.as_mut() {
                            fill.pattern =
                                parse_fill_pattern(get_attr(&e, "patternType").as_deref());
                        }
                    }
                    "gradientFill" if section == StylesSection::Fills => {
                        if let Some(fill) = cur_fill.as_mut() {
                            let is_path = get_attr(&e, "type").as_deref() == Some("path");
                            fill.pattern = if is_path {
                                FillPattern::RectangularGradient
                            } else {
                                FillPattern::LinearGradient
                            };
                            fill.gradient_degree = get_attr_f64(&e, "degree")
                                .map(|d| (d.round() as i32).rem_euclid(360) as u16)
                                .unwrap_or(0);
                        }
                    }
                    "stop" if section == StylesSection::Fills => {
                        grad_stop_count += 1;
                    }
                    "border" if section == StylesSection::Borders => {
                        cur_border = Some(RawBorders {
                            diagonal_up: get_attr_bool(&e, "diagonalUp").unwrap_or(false),
                            diagonal_down: get_attr_bool(&e, "diagonalDown").unwrap_or(false),
                            ..RawBorders::default()
                        });
                    }
                    "left" | "start"
                        if section == StylesSection::Borders && cur_border.is_some() =>
                    {
                        cur_border_side = Some(BorderSideSlot::Left);
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.left, &e);
                        }
                    }
                    "right" | "end"
                        if section == StylesSection::Borders && cur_border.is_some() =>
                    {
                        cur_border_side = Some(BorderSideSlot::Right);
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.right, &e);
                        }
                    }
                    "top" if section == StylesSection::Borders && cur_border.is_some() => {
                        cur_border_side = Some(BorderSideSlot::Top);
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.top, &e);
                        }
                    }
                    "bottom" if section == StylesSection::Borders && cur_border.is_some() => {
                        cur_border_side = Some(BorderSideSlot::Bottom);
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.bottom, &e);
                        }
                    }
                    "diagonal" if section == StylesSection::Borders && cur_border.is_some() => {
                        cur_border_side = Some(BorderSideSlot::Diagonal);
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.diagonal, &e);
                        }
                    }
                    "xf" if matches!(
                        section,
                        StylesSection::CellXfs | StylesSection::CellStyleXfs
                    ) =>
                    {
                        cur_xf = Some((section == StylesSection::CellXfs, parse_xf_attrs(&e)));
                    }
                    _ => handle_leaf_style_tag(
                        &e,
                        section,
                        cur_font.as_mut(),
                        cur_fill.as_mut(),
                        cur_border.as_mut(),
                        cur_border_side,
                        cur_xf.as_mut().map(|(_, xf)| xf),
                        &mut grad_stop_count,
                        &mut indexed_overrides,
                        &mut mru_colors,
                    ),
                }
            }
            Event::Empty(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "numFmt" if section == StylesSection::NumFmts => {
                        record_num_fmt(&e, &mut num_fmts);
                    }
                    "font" if section == StylesSection::Fonts => {
                        fonts.push(RawFont::default());
                    }
                    "fill" if section == StylesSection::Fills => {
                        fills.push(RawFill::default());
                    }
                    "patternFill" if section == StylesSection::Fills => {
                        if let Some(fill) = cur_fill.as_mut() {
                            fill.pattern =
                                parse_fill_pattern(get_attr(&e, "patternType").as_deref());
                        }
                    }
                    "border" if section == StylesSection::Borders => {
                        borders.push(RawBorders {
                            diagonal_up: get_attr_bool(&e, "diagonalUp").unwrap_or(false),
                            diagonal_down: get_attr_bool(&e, "diagonalDown").unwrap_or(false),
                            ..RawBorders::default()
                        });
                    }
                    "left" | "start"
                        if section == StylesSection::Borders && cur_border.is_some() =>
                    {
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.left, &e);
                        }
                    }
                    "right" | "end"
                        if section == StylesSection::Borders && cur_border.is_some() =>
                    {
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.right, &e);
                        }
                    }
                    "top" if section == StylesSection::Borders && cur_border.is_some() => {
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.top, &e);
                        }
                    }
                    "bottom" if section == StylesSection::Borders && cur_border.is_some() => {
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.bottom, &e);
                        }
                    }
                    "diagonal" if section == StylesSection::Borders && cur_border.is_some() => {
                        if let Some(b) = cur_border.as_mut() {
                            apply_border_side_attrs(&mut b.diagonal, &e);
                        }
                    }
                    "xf" if section == StylesSection::CellXfs => {
                        cell_xfs.push(parse_xf_attrs(&e));
                    }
                    "xf" if section == StylesSection::CellStyleXfs => {
                        cell_style_xfs.push(parse_xf_attrs(&e));
                    }
                    "cellStyle" if section == StylesSection::CellStyles => {
                        if let Some(name) = get_attr(&e, "name").filter(|s| !s.is_empty()) {
                            raw_cell_styles.push(RawCellStyle {
                                name,
                                xf_id: get_attr_u32(&e, "xfId").unwrap_or(0),
                                builtin_id: get_attr_u32(&e, "builtinId"),
                                custom_builtin: get_attr_bool(&e, "customBuiltin").unwrap_or(false),
                                hidden: get_attr_bool(&e, "hidden").unwrap_or(false),
                            });
                        }
                    }
                    "dxf" if section == StylesSection::Dxfs => {
                        raw_dxfs.push(RawDxf::default());
                    }
                    "tableStyles" => {
                        if let Some(v) = get_attr(&e, "defaultTableStyle") {
                            table_style_defaults.default_table_style = Some(v);
                        }
                        if let Some(v) = get_attr(&e, "defaultPivotStyle") {
                            table_style_defaults.default_pivot_style = Some(v);
                        }
                    }
                    _ if section == StylesSection::Dxfs && cur_dxf.is_some() => {
                        if let Some(d) = cur_dxf.as_mut() {
                            handle_dxf_start_or_empty(d, &e, false);
                        }
                    }
                    _ => handle_leaf_style_tag(
                        &e,
                        section,
                        cur_font.as_mut(),
                        cur_fill.as_mut(),
                        cur_border.as_mut(),
                        cur_border_side,
                        cur_xf.as_mut().map(|(_, xf)| xf),
                        &mut grad_stop_count,
                        &mut indexed_overrides,
                        &mut mru_colors,
                    ),
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                match local.as_ref() {
                    "numFmts" | "fonts" | "fills" | "borders" | "cellStyleXfs" | "cellXfs"
                    | "cellStyles" | "dxfs" | "indexedColors" | "mruColors" => {
                        section = StylesSection::Root;
                    }
                    "font" if section == StylesSection::Dxfs => {
                        if let Some(d) = cur_dxf.as_mut() {
                            d.in_font = false;
                        }
                    }
                    "fill" if section == StylesSection::Dxfs => {
                        if let Some(d) = cur_dxf.as_mut() {
                            d.in_fill = false;
                        }
                    }
                    "border" if section == StylesSection::Dxfs => {
                        if let Some(d) = cur_dxf.as_mut() {
                            d.in_border = false;
                            d.border_side = None;
                        }
                    }
                    "left" | "start" | "right" | "end" | "top" | "bottom" | "diagonal"
                        if section == StylesSection::Dxfs
                            && cur_dxf.as_ref().is_some_and(|d| d.in_border) =>
                    {
                        if let Some(d) = cur_dxf.as_mut() {
                            d.border_side = None;
                        }
                    }
                    "dxf" if section == StylesSection::Dxfs => {
                        if let Some(d) = cur_dxf.take() {
                            raw_dxfs.push(d);
                        }
                    }
                    "font" if section == StylesSection::Fonts => {
                        if let Some(f) = cur_font.take() {
                            fonts.push(f);
                        }
                    }
                    "fill" if section == StylesSection::Fills => {
                        if let Some(f) = cur_fill.take() {
                            fills.push(f);
                        }
                    }
                    "border" if section == StylesSection::Borders => {
                        cur_border_side = None;
                        if let Some(b) = cur_border.take() {
                            borders.push(b);
                        }
                    }
                    "left" | "start" | "right" | "end" | "top" | "bottom" | "diagonal"
                        if section == StylesSection::Borders =>
                    {
                        cur_border_side = None;
                    }
                    "xf" => {
                        if let Some((is_cell_xf, xf)) = cur_xf.take() {
                            if is_cell_xf {
                                cell_xfs.push(xf);
                            } else {
                                cell_style_xfs.push(xf);
                            }
                        }
                    }
                    _ => {}
                }
            }
            _ => {}
        }
        Ok(())
    })?;

    table_style_defaults.indexed_overrides = indexed_overrides.clone();
    table_style_defaults.mru_colors = mru_colors;
    let indexed_palette = IndexedPalette::from_overrides(indexed_overrides);

    let resolve_raw_xf = |xf: &RawXf,
                          base_xf: Option<&RawXf>,
                          is_xf0: bool,
                          named_style: Option<String>|
     -> CellStyle {
        let num_fmt_id = if xf.apply_num_fmt == Some(false) {
            base_xf
                .and_then(|b| b.num_fmt_id)
                .or(xf.num_fmt_id)
                .unwrap_or(0)
        } else {
            xf.num_fmt_id
                .or_else(|| base_xf.and_then(|b| b.num_fmt_id))
                .unwrap_or(0)
        };
        let font_id = if xf.apply_font == Some(false) {
            base_xf.and_then(|b| b.font_id).or(xf.font_id).unwrap_or(0)
        } else {
            xf.font_id
                .or_else(|| base_xf.and_then(|b| b.font_id))
                .unwrap_or(0)
        };
        let fill_id = if xf.apply_fill == Some(false) {
            base_xf.and_then(|b| b.fill_id).or(xf.fill_id).unwrap_or(0)
        } else {
            xf.fill_id
                .or_else(|| base_xf.and_then(|b| b.fill_id))
                .unwrap_or(0)
        };
        let border_id = if xf.apply_border == Some(false) {
            base_xf
                .and_then(|b| b.border_id)
                .or(xf.border_id)
                .unwrap_or(0)
        } else {
            xf.border_id
                .or_else(|| base_xf.and_then(|b| b.border_id))
                .unwrap_or(0)
        };
        let alignment = if xf.apply_alignment == Some(false) {
            base_xf
                .and_then(|b| b.alignment)
                .or(xf.alignment)
                .unwrap_or_default()
        } else {
            xf.alignment
                .or_else(|| base_xf.and_then(|b| b.alignment))
                .unwrap_or_default()
        };
        let protection = if xf.apply_protection == Some(false) {
            base_xf
                .and_then(|b| b.protection)
                .or(xf.protection)
                .unwrap_or_default()
        } else {
            xf.protection
                .or_else(|| base_xf.and_then(|b| b.protection))
                .unwrap_or_default()
        };

        let mut raw_font = fonts.get(font_id as usize).cloned().unwrap_or_default();
        // A font of the theme goes by the name in the theme; the file may hold that of another
        // language.
        let themed = match raw_font.scheme {
            Some(FontScheme::Major) => theme.major_font.as_deref(),
            Some(FontScheme::Minor) => theme.minor_font.as_deref(),
            _ => None,
        };
        if let Some(name) = themed.filter(|name| *name != raw_font.name) {
            raw_font.name = name.to_string();
            raw_font.charset = None;
        }
        let mut font_color = raw_font
            .color
            .and_then(|c| c.resolve(theme, &indexed_palette));

        // Excel/openpyxl Normal style (cellXfs[0]) attaches theme="1" (black dk1) on font[0].
        // Map untinted default black on xf[0] back to `None` so `<c>` and `<c s="0">` match `style_id=0`.
        if is_xf0
            && matches!(
                raw_font.color,
                Some(ColorSpec {
                    kind: RawColorSpec::Theme(1),
                    tint: None
                })
            )
            && font_color == Some(0x000000)
        {
            font_color = None;
        }

        let mut font_family = raw_font.family;
        let mut font_scheme = raw_font.scheme;
        if is_xf0
            && raw_font.name == "Calibri"
            && (raw_font.size - 11.0).abs() < 1e-6
            && !raw_font.outline
            && !raw_font.shadow
            && raw_font.charset.is_none()
        {
            if font_family == Some(2) {
                font_family = None;
            }
            if font_scheme == Some(FontScheme::Minor) {
                font_scheme = None;
            }
        }

        let font = FontStyle {
            name: raw_font.name,
            size: raw_font.size,
            bold: raw_font.bold,
            italic: raw_font.italic,
            underline: raw_font.underline,
            strikethrough: raw_font.strikethrough,
            vert_align: raw_font.vert_align,
            color_rgb: font_color,
            outline: raw_font.outline,
            shadow: raw_font.shadow,
            family: font_family,
            charset: raw_font.charset,
            scheme: font_scheme,
        };

        let raw_fill = fills.get(fill_id as usize).cloned().unwrap_or_default();
        let fill = FillStyle {
            pattern: raw_fill.pattern,
            fg_rgb: raw_fill.fg.and_then(|c| c.resolve(theme, &indexed_palette)),
            bg_rgb: raw_fill.bg.and_then(|c| c.resolve(theme, &indexed_palette)),
            gradient_degree: raw_fill.gradient_degree,
        };

        let raw_borders = borders.get(border_id as usize).copied().unwrap_or_default();
        let resolve_edge = |re: RawBorderEdge| BorderEdge {
            line_style: re.line_style,
            weight: re.weight,
            color_rgb: re.color.and_then(|c| c.resolve(theme, &indexed_palette)),
        };
        let diag_resolved = resolve_edge(raw_borders.diagonal);
        let borders_style = BordersStyle {
            left: resolve_edge(raw_borders.left),
            right: resolve_edge(raw_borders.right),
            top: resolve_edge(raw_borders.top),
            bottom: resolve_edge(raw_borders.bottom),
            diagonal_down: if raw_borders.diagonal_down {
                diag_resolved
            } else {
                BorderEdge::default()
            },
            diagonal_up: if raw_borders.diagonal_up {
                diag_resolved
            } else {
                BorderEdge::default()
            },
        };

        let num_format = num_fmts
            .get(&num_fmt_id)
            .cloned()
            .unwrap_or_else(|| builtin_num_fmt(num_fmt_id).to_string());

        CellStyle {
            font,
            fill,
            borders: borders_style,
            alignment,
            protection,
            num_format,
            quote_prefix: xf.quote_prefix,
            named_style,
        }
    };

    let mut style_name_by_xf_id: HashMap<u32, String> = HashMap::new();
    for rcs in &raw_cell_styles {
        if rcs.xf_id == 0 && rcs.name.eq_ignore_ascii_case("Normal") {
            continue;
        }
        if rcs.xf_id > 0 {
            style_name_by_xf_id
                .entry(rcs.xf_id)
                .or_insert_with(|| rcs.name.clone());
        }
        let resolved_style = cell_style_xfs
            .get(rcs.xf_id as usize)
            .map(|sxf| resolve_raw_xf(sxf, None, false, None))
            .unwrap_or_default();
        table_style_defaults
            .named_cell_styles
            .push(crate::grid::NamedCellStyleSpec {
                name: rcs.name.clone(),
                builtin_id: rcs.builtin_id,
                custom_builtin: rcs.custom_builtin,
                hidden: rcs.hidden,
                style: resolved_style,
            });
    }

    let mut xf_style_ids = Vec::with_capacity(cell_xfs.len());
    for (xf_idx, xf) in cell_xfs.iter().enumerate() {
        let base_xf = xf.xf_id.and_then(|id| cell_style_xfs.get(id as usize));
        let named_style = xf
            .xf_id
            .filter(|&id| id > 0)
            .and_then(|id| style_name_by_xf_id.get(&id).cloned());
        let cell_style = resolve_raw_xf(xf, base_xf, xf_idx == 0, named_style);
        xf_style_ids.push(if xf_idx == 0 {
            styles.set_normal(cell_style)
        } else {
            styles.intern(cell_style)
        });
    }

    let dxf_styles = raw_dxfs
        .into_iter()
        .map(|d| resolve_raw_dxf(d, theme, &indexed_palette))
        .collect();

    Ok((
        xf_style_ids,
        indexed_palette,
        dxf_styles,
        num_fmts,
        table_style_defaults,
    ))
}

fn parse_underline_attr(e: &BytesStart<'_>) -> UnderlineStyle {
    match get_attr(e, "val").as_deref() {
        None | Some("single") => UnderlineStyle::Single,
        Some("double") => UnderlineStyle::Double,
        Some("singleAccounting") => UnderlineStyle::SingleAccounting,
        Some("doubleAccounting") => UnderlineStyle::DoubleAccounting,
        Some("none") => UnderlineStyle::None,
        Some(_) => UnderlineStyle::Single,
    }
}

fn parse_border_style_str(style: &str) -> Option<(BorderLineStyle, BorderWeight)> {
    let pair = match style {
        "none" => (BorderLineStyle::None, BorderWeight::Thin),
        "hair" => (BorderLineStyle::Continuous, BorderWeight::Hairline),
        "thin" => (BorderLineStyle::Continuous, BorderWeight::Thin),
        "medium" => (BorderLineStyle::Continuous, BorderWeight::Medium),
        "thick" => (BorderLineStyle::Continuous, BorderWeight::Thick),
        "dotted" => (BorderLineStyle::Dot, BorderWeight::Thin),
        "dashed" => (BorderLineStyle::Dash, BorderWeight::Thin),
        "mediumDashed" => (BorderLineStyle::Dash, BorderWeight::Medium),
        "dashDot" => (BorderLineStyle::DashDot, BorderWeight::Thin),
        "mediumDashDot" => (BorderLineStyle::DashDot, BorderWeight::Medium),
        "dashDotDot" => (BorderLineStyle::DashDotDot, BorderWeight::Thin),
        "mediumDashDotDot" => (BorderLineStyle::DashDotDot, BorderWeight::Medium),
        "slantDashDot" => (BorderLineStyle::SlantDashDot, BorderWeight::Medium),
        "double" => (BorderLineStyle::Double, BorderWeight::Thick),
        _ => return None,
    };
    Some(pair)
}

fn handle_dxf_start_or_empty(d: &mut RawDxf, e: &BytesStart<'_>, is_start: bool) {
    let local = e.name().local_name();
    match local.as_ref() {
        "font" => {
            d.font.get_or_insert_with(RawDxfFont::default);
            if is_start {
                d.in_font = true;
            }
        }
        "fill" => {
            d.fill.get_or_insert_with(RawDxfFill::default);
            if is_start {
                d.in_fill = true;
            }
        }
        "border" => {
            let b = d.borders.get_or_insert_with(RawDxfBorders::default);
            b.diagonal_up = get_attr_bool(e, "diagonalUp").unwrap_or(b.diagonal_up);
            b.diagonal_down = get_attr_bool(e, "diagonalDown").unwrap_or(b.diagonal_down);
            if is_start {
                d.in_border = true;
            }
        }
        "numFmt" => {
            if let Some(code) = get_attr(e, "formatCode") {
                d.num_fmt = Some(super::unescape_ooxml_text(&code));
            } else if let Some(id) = get_attr_u32(e, "numFmtId") {
                d.num_fmt = Some(builtin_num_fmt(id).to_string());
            }
        }
        _ if d.in_font => {
            let font = d.font.get_or_insert_with(RawDxfFont::default);
            match local.as_ref() {
                "name" | "rFont" => {
                    if let Some(val) = get_attr(e, "val") {
                        let trimmed = val.trim();
                        if !trimmed.is_empty() {
                            font.name = Some(trimmed.to_string());
                        }
                    }
                }
                "b" => font.bold = Some(get_attr_bool(e, "val").unwrap_or(true)),
                "i" => font.italic = Some(get_attr_bool(e, "val").unwrap_or(true)),
                "strike" => font.strikethrough = Some(get_attr_bool(e, "val").unwrap_or(true)),
                "u" => font.underline = Some(parse_underline_attr(e)),
                "color" => font.color = parse_color_element(e),
                _ => {}
            }
        }
        _ if d.in_fill => {
            let fill = d.fill.get_or_insert_with(RawDxfFill::default);
            match local.as_ref() {
                "patternFill" => {
                    if let Some(pt) = get_attr(e, "patternType") {
                        fill.pattern = Some(parse_fill_pattern(Some(&pt)));
                    }
                }
                "gradientFill" => {
                    let is_path = get_attr(e, "type").as_deref() == Some("path");
                    fill.pattern = Some(if is_path {
                        FillPattern::RectangularGradient
                    } else {
                        FillPattern::LinearGradient
                    });
                }
                "stop" => fill.grad_stop_count += 1,
                "fgColor" => fill.fg = parse_color_element(e),
                "bgColor" => fill.bg = parse_color_element(e),
                "color" => {
                    if let Some(c) = parse_color_element(e) {
                        if fill.grad_stop_count <= 1 && fill.fg.is_none() {
                            fill.fg = Some(c);
                        } else {
                            fill.bg = Some(c);
                        }
                    }
                }
                _ => {}
            }
        }
        _ if d.in_border => {
            let borders = d.borders.get_or_insert_with(RawDxfBorders::default);
            let slot = match local.as_ref() {
                "left" | "start" => Some(BorderSideSlot::Left),
                "right" | "end" => Some(BorderSideSlot::Right),
                "top" => Some(BorderSideSlot::Top),
                "bottom" => Some(BorderSideSlot::Bottom),
                "diagonal" => Some(BorderSideSlot::Diagonal),
                "color" => {
                    if let Some(side) = d.border_side {
                        let color = parse_color_element(e);
                        let target = match side {
                            BorderSideSlot::Left => &mut borders.left,
                            BorderSideSlot::Right => &mut borders.right,
                            BorderSideSlot::Top => &mut borders.top,
                            BorderSideSlot::Bottom => &mut borders.bottom,
                            BorderSideSlot::Diagonal => &mut borders.diagonal,
                        };
                        if let Some(c) = color {
                            target.get_or_insert_with(RawDxfBorderEdge::default).color = Some(c);
                        }
                    }
                    None
                }
                _ => None,
            };
            if let Some(side) = slot {
                if is_start {
                    d.border_side = Some(side);
                }
                if let Some(style_str) = get_attr(e, "style") {
                    if let Some((ls, w)) = parse_border_style_str(&style_str) {
                        let target = match side {
                            BorderSideSlot::Left => &mut borders.left,
                            BorderSideSlot::Right => &mut borders.right,
                            BorderSideSlot::Top => &mut borders.top,
                            BorderSideSlot::Bottom => &mut borders.bottom,
                            BorderSideSlot::Diagonal => &mut borders.diagonal,
                        };
                        let edge = target.get_or_insert_with(RawDxfBorderEdge::default);
                        edge.line_style = Some(ls);
                        edge.weight = Some(w);
                    }
                }
            }
        }
        _ => {}
    }
}

fn resolve_raw_dxf(raw: RawDxf, theme: &ThemePalette, indexed: &IndexedPalette) -> DxfStyle {
    let font = raw.font.map(|f| DxfFont {
        name: f.name,
        bold: f.bold,
        italic: f.italic,
        underline: f.underline,
        strikethrough: f.strikethrough,
        color_rgb: f.color.and_then(|c| c.resolve(theme, indexed)),
    });
    let fill = raw.fill.map(|fl| DxfFill {
        pattern: fl.pattern,
        fg_rgb: fl.fg.and_then(|c| c.resolve(theme, indexed)),
        bg_rgb: fl.bg.and_then(|c| c.resolve(theme, indexed)),
    });
    let borders = raw.borders.map(|bd| {
        let map_edge = |opt: Option<RawDxfBorderEdge>| -> Option<DxfBorderEdge> {
            let re = opt?;
            if re.is_empty() {
                return None;
            }
            Some(DxfBorderEdge {
                line_style: re.line_style,
                weight: re.weight,
                color_rgb: re.color.and_then(|c| c.resolve(theme, indexed)),
            })
        };
        let diag = map_edge(bd.diagonal);
        DxfBorders {
            left: map_edge(bd.left),
            right: map_edge(bd.right),
            top: map_edge(bd.top),
            bottom: map_edge(bd.bottom),
            diagonal_down: if bd.diagonal_down { diag } else { None },
            diagonal_up: if bd.diagonal_up { diag } else { None },
        }
    });
    let mut style = DxfStyle {
        font,
        fill,
        borders,
        num_fmt: raw.num_fmt,
    };
    style.canonicalize();
    style
}

#[allow(clippy::too_many_arguments)]
fn handle_leaf_style_tag(
    e: &BytesStart<'_>,
    section: StylesSection,
    cur_font: Option<&mut RawFont>,
    cur_fill: Option<&mut RawFill>,
    cur_border: Option<&mut RawBorders>,
    cur_border_side: Option<BorderSideSlot>,
    cur_xf: Option<&mut RawXf>,
    grad_stop_count: &mut usize,
    indexed_overrides: &mut Vec<u32>,
    mru_colors: &mut Vec<u32>,
) {
    let local = e.name().local_name();
    match section {
        StylesSection::Fonts => {
            if let Some(font) = cur_font {
                match local.as_ref() {
                    "name" | "rFont" => {
                        if let Some(val) = get_attr(e, "val") {
                            let trimmed = val.trim();
                            if !trimmed.is_empty() {
                                font.name = trimmed.to_string();
                            }
                        }
                    }
                    "sz" => {
                        if let Some(sz) = get_attr_f64(e, "val") {
                            font.size = sz.clamp(1.0, 409.0);
                        }
                    }
                    "b" => font.bold = get_attr_bool(e, "val").unwrap_or(true),
                    "i" => font.italic = get_attr_bool(e, "val").unwrap_or(true),
                    "strike" => font.strikethrough = get_attr_bool(e, "val").unwrap_or(true),
                    "outline" => font.outline = get_attr_bool(e, "val").unwrap_or(true),
                    "shadow" => font.shadow = get_attr_bool(e, "val").unwrap_or(true),
                    "family" => {
                        font.family = get_attr_u32(e, "val").and_then(|v| u8::try_from(v).ok());
                    }
                    "charset" => {
                        font.charset = get_attr_u32(e, "val").and_then(|v| u8::try_from(v).ok());
                    }
                    "scheme" => {
                        font.scheme = get_attr(e, "val")
                            .as_deref()
                            .and_then(FontScheme::parse_ooxml);
                    }
                    "u" => {
                        font.underline = match get_attr(e, "val").as_deref() {
                            None | Some("single") => UnderlineStyle::Single,
                            Some("double") => UnderlineStyle::Double,
                            Some("singleAccounting") => UnderlineStyle::SingleAccounting,
                            Some("doubleAccounting") => UnderlineStyle::DoubleAccounting,
                            Some("none") => UnderlineStyle::None,
                            Some(_) => UnderlineStyle::Single,
                        };
                    }
                    "vertAlign" => {
                        if let Some(val) = get_attr(e, "val") {
                            if let Some(va) = FontVertAlign::parse_str(&val) {
                                font.vert_align = va;
                            }
                        }
                    }
                    "color" => {
                        font.color = parse_color_element(e);
                    }
                    _ => {}
                }
            }
        }
        StylesSection::Fills => {
            if let Some(fill) = cur_fill {
                match local.as_ref() {
                    "fgColor" => fill.fg = parse_color_element(e),
                    "bgColor" => fill.bg = parse_color_element(e),
                    "color" => {
                        if let Some(c) = parse_color_element(e) {
                            if *grad_stop_count <= 1 && fill.fg.is_none() {
                                fill.fg = Some(c);
                            } else {
                                fill.bg = Some(c);
                            }
                        }
                    }
                    _ => {}
                }
            }
        }
        StylesSection::Borders => {
            if let (Some(border), Some(side)) = (cur_border, cur_border_side) {
                if local.as_ref() == "color" {
                    let color = parse_color_element(e);
                    let edge = match side {
                        BorderSideSlot::Left => &mut border.left,
                        BorderSideSlot::Right => &mut border.right,
                        BorderSideSlot::Top => &mut border.top,
                        BorderSideSlot::Bottom => &mut border.bottom,
                        BorderSideSlot::Diagonal => &mut border.diagonal,
                    };
                    edge.color = color;
                }
            }
        }
        StylesSection::CellXfs | StylesSection::CellStyleXfs => {
            if let Some(xf) = cur_xf {
                match local.as_ref() {
                    "alignment" => xf.alignment = Some(parse_alignment_attrs(e)),
                    "protection" => xf.protection = Some(parse_protection_attrs(e)),
                    _ => {}
                }
            }
        }
        StylesSection::IndexedColors if local.as_ref() == "rgbColor" => {
            if let Some(rgb) = get_attr(e, "rgb").and_then(|s| parse_argb_hex(&s)) {
                indexed_overrides.push(rgb);
            }
        }
        StylesSection::MruColors if local.as_ref() == "color" => {
            if let Some(rgb) = get_attr(e, "rgb").and_then(|s| parse_argb_hex(&s)) {
                mru_colors.push(rgb);
            }
        }
        _ => {}
    }
}

fn unescape_num_fmt_code(s: &str) -> String {
    if !s.contains("_x") {
        return s.to_owned();
    }
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if i + 7 <= bytes.len()
            && bytes[i] == b'_'
            && bytes[i + 1] == b'x'
            && bytes[i + 6] == b'_'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
        {
            if let Ok(code1) = u16::from_str_radix(&s[i + 2..i + 6], 16) {
                if (0xD800..=0xDBFF).contains(&code1) {
                    let gap = if i + 7 < bytes.len() && bytes[i + 7] == b'\\' {
                        1
                    } else {
                        0
                    };
                    let j = i + 7 + gap;
                    if j + 7 <= bytes.len()
                        && bytes[j] == b'_'
                        && bytes[j + 1] == b'x'
                        && bytes[j + 6] == b'_'
                        && bytes[j + 2..j + 6].iter().all(u8::is_ascii_hexdigit)
                    {
                        if let Ok(code2) = u16::from_str_radix(&s[j + 2..j + 6], 16) {
                            if (0xDC00..=0xDFFF).contains(&code2) {
                                let cp = 0x10000
                                    + ((((code1 as u32) - 0xD800) << 10)
                                        | ((code2 as u32) - 0xDC00));
                                if let Some(ch) = char::from_u32(cp) {
                                    out.push(ch);
                                    i = j + 7;
                                    continue;
                                }
                            }
                        }
                    }
                }
                out.push_str(&crate::formula::excel_formula_xll_calc::excel_utf16_to_str(
                    &[code1],
                ));
                i += 7;
                continue;
            }
        }
        if let Some(ch) = s[i..].chars().next() {
            out.push(ch);
            i += ch.len_utf8();
        } else {
            break;
        }
    }
    out
}

fn record_num_fmt(e: &BytesStart<'_>, num_fmts: &mut HashMap<u32, String>) {
    if let (Some(id), Some(code)) = (get_attr_u32(e, "numFmtId"), get_attr(e, "formatCode")) {
        let mut dec = unescape_num_fmt_code(&code);
        // Excel 16 escapes `General:` as `General\:` in `styles.xml`.
        if dec.contains("General\\:") {
            dec = dec.replace("General\\:", "General:");
        }
        // Excel 16 writes fraction literal space (`0 3/5`) as `0\ \3/5` in `styles.xml`.
        // Normalize unquoted `\ ` back to ` ` while keeping escaped digits (`\3`) intact.
        if dec.contains("\\ ") && dec.contains('/') {
            let mut norm = String::with_capacity(dec.len());
            let bs = dec.as_bytes();
            let mut i = 0usize;
            let mut in_q = false;
            while i < bs.len() {
                if bs[i] == b'"' {
                    in_q = !in_q;
                    norm.push('"');
                    i += 1;
                } else if !in_q && bs[i] == b'\\' && i + 1 < bs.len() && bs[i + 1] == b' ' {
                    norm.push(' ');
                    i += 2;
                } else if let Some(ch) = dec[i..].chars().next() {
                    norm.push(ch);
                    i += ch.len_utf8();
                } else {
                    break;
                }
            }
            dec = norm;
        }
        num_fmts.insert(id, dec);
    }
}

fn parse_xf_attrs(e: &BytesStart<'_>) -> RawXf {
    RawXf {
        num_fmt_id: get_attr_u32(e, "numFmtId"),
        font_id: get_attr_u32(e, "fontId"),
        fill_id: get_attr_u32(e, "fillId"),
        border_id: get_attr_u32(e, "borderId"),
        xf_id: get_attr_u32(e, "xfId"),
        apply_num_fmt: get_attr_bool(e, "applyNumberFormat"),
        apply_font: get_attr_bool(e, "applyFont"),
        apply_fill: get_attr_bool(e, "applyFill"),
        apply_border: get_attr_bool(e, "applyBorder"),
        apply_alignment: get_attr_bool(e, "applyAlignment"),
        alignment: None,
        apply_protection: get_attr_bool(e, "applyProtection"),
        protection: None,
        quote_prefix: get_attr_bool(e, "quotePrefix").unwrap_or(false),
    }
}

fn parse_protection_attrs(e: &BytesStart<'_>) -> ProtectionStyle {
    ProtectionStyle {
        locked: get_attr_bool(e, "locked").unwrap_or(true),
        hidden: get_attr_bool(e, "hidden").unwrap_or(false),
    }
}

fn parse_alignment_attrs(e: &BytesStart<'_>) -> AlignmentStyle {
    let horizontal = match get_attr(e, "horizontal").as_deref() {
        Some("left") => HorizontalAlign::Left,
        Some("center") => HorizontalAlign::Center,
        Some("right") => HorizontalAlign::Right,
        Some("fill") => HorizontalAlign::Fill,
        Some("justify") => HorizontalAlign::Justify,
        Some("centerContinuous") => HorizontalAlign::CenterAcrossSelection,
        Some("distributed") => HorizontalAlign::Distributed,
        _ => HorizontalAlign::General,
    };
    let vertical = match get_attr(e, "vertical").as_deref() {
        Some("top") => VerticalAlign::Top,
        Some("center") => VerticalAlign::Center,
        Some("justify") => VerticalAlign::Justify,
        Some("distributed") => VerticalAlign::Distributed,
        _ => VerticalAlign::Bottom,
    };
    let wrap_text = get_attr_bool(e, "wrapText").unwrap_or(false);
    let shrink_to_fit = get_attr_bool(e, "shrinkToFit").unwrap_or(false);
    let indent = get_attr_u32(e, "indent").unwrap_or(0).min(255) as u8;
    let text_rotation = match get_attr(e, "textRotation").and_then(|s| s.trim().parse::<i32>().ok())
    {
        Some(255) => 255,
        Some(v) if (0..=90).contains(&v) => v as i16,
        Some(v) if (91..=180).contains(&v) => (90 - v) as i16,
        Some(v) if (-90..0).contains(&v) => v as i16,
        _ => 0,
    };
    let reading_order = get_attr_u32(e, "readingOrder")
        .filter(|&v| v <= 2)
        .unwrap_or(0) as u8;
    let justify_last_line = get_attr_bool(e, "justifyLastLine").unwrap_or(false);
    AlignmentStyle {
        horizontal,
        vertical,
        wrap_text,
        shrink_to_fit,
        indent,
        text_rotation,
        reading_order,
        justify_last_line,
    }
}

fn parse_fill_pattern(pattern_type: Option<&str>) -> FillPattern {
    match pattern_type {
        None | Some("none") => FillPattern::None,
        Some("solid") => FillPattern::Solid,
        Some("darkGray") => FillPattern::Gray75,
        Some("mediumGray") => FillPattern::Gray50,
        Some("lightGray") => FillPattern::Gray25,
        Some("gray125") => FillPattern::Gray16,
        Some("gray0625") => FillPattern::Gray8,
        Some("darkHorizontal") => FillPattern::Horizontal,
        Some("darkVertical") => FillPattern::Vertical,
        Some("darkDown") => FillPattern::Down,
        Some("darkUp") => FillPattern::Up,
        Some("darkGrid") => FillPattern::Checker,
        Some("darkTrellis") => FillPattern::SemiGray75,
        Some("lightHorizontal") => FillPattern::LightHorizontal,
        Some("lightVertical") => FillPattern::LightVertical,
        Some("lightDown") => FillPattern::LightDown,
        Some("lightUp") => FillPattern::LightUp,
        Some("lightGrid") => FillPattern::Grid,
        Some("lightTrellis") => FillPattern::CrissCross,
        _ => FillPattern::None,
    }
}

fn apply_border_side_attrs(edge: &mut RawBorderEdge, e: &BytesStart<'_>) {
    if let Some(style) = get_attr(e, "style") {
        let (ls, w) =
            parse_border_style_str(&style).unwrap_or((BorderLineStyle::None, BorderWeight::Thin));
        edge.line_style = ls;
        edge.weight = w;
    }
}
