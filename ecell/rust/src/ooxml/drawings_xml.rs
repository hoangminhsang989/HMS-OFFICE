use std::collections::{HashMap, HashSet};
use std::io::Write;
use std::sync::Arc;

use quick_xml::events::{BytesDecl, BytesStart, BytesText, Event};
use quick_xml::Writer;

use crate::grid::{
    anchor_point_to_px, content_type_for_extension, normalize_drawing_z_orders, px_to_anchor_point,
    resolve_drawing_rect, AnchorKind, AnchorPlacement, AnchorPoint, ChartExSource, ChartSpec,
    DrawingKind, DrawingObject, GridError, HorizontalAlign, MediaAsset, PivotSlicer, PivotTimeline,
    ShapePreset, ShapeStyle, ShapeTextAnchor, Workbook, Worksheet, DEFAULT_COL_WIDTH,
    DEFAULT_ROW_HEIGHT, EMU_PER_PT, EMU_PER_PX, EMU_ROT_PER_DEG,
};
use crate::{MAX_COLS, MAX_ROWS};

use super::chartex_xml::{NS_CX, REL_CHARTEX, REL_CHART_COLORS, REL_CHART_STYLE};
use super::charts_xml::parse_chart_xml;
use super::drawing_source::{lies_on_side, source_for_file, source_of, split_objects};
use super::reader::{parse_relationships, RelationshipEntry};
use super::theme::{parse_argb_hex, ThemePalette};
use super::{
    decode_xml_to_utf8, escape_ooxml_text, for_each_xml_event, get_attr, get_attr_bool,
    get_attr_u32, needs_xml_space_preserve, normalize_zip_path, push_xml_text_or_ref,
    relative_rel_target, rels_path_for_part, unescape_ooxml_text, OoxmlArchiveCache,
};

pub(crate) const NS_XDR: &str =
    "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub(crate) const NS_A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub(crate) const NS_C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
pub(crate) const NS_REL: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const NS_PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
pub(crate) const NS_MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
pub(crate) const NS_A14: &str = "http://schemas.microsoft.com/office/drawing/2010/main";
pub(crate) const NS_SLE: &str = "http://schemas.microsoft.com/office/drawing/2010/slicer";
pub(crate) const NS_TSLE: &str = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";

pub(crate) const REL_IMAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
pub(crate) const REL_CHART: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";

#[derive(Debug, Clone)]
pub(crate) struct DrawingOutRel {
    pub(crate) id: String,
    pub(crate) rel_type: String,
    pub(crate) target: String,
    pub(crate) external: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum AnchorFrameKind {
    TwoCell,
    OneCell,
    Absolute,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PointSlot {
    From,
    To,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum PointField {
    Col,
    ColOff,
    Row,
    RowOff,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ObjectFlavor {
    Shape {
        is_cxn: bool,
    },
    Picture,
    GraphicFrame,
    /// A group or ink: kept as its file has it.
    Whole,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum ColorTarget {
    None,
    ShapeFill,
    LineStroke,
    TextFont,
    StyleFillRef,
    StyleLineRef,
    StyleFontRef,
}

#[derive(Debug, Clone)]
struct PendingColor {
    rgb: u32,
    alpha: f64,
}

struct PendingObject {
    flavor: ObjectFlavor,
    id: u32,
    name: String,
    descr: String,
    hidden: bool,
    locks_attr: bool,
    is_txbox: bool,
    rotation_deg: f64,
    prst_raw: String,
    style: ShapeStyle,
    explicit_no_fill: bool,
    explicit_no_stroke: bool,
    style_fill_idx: u32,
    style_fill_rgb: Option<u32>,
    style_ln_idx: u32,
    style_ln_rgb: Option<u32>,
    text: String,
    para_count: usize,
    algn_set: bool,
    rpr_set: bool,
    font_rgb_set: bool,
    embed_rid: Option<String>,
    chart_rid: Option<String>,
    camera_range: Option<String>,
}

impl PendingObject {
    fn new(flavor: ObjectFlavor) -> Self {
        Self {
            flavor,
            id: 0,
            name: String::new(),
            descr: String::new(),
            hidden: false,
            locks_attr: false,
            is_txbox: false,
            rotation_deg: 0.0,
            prst_raw: if matches!(flavor, ObjectFlavor::Shape { is_cxn: true }) {
                "line".to_string()
            } else {
                String::new()
            },
            style: ShapeStyle::default(),
            explicit_no_fill: false,
            explicit_no_stroke: false,
            style_fill_idx: 0,
            style_fill_rgb: None,
            style_ln_idx: 0,
            style_ln_rgb: None,
            text: String::new(),
            para_count: 0,
            algn_set: false,
            rpr_set: false,
            font_rgb_set: false,
            embed_rid: None,
            chart_rid: None,
            camera_range: None,
        }
    }
}

struct PendingAnchor {
    kind: AnchorFrameKind,
    edit_as: AnchorPlacement,
    from: Option<AnchorPoint>,
    to: Option<AnchorPoint>,
    pos: Option<(i64, i64)>,
    ext: Option<(i64, i64)>,
    client_locks: Option<bool>,
    slicer_name: Option<String>,
    timeline_name: Option<String>,
    obj: Option<PendingObject>,
}

impl PendingAnchor {
    fn new(kind: AnchorFrameKind, edit_as: AnchorPlacement) -> Self {
        Self {
            kind,
            edit_as,
            from: None,
            to: None,
            pos: None,
            ext: None,
            client_locks: None,
            slicer_name: None,
            timeline_name: None,
            obj: None,
        }
    }
}

fn get_attr_i64(e: &BytesStart<'_>, local_name: &str) -> Option<i64> {
    get_attr(e, local_name).and_then(|s| s.trim().parse::<i64>().ok())
}

fn scale_rgb_shade(rgb: u32, factor: f64) -> u32 {
    let f = factor.clamp(0.0, 1.0);
    let r = ((((rgb >> 16) & 0xFF) as f64) * f)
        .round()
        .clamp(0.0, 255.0) as u32;
    let g = ((((rgb >> 8) & 0xFF) as f64) * f).round().clamp(0.0, 255.0) as u32;
    let b = (((rgb & 0xFF) as f64) * f).round().clamp(0.0, 255.0) as u32;
    (r << 16) | (g << 8) | b
}

fn scale_rgb_tint(rgb: u32, factor: f64) -> u32 {
    let f = factor.clamp(0.0, 1.0);
    let mix = |c: u32| -> u32 {
        ((c as f64) * f + 255.0 * (1.0 - f))
            .round()
            .clamp(0.0, 255.0) as u32
    };
    (mix((rgb >> 16) & 0xFF) << 16) | (mix((rgb >> 8) & 0xFF) << 8) | mix(rgb & 0xFF)
}

fn apply_lum_mod_off(rgb: u32, mod_factor: Option<f64>, off_factor: Option<f64>) -> u32 {
    let m = mod_factor.unwrap_or(1.0);
    let o = off_factor.unwrap_or(0.0);
    let adj = |c: u32| -> u32 { ((c as f64) * m + 255.0 * o).round().clamp(0.0, 255.0) as u32 };
    (adj((rgb >> 16) & 0xFF) << 16) | (adj((rgb >> 8) & 0xFF) << 8) | adj(rgb & 0xFF)
}

fn parse_dml_algn(algn: &str) -> HorizontalAlign {
    match algn.trim() {
        "ctr" => HorizontalAlign::Center,
        "r" => HorizontalAlign::Right,
        "just" | "justLow" => HorizontalAlign::Justify,
        "dist" => HorizontalAlign::Distributed,
        _ => HorizontalAlign::Left,
    }
}

fn dml_algn_str(h: HorizontalAlign) -> &'static str {
    match h {
        HorizontalAlign::Center | HorizontalAlign::CenterAcrossSelection => "ctr",
        HorizontalAlign::Right => "r",
        HorizontalAlign::Justify => "just",
        HorizontalAlign::Distributed => "dist",
        HorizontalAlign::General | HorizontalAlign::Left | HorizontalAlign::Fill => "l",
    }
}

fn commit_color(
    target: ColorTarget,
    col: Option<PendingColor>,
    lum_mod: Option<f64>,
    lum_off: Option<f64>,
    obj: &mut PendingObject,
) {
    let Some(mut pc) = col else {
        return;
    };
    if lum_mod.is_some() || lum_off.is_some() {
        pc.rgb = apply_lum_mod_off(pc.rgb, lum_mod, lum_off);
    }
    match target {
        ColorTarget::ShapeFill => {
            obj.style.fill_rgb = Some(pc.rgb);
            obj.style.fill_alpha = pc.alpha;
        }
        ColorTarget::LineStroke => {
            obj.style.stroke_rgb = Some(pc.rgb);
        }
        ColorTarget::TextFont => {
            if !obj.font_rgb_set {
                obj.style.font_rgb = Some(pc.rgb);
                obj.font_rgb_set = true;
            }
        }
        ColorTarget::StyleFillRef => {
            obj.style_fill_rgb = Some(pc.rgb);
        }
        ColorTarget::StyleLineRef => {
            obj.style_ln_rgb = Some(pc.rgb);
        }
        ColorTarget::StyleFontRef => {
            if !obj.font_rgb_set {
                obj.style.font_rgb = Some(pc.rgb);
            }
        }
        ColorTarget::None => {}
    }
}

fn apply_client_data(anchor: &mut PendingAnchor, e: &BytesStart<'_>) {
    if let Some(fl) = get_attr_bool(e, "fLocksWithSheet") {
        anchor.client_locks = Some(fl);
    }
}

fn apply_cnv_pr(obj: &mut PendingObject, e: &BytesStart<'_>) {
    if let Some(id) = get_attr_u32(e, "id") {
        obj.id = id;
    }
    if let Some(name) = get_attr(e, "name") {
        obj.name = unescape_ooxml_text(&name);
    }
    if let Some(descr) = get_attr(e, "descr") {
        obj.descr = unescape_ooxml_text(&descr);
    }
    if let Some(h) = get_attr_bool(e, "hidden") {
        obj.hidden = h;
    }
}

/// Parses an OOXML `xl/drawings/drawing*.xml` payload into worksheet `DrawingObject`s,
/// interning referenced `xl/media/*` assets into `wb` and parsing `xl/charts/chart*.xml` parts.
#[allow(clippy::too_many_arguments)]
pub(crate) fn parse_drawing_xml(
    drawing_bytes: &[u8],
    drawing_path: &str,
    drawing_rels: &[RelationshipEntry],
    cache: &OoxmlArchiveCache,
    theme: &ThemePalette,
    sheet_name: &str,
    wb: &mut Workbook,
    out_drawings: &mut Vec<DrawingObject>,
    out_charts: &mut Vec<ChartSpec>,
    out_slicer_anchors: &mut HashMap<String, AnchorKind>,
    out_timeline_anchors: &mut HashMap<String, AnchorKind>,
    managed_media_lower: &mut HashSet<String>,
    managed_chart_lower: &mut HashSet<String>,
    unmanaged_chart_targets: &mut HashMap<u32, String>,
    next_chart_id: &mut u32,
) -> Result<(), GridError> {
    let rel_map: HashMap<&str, &RelationshipEntry> =
        drawing_rels.iter().map(|r| (r.id.as_str(), r)).collect();

    let mut cur_anchor: Option<PendingAnchor> = None;
    let mut point_slot: Option<PointSlot> = None;
    let mut cur_point = AnchorPoint::default();
    let mut point_field: Option<PointField> = None;
    let mut point_buf = String::new();

    let mut raw_objects = split_objects(drawing_bytes);
    let mut anchors_seen = 0usize;
    // Inside `a14:hiddenFill` and its like: colours that a shape without them would have.
    let mut hidden_depth = 0usize;
    let mut group_depth = 0usize;
    let mut mc_fallback_depth = 0usize;
    let mut in_sp_pr = false;
    let mut in_ln = false;
    let mut in_tx_body = false;
    let mut in_style = false;
    let mut in_rpr = false;
    let mut in_t = false;
    let mut t_buf = String::new();

    let mut color_target = ColorTarget::None;
    let mut in_solid_fill = false;
    let mut cur_color: Option<PendingColor> = None;
    let mut lum_mod: Option<f64> = None;
    let mut lum_off: Option<f64> = None;

    let mut used_ids: HashSet<u32> = out_drawings.iter().map(|d| d.id).collect();
    let mut next_fallback_id: u32 = used_ids.iter().copied().max().unwrap_or(0) + 1;

    for_each_xml_event(drawing_bytes, drawing_path, |ev| {
        match ev {
            Event::Start(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();

                if group_depth > 0 {
                    if tag == "grpSp" {
                        group_depth += 1;
                    }
                    return Ok(());
                }
                if mc_fallback_depth > 0 {
                    if tag == "Fallback" {
                        mc_fallback_depth += 1;
                    }
                    return Ok(());
                }
                if tag == "Fallback" {
                    mc_fallback_depth = 1;
                    return Ok(());
                }

                if hidden_depth > 0 {
                    hidden_depth += 1;
                    return Ok(());
                }
                if matches!(
                    tag,
                    "hiddenFill" | "hiddenLine" | "hiddenEffects" | "hiddenScene3d" | "hiddenSp3d"
                ) {
                    hidden_depth = 1;
                    return Ok(());
                }

                if cur_anchor.is_none() {
                    if matches!(tag, "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor") {
                        anchors_seen += 1;
                    }
                    match tag {
                        "twoCellAnchor" => {
                            let edit_as = get_attr(&e, "editAs")
                                .as_deref()
                                .and_then(AnchorPlacement::parse_edit_as)
                                .unwrap_or(AnchorPlacement::MoveAndSize);
                            cur_anchor =
                                Some(PendingAnchor::new(AnchorFrameKind::TwoCell, edit_as));
                        }
                        "oneCellAnchor" => {
                            cur_anchor = Some(PendingAnchor::new(
                                AnchorFrameKind::OneCell,
                                AnchorPlacement::Move,
                            ));
                        }
                        "absoluteAnchor" => {
                            cur_anchor = Some(PendingAnchor::new(
                                AnchorFrameKind::Absolute,
                                AnchorPlacement::FreeFloating,
                            ));
                        }
                        _ => {}
                    }
                    return Ok(());
                }

                let anchor = cur_anchor.as_mut().expect("checked");
                if tag == "grpSp" {
                    if anchor.obj.is_none() {
                        anchor.obj = Some(PendingObject::new(ObjectFlavor::Whole));
                    }
                    group_depth += 1;
                    return Ok(());
                }
                if tag == "clientData" {
                    apply_client_data(anchor, &e);
                    return Ok(());
                }
                if anchor.obj.is_none() {
                    match tag {
                        "from" => {
                            point_slot = Some(PointSlot::From);
                            cur_point = AnchorPoint::default();
                        }
                        "to" => {
                            point_slot = Some(PointSlot::To);
                            cur_point = AnchorPoint::default();
                        }
                        "col" if point_slot.is_some() => {
                            point_field = Some(PointField::Col);
                            point_buf.clear();
                        }
                        "colOff" if point_slot.is_some() => {
                            point_field = Some(PointField::ColOff);
                            point_buf.clear();
                        }
                        "row" if point_slot.is_some() => {
                            point_field = Some(PointField::Row);
                            point_buf.clear();
                        }
                        "rowOff" if point_slot.is_some() => {
                            point_field = Some(PointField::RowOff);
                            point_buf.clear();
                        }
                        "pos" => {
                            let x = get_attr_i64(&e, "x").unwrap_or(0);
                            let y = get_attr_i64(&e, "y").unwrap_or(0);
                            anchor.pos = Some((x, y));
                        }
                        "ext" => {
                            let cx = get_attr_i64(&e, "cx").unwrap_or(0);
                            let cy = get_attr_i64(&e, "cy").unwrap_or(0);
                            anchor.ext = Some((cx, cy));
                        }
                        "sp" => {
                            anchor.obj =
                                Some(PendingObject::new(ObjectFlavor::Shape { is_cxn: false }));
                        }
                        "cxnSp" => {
                            anchor.obj =
                                Some(PendingObject::new(ObjectFlavor::Shape { is_cxn: true }));
                        }
                        "pic" => {
                            anchor.obj = Some(PendingObject::new(ObjectFlavor::Picture));
                        }
                        "graphicFrame" => {
                            anchor.obj = Some(PendingObject::new(ObjectFlavor::GraphicFrame));
                        }
                        "contentPart" => {
                            anchor.obj = Some(PendingObject::new(ObjectFlavor::Whole));
                        }
                        _ => {}
                    }
                    return Ok(());
                }

                if (tag == "slicer" || tag == "timeslicer")
                    && anchor
                        .obj
                        .as_ref()
                        .is_some_and(|o| o.flavor == ObjectFlavor::GraphicFrame)
                {
                    if let Some(sname) = get_attr(&e, "name") {
                        let dec = unescape_ooxml_text(&sname);
                        if tag == "timeslicer" {
                            anchor.timeline_name = Some(dec);
                        } else {
                            anchor.slicer_name = Some(dec);
                        }
                    }
                    return Ok(());
                }

                let obj = anchor.obj.as_mut().expect("checked");
                match tag {
                    "cNvPr" => apply_cnv_pr(obj, &e),
                    "cNvSpPr" => {
                        if get_attr_bool(&e, "txBox") == Some(true) {
                            obj.is_txbox = true;
                        }
                    }
                    "cameraTool" => {
                        if let Some(cr) = get_attr(&e, "cellRange") {
                            let cleaned = unescape_ooxml_text(cr.trim());
                            if !cleaned.is_empty() {
                                obj.camera_range = Some(cleaned);
                            }
                        }
                    }
                    "spLocks" | "picLocks" => {
                        if get_attr_bool(&e, "noMove") == Some(true)
                            || get_attr_bool(&e, "noResize") == Some(true)
                        {
                            obj.locks_attr = true;
                        }
                    }
                    "spPr" => in_sp_pr = true,
                    "xfrm" if in_sp_pr || obj.flavor == ObjectFlavor::GraphicFrame => {
                        if let Some(rot) = get_attr_i64(&e, "rot") {
                            obj.rotation_deg = (rot as f64) / EMU_ROT_PER_DEG;
                        }
                    }
                    "prstGeom" if in_sp_pr => {
                        if let Some(prst) = get_attr(&e, "prst") {
                            obj.prst_raw = prst;
                        }
                    }
                    "ln" if in_sp_pr => {
                        in_ln = true;
                        if let Some(w_emu) = get_attr_i64(&e, "w") {
                            obj.style.stroke_width_pt = (w_emu.max(0) as f64) / EMU_PER_PT;
                        }
                    }
                    "txBody" => {
                        in_tx_body = true;
                        obj.para_count = 0;
                    }
                    "style" => in_style = true,
                    "fillRef" if in_style => {
                        obj.style_fill_idx = get_attr_u32(&e, "idx").unwrap_or(0);
                        color_target = ColorTarget::StyleFillRef;
                        cur_color = None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "lnRef" if in_style => {
                        obj.style_ln_idx = get_attr_u32(&e, "idx").unwrap_or(0);
                        color_target = ColorTarget::StyleLineRef;
                        cur_color = None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "fontRef" if in_style => {
                        color_target = ColorTarget::StyleFontRef;
                        cur_color = None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "bodyPr" if in_tx_body => {
                        if let Some(anchor) = get_attr(&e, "anchor") {
                            obj.style.v_align = ShapeTextAnchor::from_ooxml(&anchor);
                        }
                    }
                    "p" if in_tx_body => {
                        if obj.para_count > 0 {
                            obj.text.push('\n');
                        }
                        obj.para_count += 1;
                    }
                    "pPr" if in_tx_body => {
                        if !obj.algn_set {
                            if let Some(algn) = get_attr(&e, "algn") {
                                obj.style.h_align = parse_dml_algn(&algn);
                                obj.algn_set = true;
                            }
                        }
                    }
                    "rPr" | "endParaRPr" if in_tx_body => {
                        in_rpr = true;
                        if !obj.rpr_set {
                            if let Some(sz) = get_attr_u32(&e, "sz") {
                                if sz > 0 {
                                    obj.style.font_size_pt = (sz as f64) / 100.0;
                                }
                            }
                            if let Some(b) = get_attr_bool(&e, "b") {
                                obj.style.bold = b;
                            }
                            obj.rpr_set = true;
                        }
                    }
                    "t" if in_tx_body => {
                        in_t = true;
                        t_buf.clear();
                    }
                    "solidFill" => {
                        in_solid_fill = true;
                        cur_color = None;
                        lum_mod = None;
                        lum_off = None;
                        color_target = if in_ln {
                            ColorTarget::LineStroke
                        } else if in_rpr {
                            ColorTarget::TextFont
                        } else if in_sp_pr && !in_tx_body {
                            ColorTarget::ShapeFill
                        } else {
                            ColorTarget::None
                        };
                    }
                    "srgbClr" if in_solid_fill || color_target != ColorTarget::None => {
                        if let Some(rgb) = get_attr(&e, "val").and_then(|v| parse_argb_hex(&v)) {
                            cur_color = Some(PendingColor { rgb, alpha: 1.0 });
                        }
                    }
                    "schemeClr" if in_solid_fill || color_target != ColorTarget::None => {
                        if let Some(rgb) =
                            get_attr(&e, "val").and_then(|v| theme.resolve_drawingml_scheme(&v))
                        {
                            cur_color = Some(PendingColor { rgb, alpha: 1.0 });
                        }
                    }
                    "alpha" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.alpha = ((val as f64) / 100_000.0).clamp(0.0, 1.0);
                            }
                        }
                    }
                    "shade" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.rgb = scale_rgb_shade(c.rgb, (val as f64) / 100_000.0);
                            }
                        }
                    }
                    "tint" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.rgb = scale_rgb_tint(c.rgb, (val as f64) / 100_000.0);
                            }
                        }
                    }
                    "lumMod" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            lum_mod = Some((val as f64) / 100_000.0);
                        }
                    }
                    "lumOff" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            lum_off = Some((val as f64) / 100_000.0);
                        }
                    }
                    "blip" if obj.flavor == ObjectFlavor::Picture => {
                        if let Some(rid) = get_attr(&e, "embed") {
                            obj.embed_rid = Some(rid);
                        }
                    }
                    "chart" if obj.flavor == ObjectFlavor::GraphicFrame => {
                        if let Some(rid) = get_attr(&e, "id") {
                            obj.chart_rid = Some(rid);
                        }
                    }
                    _ => {}
                }
            }
            Event::Empty(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();
                if group_depth > 0 || mc_fallback_depth > 0 {
                    return Ok(());
                }
                let Some(anchor) = cur_anchor.as_mut() else {
                    return Ok(());
                };
                if tag == "clientData" {
                    apply_client_data(anchor, &e);
                    return Ok(());
                }
                if anchor.obj.is_none() {
                    match tag {
                        "pos" => {
                            let x = get_attr_i64(&e, "x").unwrap_or(0);
                            let y = get_attr_i64(&e, "y").unwrap_or(0);
                            anchor.pos = Some((x, y));
                        }
                        "ext" => {
                            let cx = get_attr_i64(&e, "cx").unwrap_or(0);
                            let cy = get_attr_i64(&e, "cy").unwrap_or(0);
                            anchor.ext = Some((cx, cy));
                        }
                        _ => {}
                    }
                    return Ok(());
                }

                if (tag == "slicer" || tag == "timeslicer")
                    && anchor
                        .obj
                        .as_ref()
                        .is_some_and(|o| o.flavor == ObjectFlavor::GraphicFrame)
                {
                    if let Some(sname) = get_attr(&e, "name") {
                        let dec = unescape_ooxml_text(&sname);
                        if tag == "timeslicer" {
                            anchor.timeline_name = Some(dec);
                        } else {
                            anchor.slicer_name = Some(dec);
                        }
                    }
                    return Ok(());
                }

                let obj = anchor.obj.as_mut().expect("checked");
                match tag {
                    "cNvPr" => apply_cnv_pr(obj, &e),
                    "cNvSpPr" => {
                        if get_attr_bool(&e, "txBox") == Some(true) {
                            obj.is_txbox = true;
                        }
                    }
                    "cameraTool" => {
                        if let Some(cr) = get_attr(&e, "cellRange") {
                            let cleaned = unescape_ooxml_text(cr.trim());
                            if !cleaned.is_empty() {
                                obj.camera_range = Some(cleaned);
                            }
                        }
                    }
                    "spLocks" | "picLocks" => {
                        if get_attr_bool(&e, "noMove") == Some(true)
                            || get_attr_bool(&e, "noResize") == Some(true)
                        {
                            obj.locks_attr = true;
                        }
                    }
                    "xfrm" if in_sp_pr || obj.flavor == ObjectFlavor::GraphicFrame => {
                        if let Some(rot) = get_attr_i64(&e, "rot") {
                            obj.rotation_deg = (rot as f64) / EMU_ROT_PER_DEG;
                        }
                    }
                    "prstGeom" if in_sp_pr => {
                        if let Some(prst) = get_attr(&e, "prst") {
                            obj.prst_raw = prst;
                        }
                    }
                    "noFill" => {
                        if in_ln {
                            obj.explicit_no_stroke = true;
                            obj.style.stroke_rgb = None;
                        } else if in_sp_pr && !in_tx_body {
                            obj.explicit_no_fill = true;
                            obj.style.fill_rgb = None;
                        }
                    }
                    "bodyPr" if in_tx_body => {
                        if let Some(anchor) = get_attr(&e, "anchor") {
                            obj.style.v_align = ShapeTextAnchor::from_ooxml(&anchor);
                        }
                    }
                    "pPr" if in_tx_body => {
                        if !obj.algn_set {
                            if let Some(algn) = get_attr(&e, "algn") {
                                obj.style.h_align = parse_dml_algn(&algn);
                                obj.algn_set = true;
                            }
                        }
                    }
                    "rPr" | "endParaRPr" if in_tx_body => {
                        if !obj.rpr_set {
                            if let Some(sz) = get_attr_u32(&e, "sz") {
                                if sz > 0 {
                                    obj.style.font_size_pt = (sz as f64) / 100.0;
                                }
                            }
                            if let Some(b) = get_attr_bool(&e, "b") {
                                obj.style.bold = b;
                            }
                            obj.rpr_set = true;
                        }
                    }
                    "br" if in_tx_body => {
                        obj.text.push('\n');
                    }
                    "srgbClr" if in_solid_fill || color_target != ColorTarget::None => {
                        if let Some(rgb) = get_attr(&e, "val").and_then(|v| parse_argb_hex(&v)) {
                            cur_color = Some(PendingColor { rgb, alpha: 1.0 });
                        }
                    }
                    "schemeClr" if in_solid_fill || color_target != ColorTarget::None => {
                        if let Some(rgb) =
                            get_attr(&e, "val").and_then(|v| theme.resolve_drawingml_scheme(&v))
                        {
                            cur_color = Some(PendingColor { rgb, alpha: 1.0 });
                        }
                    }
                    "alpha" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.alpha = ((val as f64) / 100_000.0).clamp(0.0, 1.0);
                            }
                        }
                    }
                    "shade" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.rgb = scale_rgb_shade(c.rgb, (val as f64) / 100_000.0);
                            }
                        }
                    }
                    "tint" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            if let Some(ref mut c) = cur_color {
                                c.rgb = scale_rgb_tint(c.rgb, (val as f64) / 100_000.0);
                            }
                        }
                    }
                    "lumMod" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            lum_mod = Some((val as f64) / 100_000.0);
                        }
                    }
                    "lumOff" if cur_color.is_some() => {
                        if let Some(val) = get_attr_i64(&e, "val") {
                            lum_off = Some((val as f64) / 100_000.0);
                        }
                    }
                    "blip" if obj.flavor == ObjectFlavor::Picture => {
                        if let Some(rid) = get_attr(&e, "embed") {
                            obj.embed_rid = Some(rid);
                        }
                    }
                    "chart" if obj.flavor == ObjectFlavor::GraphicFrame => {
                        if let Some(rid) = get_attr(&e, "id") {
                            obj.chart_rid = Some(rid);
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let local = e.name().local_name();
                let tag = local.as_ref();

                if tag == "grpSp" && group_depth > 0 {
                    group_depth -= 1;
                    return Ok(());
                }
                if group_depth > 0 {
                    return Ok(());
                }
                if tag == "Fallback" && mc_fallback_depth > 0 {
                    mc_fallback_depth -= 1;
                    return Ok(());
                }
                if mc_fallback_depth > 0 {
                    return Ok(());
                }
                if hidden_depth > 0 {
                    hidden_depth -= 1;
                    return Ok(());
                }
                let Some(anchor) = cur_anchor.as_mut() else {
                    return Ok(());
                };

                if anchor.obj.is_none() {
                    match tag {
                        "col" | "colOff" | "row" | "rowOff" => {
                            if let Some(field) = point_field.take() {
                                let trimmed = point_buf.trim();
                                match field {
                                    PointField::Col => {
                                        let v = trimmed.parse::<u32>().unwrap_or(0);
                                        cur_point.col = v.min((MAX_COLS - 1) as u32) as u16;
                                    }
                                    PointField::ColOff => {
                                        cur_point.col_off_emu = trimmed.parse::<i64>().unwrap_or(0);
                                    }
                                    PointField::Row => {
                                        let v = trimmed.parse::<u32>().unwrap_or(0);
                                        cur_point.row = v.min(MAX_ROWS - 1);
                                    }
                                    PointField::RowOff => {
                                        cur_point.row_off_emu = trimmed.parse::<i64>().unwrap_or(0);
                                    }
                                }
                                point_buf.clear();
                            }
                        }
                        "from" => {
                            if point_slot == Some(PointSlot::From) {
                                anchor.from = Some(cur_point);
                                point_slot = None;
                            }
                        }
                        "to" => {
                            if point_slot == Some(PointSlot::To) {
                                anchor.to = Some(cur_point);
                                point_slot = None;
                            }
                        }
                        "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" => {
                            cur_anchor = None;
                        }
                        _ => {}
                    }
                    return Ok(());
                }

                let obj = anchor.obj.as_mut().expect("checked");
                match tag {
                    "t" if in_t => {
                        in_t = false;
                        obj.text.push_str(&t_buf);
                        t_buf.clear();
                    }
                    "solidFill" if in_solid_fill => {
                        in_solid_fill = false;
                        commit_color(color_target, cur_color.take(), lum_mod, lum_off, obj);
                        color_target = ColorTarget::None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "fillRef" if color_target == ColorTarget::StyleFillRef => {
                        commit_color(
                            ColorTarget::StyleFillRef,
                            cur_color.take(),
                            lum_mod,
                            lum_off,
                            obj,
                        );
                        color_target = ColorTarget::None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "lnRef" if color_target == ColorTarget::StyleLineRef => {
                        commit_color(
                            ColorTarget::StyleLineRef,
                            cur_color.take(),
                            lum_mod,
                            lum_off,
                            obj,
                        );
                        color_target = ColorTarget::None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "fontRef" if color_target == ColorTarget::StyleFontRef => {
                        commit_color(
                            ColorTarget::StyleFontRef,
                            cur_color.take(),
                            lum_mod,
                            lum_off,
                            obj,
                        );
                        color_target = ColorTarget::None;
                        lum_mod = None;
                        lum_off = None;
                    }
                    "rPr" | "endParaRPr" => in_rpr = false,
                    "ln" => in_ln = false,
                    "spPr" => in_sp_pr = false,
                    "txBody" => in_tx_body = false,
                    "style" => in_style = false,
                    "twoCellAnchor" | "oneCellAnchor" | "absoluteAnchor" => {
                        let finished = cur_anchor.take().expect("checked");
                        mc_fallback_depth = 0;
                        in_sp_pr = false;
                        in_ln = false;
                        in_tx_body = false;
                        in_style = false;
                        in_rpr = false;
                        in_t = false;
                        in_solid_fill = false;
                        color_target = ColorTarget::None;
                        cur_color = None;
                        lum_mod = None;
                        lum_off = None;

                        if let Some(mut pobj) = finished.obj {
                            if !pobj.explicit_no_fill
                                && pobj.style.fill_rgb.is_none()
                                && pobj.style_fill_idx > 0
                            {
                                pobj.style.fill_rgb = pobj.style_fill_rgb;
                            }
                            if !pobj.explicit_no_stroke
                                && pobj.style.stroke_rgb.is_none()
                                && pobj.style_ln_idx > 0
                            {
                                pobj.style.stroke_rgb = pobj.style_ln_rgb;
                            }

                            let anchor_kind = match finished.kind {
                                AnchorFrameKind::TwoCell => AnchorKind::TwoCell {
                                    from: finished.from.unwrap_or_default(),
                                    to: finished.to.unwrap_or_default(),
                                    edit_as: finished.edit_as,
                                },
                                AnchorFrameKind::OneCell => {
                                    let (w, h) = finished.ext.unwrap_or((0, 0));
                                    AnchorKind::OneCell {
                                        from: finished.from.unwrap_or_default(),
                                        width_emu: w.max(0),
                                        height_emu: h.max(0),
                                    }
                                }
                                AnchorFrameKind::Absolute => {
                                    let (x, y) = finished.pos.unwrap_or((0, 0));
                                    let (w, h) = finished.ext.unwrap_or((0, 0));
                                    AnchorKind::Absolute {
                                        x_emu: x,
                                        y_emu: y,
                                        width_emu: w.max(0),
                                        height_emu: h.max(0),
                                    }
                                }
                            };

                            if let Some(sname) = finished.slicer_name {
                                out_slicer_anchors.insert(sname.to_ascii_lowercase(), anchor_kind);
                                return Ok(());
                            }
                            if let Some(tname) = finished.timeline_name {
                                out_timeline_anchors
                                    .insert(tname.to_ascii_lowercase(), anchor_kind);
                                return Ok(());
                            }

                            let drawing_kind = match pobj.flavor {
                                ObjectFlavor::Shape { .. } => Some(DrawingKind::Shape {
                                    preset: ShapePreset::from_ooxml(&pobj.prst_raw, pobj.is_txbox),
                                    text: pobj.text,
                                    style: pobj.style,
                                }),
                                ObjectFlavor::Whole => None,
                                ObjectFlavor::Picture => {
                                    pobj.embed_rid.as_deref().and_then(|rid| {
                                        let rel = rel_map.get(rid)?;
                                        if rel.is_external {
                                            return None;
                                        }
                                        let media_path = normalize_zip_path(&rel.target);
                                        let bytes = cache.get_part(&media_path)?;
                                        let ext_hint = media_path
                                            .rsplit('.')
                                            .next()
                                            .filter(|s| *s != media_path);
                                        let ct_hint = ext_hint.and_then(content_type_for_extension);
                                        let media_id = wb
                                            .intern_media(bytes.to_vec(), ct_hint, ext_hint)
                                            .ok()?;
                                        managed_media_lower.insert(media_path.to_ascii_lowercase());
                                        if let Some(formula) = pobj.camera_range {
                                            Some(DrawingKind::CameraPicture {
                                                media_id,
                                                description: pobj.descr,
                                                formula,
                                            })
                                        } else {
                                            Some(DrawingKind::Picture {
                                                media_id,
                                                description: pobj.descr,
                                            })
                                        }
                                    })
                                }
                                ObjectFlavor::GraphicFrame => {
                                    pobj.chart_rid.as_deref().and_then(|rid| {
                                        let rel = rel_map.get(rid)?;
                                        if rel.is_external {
                                            return None;
                                        }
                                        let chart_path = normalize_zip_path(&rel.target);
                                        let cid = *next_chart_id;
                                        *next_chart_id += 1;
                                        let parsed =
                                            cache.get_part(&chart_path).and_then(|c_bytes| {
                                                parse_chart_xml(
                                                    c_bytes,
                                                    &chart_path,
                                                    theme,
                                                    sheet_name,
                                                    cid,
                                                )
                                                .ok()
                                                .flatten()
                                            });
                                        if let Some(mut chart_spec) = parsed {
                                            keep_chart_source(
                                                cache,
                                                &chart_path,
                                                &mut chart_spec,
                                                managed_chart_lower,
                                            );
                                            managed_chart_lower
                                                .insert(chart_path.to_ascii_lowercase());
                                            let c_rels = rels_path_for_part(&chart_path);
                                            managed_chart_lower.insert(c_rels.to_ascii_lowercase());
                                            out_charts.push(chart_spec);
                                        } else {
                                            unmanaged_chart_targets.insert(cid, chart_path);
                                        }
                                        Some(DrawingKind::ChartRef { chart_id: cid })
                                    })
                                }
                            };

                            let raw = raw_objects
                                .get_mut(anchors_seen.wrapping_sub(1))
                                .and_then(Option::take);
                            let locked = pobj.locks_attr || finished.client_locks.unwrap_or(false);
                            // An object without fields of its own is known by its XML alone.
                            let known = drawing_kind.is_some();
                            let source = raw
                                .filter(|_| {
                                    !matches!(
                                        drawing_kind,
                                        Some(
                                            DrawingKind::ChartRef { .. }
                                                | DrawingKind::CameraPicture { .. }
                                        )
                                    )
                                })
                                .and_then(|raw| {
                                    if !known {
                                        pobj.id = raw.id;
                                        pobj.name = raw.name.clone();
                                        pobj.hidden = raw.hidden;
                                        pobj.rotation_deg = raw.rotation_deg;
                                    }
                                    source_of(
                                        raw,
                                        &rel_map,
                                        cache,
                                        wb,
                                        managed_media_lower,
                                        &anchor_kind,
                                        pobj.rotation_deg,
                                        locked,
                                    )
                                })
                                .map(std::sync::Arc::new);
                            let drawing_kind = drawing_kind.or_else(|| {
                                source.as_ref().map(|_| DrawingKind::Shape {
                                    preset: ShapePreset::Rect,
                                    text: String::new(),
                                    style: ShapeStyle {
                                        fill_rgb: None,
                                        stroke_rgb: None,
                                        ..Default::default()
                                    },
                                })
                            });

                            if let Some(kind) = drawing_kind {
                                let id = if pobj.id == 0 || !used_ids.insert(pobj.id) {
                                    while !used_ids.insert(next_fallback_id) {
                                        next_fallback_id += 1;
                                    }
                                    let chosen = next_fallback_id;
                                    next_fallback_id += 1;
                                    chosen
                                } else {
                                    pobj.id
                                };
                                out_drawings.push(DrawingObject {
                                    source,
                                    id,
                                    name: pobj.name,
                                    anchor: anchor_kind,
                                    z_order: out_drawings.len() as u32,
                                    rotation_deg: pobj.rotation_deg,
                                    hidden: pobj.hidden,
                                    locked,
                                    kind,
                                });
                            }
                        }
                    }
                    _ => {}
                }
            }
            ref other => {
                if group_depth > 0 || mc_fallback_depth > 0 {
                    return Ok(());
                }
                if point_field.is_some() {
                    push_xml_text_or_ref(&mut point_buf, other)?;
                } else if in_t {
                    push_xml_text_or_ref(&mut t_buf, other)?;
                }
            }
        }
        Ok(())
    })?;

    normalize_drawing_z_orders(out_drawings);
    Ok(())
}

/// Keeps the XML of a chart of Excel 2016, so that saving gives back the same chart.
fn keep_chart_source(
    cache: &OoxmlArchiveCache,
    chart_path: &str,
    chart: &mut ChartSpec,
    managed_chart_lower: &mut HashSet<String>,
) {
    let part = |path: &str| {
        let bytes = cache.get_part(path)?;
        decode_xml_to_utf8(bytes)
    };
    let Some(xml) = part(chart_path) else {
        return;
    };
    let is_new = xml.contains(NS_CX);
    // Pictures and outside data hang on links that are not kept: such a chart is written anew.
    if is_new && (xml.contains("r:embed=") || xml.contains("r:id=")) {
        return;
    }
    let (mut style, mut colors) = (None, None);
    let rels_path = rels_path_for_part(chart_path);
    if let Some(bytes) = cache.get_part(&rels_path) {
        for rel in parse_relationships(chart_path, bytes).unwrap_or_default() {
            let slot = match rel.rel_type.as_str() {
                REL_CHART_STYLE => &mut style,
                REL_CHART_COLORS => &mut colors,
                _ => continue,
            };
            let path = normalize_zip_path(&rel.target);
            *slot = part(&path);
            managed_chart_lower.insert(path.to_ascii_lowercase());
        }
    }
    if is_new {
        chart.chartex = Some(ChartExSource { xml, style, colors });
    } else {
        chart.source = super::chart_look::source_of(&xml, chart, style, colors).map(Arc::new);
    }
}

/// Writes `xl/drawings/drawing{n}.xml` and returns the `.rels` entries needed for embedded media/charts.
#[allow(clippy::too_many_arguments)]
pub(crate) fn write_drawing_xml<W: Write>(
    dest: &mut W,
    ws: &Worksheet,
    drawing_path: &str,
    media_paths_by_id: &HashMap<u32, (&MediaAsset, String)>,
    chart_paths_by_id: &HashMap<u32, String>,
    chartex_by_id: &HashMap<u32, (&'static str, &'static str)>,
    unmanaged_chart_targets: Option<&HashMap<u32, String>>,
    slicers: &[&PivotSlicer],
    timelines: &[&PivotTimeline],
    kept_parts_lower: &HashSet<String>,
) -> Result<Vec<DrawingOutRel>, GridError> {
    let mut sorted: Vec<&DrawingObject> = ws.drawings().iter().collect();
    sorted.sort_by_key(|d| (d.z_order, d.id));

    let mut rels: Vec<DrawingOutRel> = Vec::new();
    let mut media_rids: HashMap<u32, String> = HashMap::new();
    let mut chart_rids: HashMap<u32, String> = HashMap::new();
    let mut next_rid = 1u32;

    // Objects kept as XML come first: a SmartArt names one of its links in another part.
    let mut used_rids: HashSet<String> = HashSet::new();
    let mut kept_rids: HashMap<u32, HashMap<String, String>> = HashMap::new();
    for d in &sorted {
        let Some(source) = d.source.as_deref() else {
            continue;
        };
        let targets: Option<Vec<String>> = source
            .rels
            .iter()
            .map(|rel| match rel.media_id {
                Some(id) => media_paths_by_id
                    .get(&id)
                    .map(|(_, path)| relative_rel_target(drawing_path, path)),
                None if rel.external => Some(rel.target.clone()),
                None => kept_parts_lower
                    .contains(&rel.target.to_ascii_lowercase())
                    .then(|| relative_rel_target(drawing_path, &rel.target)),
            })
            .collect();
        let Some(targets) = targets else {
            continue;
        };
        let ids = kept_rids.entry(d.id).or_default();
        for (rel, target) in source.rels.iter().zip(targets) {
            let same = rels
                .iter()
                .find(|r| r.rel_type == rel.rel_type && r.target == target);
            let id = match same {
                Some(r) => r.id.clone(),
                None => {
                    let mut id = rel.id.clone();
                    let mut n = 1000u32;
                    while !used_rids.insert(id.clone()) {
                        id = format!("rId{n}");
                        n += 1;
                    }
                    if let (Some(media), true) = (rel.media_id, rel.rel_type == REL_IMAGE) {
                        media_rids.insert(media, id.clone());
                    }
                    rels.push(DrawingOutRel {
                        id: id.clone(),
                        rel_type: rel.rel_type.clone(),
                        target,
                        external: rel.external,
                    });
                    id
                }
            };
            ids.insert(rel.id.clone(), id);
        }
    }

    let mut alloc_rid = || -> String {
        loop {
            let r = format!("rId{next_rid}");
            next_rid += 1;
            if !used_rids.contains(&r) {
                return r;
            }
        }
    };

    // Pre-allocate deterministic rIds so relationships match references
    let mut resolved_items: Vec<(&DrawingObject, Option<String>, Option<String>)> =
        Vec::with_capacity(sorted.len());
    for d in sorted {
        if kept_rids.contains_key(&d.id) {
            resolved_items.push((d, None, None));
            continue;
        }
        if d.source.as_ref().is_some_and(|s| s.stands_alone()) {
            // A part it hangs on is gone.
            continue;
        }
        match &d.kind {
            DrawingKind::Picture { media_id, .. } | DrawingKind::CameraPicture { media_id, .. } => {
                let rid = if let Some(existing) = media_rids.get(media_id) {
                    Some(existing.clone())
                } else if let Some((_, media_path)) = media_paths_by_id.get(media_id) {
                    let r = alloc_rid();
                    media_rids.insert(*media_id, r.clone());
                    rels.push(DrawingOutRel {
                        id: r.clone(),
                        rel_type: REL_IMAGE.to_string(),
                        target: relative_rel_target(drawing_path, media_path),
                        external: false,
                    });
                    Some(r)
                } else {
                    None
                };
                if rid.is_some() {
                    resolved_items.push((d, rid, None));
                }
            }
            DrawingKind::Shape { .. } => {
                resolved_items.push((d, None, None));
            }
            DrawingKind::FormControl { .. } => {
                // Sheet Form Controls serialize in VML (`<legacyDrawing>`), not `xdr:wsDr`.
            }
            DrawingKind::ChartRef { chart_id } => {
                let rid = if let Some(existing) = chart_rids.get(chart_id) {
                    Some(existing.clone())
                } else if let Some(chart_path) = chart_paths_by_id
                    .get(chart_id)
                    .map(String::as_str)
                    .or_else(|| {
                        unmanaged_chart_targets
                            .and_then(|m| m.get(chart_id))
                            .map(String::as_str)
                    })
                {
                    let r = alloc_rid();
                    chart_rids.insert(*chart_id, r.clone());
                    rels.push(DrawingOutRel {
                        id: r.clone(),
                        rel_type: if chartex_by_id.contains_key(chart_id) {
                            REL_CHARTEX
                        } else {
                            REL_CHART
                        }
                        .to_string(),
                        target: relative_rel_target(drawing_path, chart_path),
                        external: false,
                    });
                    Some(r)
                } else {
                    None
                };
                if rid.is_some() {
                    resolved_items.push((d, None, rid));
                }
            }
        }
    }

    let mut w = Writer::new(dest);
    w.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))
    .map_err(xml_err)?;

    w.create_element("xdr:wsDr")
        .with_attribute(("xmlns:xdr", NS_XDR))
        .with_attribute(("xmlns:a", NS_A))
        .write_inner_content(|w| {
            for (d, pic_rid, chart_rid) in &resolved_items {
                let (x_px, y_px, w_px, h_px) =
                    resolve_drawing_rect(ws, d, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
                let off_x = (x_px * EMU_PER_PX).round() as i64;
                let off_y = (y_px * EMU_PER_PX).round() as i64;
                let ext_cx = (w_px * EMU_PER_PX).round().max(0.0) as i64;
                let ext_cy = (h_px * EMU_PER_PX).round().max(0.0) as i64;
                let kept = kept_rids.get(&d.id).zip(d.source.as_deref());
                let kept = kept.map(|(ids, source)| {
                    let frame = (off_x, off_y, ext_cx, ext_cy);
                    (source, source_for_file(d, source, ids, frame))
                });
                // The anchor holds the box as it lies, the frame the box before its turn.
                let (off_x, off_y, ext_cx, ext_cy) = if lies_on_side(d.rotation_deg) {
                    let by = (ext_cx - ext_cy) / 2;
                    (off_x + by, off_y - by, ext_cy, ext_cx)
                } else {
                    (off_x, off_y, ext_cx, ext_cy)
                };

                let write_body = |w: &mut Writer<&mut W>| -> std::io::Result<()> {
                    if let Some((source, xml)) = &kept {
                        let xml = xml
                            .replacen(&format!(" xmlns:xdr=\"{NS_XDR}\""), "", 1)
                            .replacen(&format!(" xmlns:a=\"{NS_A}\""), "", 1);
                        w.get_mut().write_all(xml.as_bytes())?;
                        if d.locked == source.locked && source.client_data.starts_with("<xdr:") {
                            w.get_mut().write_all(source.client_data.as_bytes())?;
                            return Ok(());
                        }
                    }
                    match &d.kind {
                        _ if kept.is_some() => {}
                        DrawingKind::Picture { description, .. } => {
                            let rid = pic_rid.as_deref().unwrap_or("rId1");
                            write_pic_elem(
                                w,
                                d,
                                description,
                                None,
                                rid,
                                off_x,
                                off_y,
                                ext_cx,
                                ext_cy,
                            )?;
                        }
                        DrawingKind::CameraPicture {
                            description,
                            formula,
                            ..
                        } => {
                            let rid = pic_rid.as_deref().unwrap_or("rId1");
                            write_pic_elem(
                                w,
                                d,
                                description,
                                Some(formula.as_str()),
                                rid,
                                off_x,
                                off_y,
                                ext_cx,
                                ext_cy,
                            )?;
                        }
                        DrawingKind::Shape {
                            preset,
                            text,
                            style,
                        } => {
                            write_shape_elem(
                                w, d, *preset, text, style, off_x, off_y, ext_cx, ext_cy,
                            )?;
                        }
                        DrawingKind::ChartRef { chart_id } => {
                            let rid = chart_rid.as_deref().unwrap_or("rId1");
                            if let Some(&needs) = chartex_by_id.get(chart_id) {
                                write_chartex_frame(
                                    w, d, rid, needs, off_x, off_y, ext_cx, ext_cy,
                                )?;
                            } else {
                                write_graphic_frame_elem(
                                    w, d, rid, NS_C, "c:chart", off_x, off_y, ext_cx, ext_cy,
                                )?;
                            }
                        }
                        DrawingKind::FormControl { .. } => {}
                    }
                    let mut cd = w.create_element("xdr:clientData");
                    cd = cd.with_attribute(("fLocksWithSheet", if d.locked { "1" } else { "0" }));
                    cd.write_empty()?;
                    Ok(())
                };

                let write_anchor_elem = |w: &mut Writer<&mut W>| -> std::io::Result<()> {
                    match &d.anchor {
                        AnchorKind::TwoCell { from, to, edit_as } => {
                            let mut el = w.create_element("xdr:twoCellAnchor");
                            if *edit_as != AnchorPlacement::MoveAndSize {
                                el = el.with_attribute(("editAs", edit_as.as_edit_as()));
                            }
                            el.write_inner_content(|w| {
                                write_anchor_point(w, "xdr:from", from)?;
                                write_anchor_point(w, "xdr:to", to)?;
                                write_body(w)
                            })?;
                            Ok(())
                        }
                        AnchorKind::OneCell {
                            from,
                            width_emu,
                            height_emu,
                        } => {
                            let cx_s = (*width_emu).max(0).to_string();
                            let cy_s = (*height_emu).max(0).to_string();
                            w.create_element("xdr:oneCellAnchor")
                                .write_inner_content(|w| {
                                    write_anchor_point(w, "xdr:from", from)?;
                                    w.create_element("xdr:ext")
                                        .with_attribute(("cx", cx_s.as_str()))
                                        .with_attribute(("cy", cy_s.as_str()))
                                        .write_empty()?;
                                    write_body(w)
                                })?;
                            Ok(())
                        }
                        AnchorKind::Absolute {
                            x_emu,
                            y_emu,
                            width_emu,
                            height_emu,
                        } => {
                            let x_s = x_emu.to_string();
                            let y_s = y_emu.to_string();
                            let cx_s = (*width_emu).max(0).to_string();
                            let cy_s = (*height_emu).max(0).to_string();
                            w.create_element("xdr:absoluteAnchor")
                                .write_inner_content(|w| {
                                    w.create_element("xdr:pos")
                                        .with_attribute(("x", x_s.as_str()))
                                        .with_attribute(("y", y_s.as_str()))
                                        .write_empty()?;
                                    w.create_element("xdr:ext")
                                        .with_attribute(("cx", cx_s.as_str()))
                                        .with_attribute(("cy", cy_s.as_str()))
                                        .write_empty()?;
                                    write_body(w)
                                })?;
                            Ok(())
                        }
                    }
                };

                if matches!(d.kind, DrawingKind::CameraPicture { .. }) {
                    w.create_element("mc:AlternateContent")
                        .with_attribute(("xmlns:mc", NS_MC))
                        .write_inner_content(|w| {
                            w.create_element("mc:Choice")
                                .with_attribute(("xmlns:a14", NS_A14))
                                .with_attribute(("Requires", "a14"))
                                .write_inner_content(write_anchor_elem)?;
                            w.create_element("mc:Fallback").write_empty()?;
                            Ok(())
                        })?;
                } else {
                    write_anchor_elem(w)?;
                }
            }
            let mut next_slicer_cnv_id = ws
                .drawings()
                .iter()
                .map(|d| d.id)
                .max()
                .unwrap_or(1)
                .saturating_add(1);
            for sl in slicers {
                write_slicer_drawing_anchor(w, ws, sl, next_slicer_cnv_id)?;
                next_slicer_cnv_id = next_slicer_cnv_id.saturating_add(1);
            }
            for tl in timelines {
                write_timeline_drawing_anchor(w, ws, tl, next_slicer_cnv_id)?;
                next_slicer_cnv_id = next_slicer_cnv_id.saturating_add(1);
            }
            Ok(())
        })
        .map_err(xml_err)?;

    Ok(rels)
}

fn write_slicer_drawing_anchor<W: Write>(
    w: &mut Writer<W>,
    ws: &Worksheet,
    sl: &PivotSlicer,
    cnv_id: u32,
) -> std::io::Result<()> {
    let (from, to, edit_as, off_x, off_y, ext_cx, ext_cy) = match &sl.anchor {
        AnchorKind::TwoCell { from, to, edit_as } => {
            let (x1, y1) = anchor_point_to_px(ws, from, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let (x2, y2) = anchor_point_to_px(ws, to, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            (
                *from,
                *to,
                *edit_as,
                (x1 * EMU_PER_PX).round() as i64,
                (y1 * EMU_PER_PX).round() as i64,
                ((x2 - x1).max(0.0) * EMU_PER_PX).round() as i64,
                ((y2 - y1).max(0.0) * EMU_PER_PX).round() as i64,
            )
        }
        AnchorKind::OneCell {
            from,
            width_emu,
            height_emu,
        } => {
            let (x1, y1) = anchor_point_to_px(ws, from, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let w_px = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h_px = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            let to = px_to_anchor_point(
                ws,
                x1 + w_px,
                y1 + h_px,
                DEFAULT_COL_WIDTH,
                DEFAULT_ROW_HEIGHT,
            );
            (
                *from,
                to,
                AnchorPlacement::Move,
                (x1 * EMU_PER_PX).round() as i64,
                (y1 * EMU_PER_PX).round() as i64,
                (*width_emu).max(0),
                (*height_emu).max(0),
            )
        }
        AnchorKind::Absolute {
            x_emu,
            y_emu,
            width_emu,
            height_emu,
        } => {
            let x_px = ((*x_emu as f64) / EMU_PER_PX).max(0.0);
            let y_px = ((*y_emu as f64) / EMU_PER_PX).max(0.0);
            let w_px = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h_px = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            let from = px_to_anchor_point(ws, x_px, y_px, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let to = px_to_anchor_point(
                ws,
                x_px + w_px,
                y_px + h_px,
                DEFAULT_COL_WIDTH,
                DEFAULT_ROW_HEIGHT,
            );
            (
                from,
                to,
                AnchorPlacement::FreeFloating,
                (*x_emu).max(0),
                (*y_emu).max(0),
                (*width_emu).max(0),
                (*height_emu).max(0),
            )
        }
    };

    let id_s = cnv_id.to_string();
    let esc_name = escape_ooxml_text(&sl.name);

    let mut el = w.create_element("xdr:twoCellAnchor");
    if edit_as != AnchorPlacement::MoveAndSize {
        el = el.with_attribute(("editAs", edit_as.as_edit_as()));
    }
    el.write_inner_content(|w| {
        write_anchor_point(w, "xdr:from", &from)?;
        write_anchor_point(w, "xdr:to", &to)?;
        w.create_element("mc:AlternateContent")
            .with_attribute(("xmlns:mc", NS_MC))
            .write_inner_content(|w| {
                w.create_element("mc:Choice")
                    .with_attribute(("xmlns:a14", NS_A14))
                    .with_attribute(("Requires", "a14"))
                    .write_inner_content(|w| {
                        w.create_element("xdr:graphicFrame")
                            .with_attribute(("macro", ""))
                            .write_inner_content(|w| {
                                w.create_element("xdr:nvGraphicFramePr")
                                    .write_inner_content(|w| {
                                        w.create_element("xdr:cNvPr")
                                            .with_attribute(("id", id_s.as_str()))
                                            .with_attribute(("name", esc_name.as_str()))
                                            .write_empty()?;
                                        w.create_element("xdr:cNvGraphicFramePr")
                                            .write_inner_content(|w| {
                                                w.create_element("a:graphicFrameLocks")
                                                    .with_attribute(("noGrp", "1"))
                                                    .write_empty()?;
                                                Ok(())
                                            })?;
                                        Ok(())
                                    })?;
                                write_xfrm(w, "xdr:xfrm", 0.0, off_x, off_y, ext_cx, ext_cy)?;
                                w.create_element("a:graphic").write_inner_content(|w| {
                                    w.create_element("a:graphicData")
                                        .with_attribute(("uri", NS_SLE))
                                        .write_inner_content(|w| {
                                            w.create_element("sle:slicer")
                                                .with_attribute(("xmlns:sle", NS_SLE))
                                                .with_attribute(("name", esc_name.as_str()))
                                                .write_empty()?;
                                            Ok(())
                                        })?;
                                    Ok(())
                                })?;
                                Ok(())
                            })?;
                        Ok(())
                    })?;
                w.create_element("mc:Fallback").write_inner_content(|w| {
                    write_mc_slicer_fallback_sp(
                        w,
                        off_x,
                        off_y,
                        ext_cx,
                        ext_cy,
                        "This shape represents a slicer. Slicers are supported in Excel 2010 or later.",
                    )
                })?;
                Ok(())
            })?;
        w.create_element("xdr:clientData").write_empty()?;
        Ok(())
    })?;
    Ok(())
}

fn write_mc_slicer_fallback_sp<W: Write>(
    w: &mut Writer<W>,
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
    message: &str,
) -> std::io::Result<()> {
    w.create_element("xdr:sp")
        .with_attribute(("macro", ""))
        .with_attribute(("textlink", ""))
        .write_inner_content(|w| {
            w.create_element("xdr:nvSpPr").write_inner_content(|w| {
                w.create_element("xdr:cNvPr")
                    .with_attribute(("id", "0"))
                    .with_attribute(("name", ""))
                    .write_empty()?;
                w.create_element("xdr:cNvSpPr").write_inner_content(|w| {
                    w.create_element("a:spLocks")
                        .with_attribute(("noTextEdit", "1"))
                        .write_empty()?;
                    Ok(())
                })?;
                Ok(())
            })?;
            w.create_element("xdr:spPr").write_inner_content(|w| {
                write_xfrm(w, "a:xfrm", 0.0, off_x, off_y, ext_cx, ext_cy)?;
                w.create_element("a:prstGeom")
                    .with_attribute(("prst", "rect"))
                    .write_inner_content(|w| {
                        w.create_element("a:avLst").write_empty()?;
                        Ok(())
                    })?;
                w.create_element("a:solidFill").write_inner_content(|w| {
                    w.create_element("a:prstClr")
                        .with_attribute(("val", "white"))
                        .write_empty()?;
                    Ok(())
                })?;
                w.create_element("a:ln")
                    .with_attribute(("w", "1"))
                    .write_inner_content(|w| {
                        w.create_element("a:solidFill").write_inner_content(|w| {
                            w.create_element("a:prstClr")
                                .with_attribute(("val", "green"))
                                .write_empty()?;
                            Ok(())
                        })?;
                        Ok(())
                    })?;
                Ok(())
            })?;
            w.create_element("xdr:txBody").write_inner_content(|w| {
                w.create_element("a:bodyPr")
                    .with_attribute(("vertOverflow", "clip"))
                    .with_attribute(("horzOverflow", "clip"))
                    .write_empty()?;
                w.create_element("a:lstStyle").write_empty()?;
                w.create_element("a:p").write_inner_content(|w| {
                    w.create_element("a:r").write_inner_content(|w| {
                        w.create_element("a:rPr")
                            .with_attribute(("lang", "en-US"))
                            .with_attribute(("sz", "1100"))
                            .write_empty()?;
                        w.create_element("a:t")
                            .write_text_content(BytesText::new(message))?;
                        Ok(())
                    })?;
                    Ok(())
                })?;
                Ok(())
            })?;
            Ok(())
        })?;
    Ok(())
}

fn anchor_to_two_cell_metrics(
    ws: &Worksheet,
    anchor: &AnchorKind,
) -> (
    AnchorPoint,
    AnchorPoint,
    AnchorPlacement,
    i64,
    i64,
    i64,
    i64,
) {
    match anchor {
        AnchorKind::TwoCell { from, to, edit_as } => {
            let (x1, y1) = anchor_point_to_px(ws, from, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let (x2, y2) = anchor_point_to_px(ws, to, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            (
                *from,
                *to,
                *edit_as,
                (x1 * EMU_PER_PX).round() as i64,
                (y1 * EMU_PER_PX).round() as i64,
                ((x2 - x1).max(0.0) * EMU_PER_PX).round() as i64,
                ((y2 - y1).max(0.0) * EMU_PER_PX).round() as i64,
            )
        }
        AnchorKind::OneCell {
            from,
            width_emu,
            height_emu,
        } => {
            let (x1, y1) = anchor_point_to_px(ws, from, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let w_px = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h_px = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            let to = px_to_anchor_point(
                ws,
                x1 + w_px,
                y1 + h_px,
                DEFAULT_COL_WIDTH,
                DEFAULT_ROW_HEIGHT,
            );
            (
                *from,
                to,
                AnchorPlacement::Move,
                (x1 * EMU_PER_PX).round() as i64,
                (y1 * EMU_PER_PX).round() as i64,
                (*width_emu).max(0),
                (*height_emu).max(0),
            )
        }
        AnchorKind::Absolute {
            x_emu,
            y_emu,
            width_emu,
            height_emu,
        } => {
            let x1 = (*x_emu as f64) / EMU_PER_PX;
            let y1 = (*y_emu as f64) / EMU_PER_PX;
            let w_px = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h_px = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            let from = px_to_anchor_point(ws, x1, y1, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT);
            let to = px_to_anchor_point(
                ws,
                x1 + w_px,
                y1 + h_px,
                DEFAULT_COL_WIDTH,
                DEFAULT_ROW_HEIGHT,
            );
            (
                from,
                to,
                AnchorPlacement::FreeFloating,
                *x_emu,
                *y_emu,
                (*width_emu).max(0),
                (*height_emu).max(0),
            )
        }
    }
}

fn write_timeline_drawing_anchor<W: Write>(
    w: &mut Writer<W>,
    ws: &Worksheet,
    tl: &PivotTimeline,
    cnv_id: u32,
) -> std::io::Result<()> {
    let (from, to, edit_as, off_x, off_y, ext_cx, ext_cy) =
        anchor_to_two_cell_metrics(ws, &tl.anchor);
    let mut el = w.create_element("xdr:twoCellAnchor");
    if edit_as != AnchorPlacement::MoveAndSize {
        el = el.with_attribute(("editAs", edit_as.as_edit_as()));
    }
    el.write_inner_content(|w| {
        write_anchor_point(w, "xdr:from", &from)?;
        write_anchor_point(w, "xdr:to", &to)?;
        w.create_element("mc:AlternateContent")
            .with_attribute(("xmlns:mc", NS_MC))
            .write_inner_content(|w| {
                w.create_element("mc:Choice")
                    .with_attribute(("xmlns:tsle", NS_TSLE))
                    .with_attribute(("Requires", "tsle"))
                    .write_inner_content(|w| {
                        let id_s = cnv_id.to_string();
                        let name_esc = escape_ooxml_text(&tl.name);
                        w.create_element("xdr:graphicFrame")
                            .with_attribute(("macro", ""))
                            .write_inner_content(|w| {
                                w.create_element("xdr:nvGraphicFramePr").write_inner_content(
                                    |w| {
                                        w.create_element("xdr:cNvPr")
                                            .with_attribute(("id", id_s.as_str()))
                                            .with_attribute(("name", name_esc.as_str()))
                                            .write_empty()?;
                                        w.create_element("xdr:cNvGraphicFramePr")
                                            .write_empty()?;
                                        Ok(())
                                    },
                                )?;
                                write_xfrm(w, "xdr:xfrm", 0.0, 0, 0, 0, 0)?;
                                w.create_element("a:graphic").write_inner_content(|w| {
                                    w.create_element("a:graphicData")
                                        .with_attribute(("uri", NS_TSLE))
                                        .write_inner_content(|w| {
                                            w.create_element("tsle:timeslicer")
                                                .with_attribute(("xmlns:tsle", NS_TSLE))
                                                .with_attribute(("name", name_esc.as_str()))
                                                .write_empty()?;
                                            Ok(())
                                        })?;
                                    Ok(())
                                })?;
                                Ok(())
                            })?;
                        Ok(())
                    })?;
                w.create_element("mc:Fallback").write_inner_content(|w| {
                    write_mc_slicer_fallback_sp(
                        w,
                        off_x,
                        off_y,
                        ext_cx,
                        ext_cy,
                        "This shape represents a timeline. Timelines are supported in Excel 2013 or later.",
                    )
                })?;
                Ok(())
            })?;
        w.create_element("xdr:clientData").write_empty()?;
        Ok(())
    })?;
    Ok(())
}

pub(crate) fn write_drawing_rels_xml<W: Write>(
    dest: &mut W,
    rels: &[DrawingOutRel],
) -> Result<(), GridError> {
    let mut w = Writer::new(dest);
    w.write_event(Event::Decl(BytesDecl::new(
        "1.0",
        Some("UTF-8"),
        Some("yes"),
    )))
    .map_err(xml_err)?;

    w.create_element("Relationships")
        .with_attribute(("xmlns", NS_PKG_REL))
        .write_inner_content(|w| {
            for rel in rels {
                let mut el = w
                    .create_element("Relationship")
                    .with_attribute(("Id", rel.id.as_str()))
                    .with_attribute(("Type", rel.rel_type.as_str()))
                    .with_attribute(("Target", rel.target.as_str()));
                if rel.external {
                    el = el.with_attribute(("TargetMode", "External"));
                }
                el.write_empty()?;
            }
            Ok(())
        })
        .map_err(xml_err)?;
    Ok(())
}

fn write_anchor_point<W: Write>(
    w: &mut Writer<W>,
    tag: &str,
    pt: &AnchorPoint,
) -> std::io::Result<()> {
    let col_s = pt.col.to_string();
    let coff_s = pt.col_off_emu.to_string();
    let row_s = pt.row.to_string();
    let roff_s = pt.row_off_emu.to_string();
    w.create_element(tag).write_inner_content(|w| {
        w.create_element("xdr:col")
            .write_text_content(BytesText::new(&col_s))?;
        w.create_element("xdr:colOff")
            .write_text_content(BytesText::new(&coff_s))?;
        w.create_element("xdr:row")
            .write_text_content(BytesText::new(&row_s))?;
        w.create_element("xdr:rowOff")
            .write_text_content(BytesText::new(&roff_s))?;
        Ok(())
    })?;
    Ok(())
}

fn write_xfrm<W: Write>(
    w: &mut Writer<W>,
    tag: &str,
    rotation_deg: f64,
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
) -> std::io::Result<()> {
    let rot_emu = (rotation_deg * EMU_ROT_PER_DEG).round() as i64;
    let rot_s = rot_emu.to_string();
    let x_s = off_x.to_string();
    let y_s = off_y.to_string();
    let cx_s = ext_cx.to_string();
    let cy_s = ext_cy.to_string();
    let mut el = w.create_element(tag);
    if rot_emu != 0 {
        el = el.with_attribute(("rot", rot_s.as_str()));
    }
    el.write_inner_content(|w| {
        w.create_element("a:off")
            .with_attribute(("x", x_s.as_str()))
            .with_attribute(("y", y_s.as_str()))
            .write_empty()?;
        w.create_element("a:ext")
            .with_attribute(("cx", cx_s.as_str()))
            .with_attribute(("cy", cy_s.as_str()))
            .write_empty()?;
        Ok(())
    })?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn write_pic_elem<W: Write>(
    w: &mut Writer<W>,
    d: &DrawingObject,
    description: &str,
    camera_range: Option<&str>,
    rid: &str,
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
) -> std::io::Result<()> {
    let id_s = d.id.to_string();
    let name_esc = escape_ooxml_text(&d.name);
    let descr_esc = escape_ooxml_text(description);

    w.create_element("xdr:pic").write_inner_content(|w| {
        w.create_element("xdr:nvPicPr").write_inner_content(|w| {
            let mut cnv = w
                .create_element("xdr:cNvPr")
                .with_attribute(("id", id_s.as_str()))
                .with_attribute(("name", name_esc.as_str()));
            if !description.is_empty() {
                cnv = cnv.with_attribute(("descr", descr_esc.as_str()));
            }
            if d.hidden {
                cnv = cnv.with_attribute(("hidden", "1"));
            }
            cnv.write_empty()?;

            w.create_element("xdr:cNvPicPr").write_inner_content(|w| {
                let mut locks = w.create_element("a:picLocks");
                if d.locked {
                    locks = locks
                        .with_attribute(("noMove", "1"))
                        .with_attribute(("noResize", "1"));
                } else {
                    locks = locks.with_attribute(("noChangeAspect", "1"));
                }
                locks.write_empty()?;
                if let Some(cr) = camera_range {
                    let cr_esc = escape_ooxml_text(cr);
                    w.create_element("a:extLst").write_inner_content(|w| {
                        w.create_element("a:ext")
                            .with_attribute(("uri", "{84589F7E-364E-4C9E-8A38-B11213B215E9}"))
                            .write_inner_content(|w| {
                                w.create_element("a14:cameraTool")
                                    .with_attribute(("cellRange", cr_esc.as_str()))
                                    .write_empty()?;
                                Ok(())
                            })?;
                        Ok(())
                    })?;
                }
                Ok(())
            })?;
            Ok(())
        })?;

        w.create_element("xdr:blipFill").write_inner_content(|w| {
            w.create_element("a:blip")
                .with_attribute(("xmlns:r", NS_REL))
                .with_attribute(("r:embed", rid))
                .write_empty()?;
            w.create_element("a:stretch").write_inner_content(|w| {
                w.create_element("a:fillRect").write_empty()?;
                Ok(())
            })?;
            Ok(())
        })?;

        w.create_element("xdr:spPr").write_inner_content(|w| {
            write_xfrm(w, "a:xfrm", d.rotation_deg, off_x, off_y, ext_cx, ext_cy)?;
            w.create_element("a:prstGeom")
                .with_attribute(("prst", "rect"))
                .write_inner_content(|w| {
                    w.create_element("a:avLst").write_empty()?;
                    Ok(())
                })?;
            Ok(())
        })?;
        Ok(())
    })?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn write_shape_elem<W: Write>(
    w: &mut Writer<W>,
    d: &DrawingObject,
    preset: ShapePreset,
    text: &str,
    style: &ShapeStyle,
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
) -> std::io::Result<()> {
    let id_s = d.id.to_string();
    let name_esc = escape_ooxml_text(&d.name);

    w.create_element("xdr:sp")
        .with_attribute(("macro", ""))
        .with_attribute(("textlink", ""))
        .write_inner_content(|w| {
            w.create_element("xdr:nvSpPr").write_inner_content(|w| {
                let mut cnv = w
                    .create_element("xdr:cNvPr")
                    .with_attribute(("id", id_s.as_str()))
                    .with_attribute(("name", name_esc.as_str()));
                if d.hidden {
                    cnv = cnv.with_attribute(("hidden", "1"));
                }
                cnv.write_empty()?;

                let mut cnv_sp = w.create_element("xdr:cNvSpPr");
                if preset.is_textbox() {
                    cnv_sp = cnv_sp.with_attribute(("txBox", "1"));
                }
                if d.locked {
                    cnv_sp.write_inner_content(|w| {
                        w.create_element("a:spLocks")
                            .with_attribute(("noMove", "1"))
                            .with_attribute(("noResize", "1"))
                            .write_empty()?;
                        Ok(())
                    })?;
                } else {
                    cnv_sp.write_empty()?;
                }
                Ok(())
            })?;

            w.create_element("xdr:spPr").write_inner_content(|w| {
                write_xfrm(w, "a:xfrm", d.rotation_deg, off_x, off_y, ext_cx, ext_cy)?;
                w.create_element("a:prstGeom")
                    .with_attribute(("prst", preset.as_ooxml_prst()))
                    .write_inner_content(|w| {
                        w.create_element("a:avLst").write_empty()?;
                        Ok(())
                    })?;
                if let Some(fill_rgb) = style.fill_rgb {
                    write_solid_fill_rgb(w, fill_rgb, style.fill_alpha)?;
                } else {
                    w.create_element("a:noFill").write_empty()?;
                }
                let ln_w = (style.stroke_width_pt.max(0.0) * EMU_PER_PT).round() as i64;
                let ln_w_s = ln_w.to_string();
                w.create_element("a:ln")
                    .with_attribute(("w", ln_w_s.as_str()))
                    .write_inner_content(|w| {
                        if let Some(stroke_rgb) = style.stroke_rgb {
                            write_solid_fill_rgb(w, stroke_rgb, 1.0)?;
                        } else {
                            w.create_element("a:noFill").write_empty()?;
                        }
                        Ok(())
                    })?;
                Ok(())
            })?;

            w.create_element("xdr:txBody").write_inner_content(|w| {
                w.create_element("a:bodyPr")
                    .with_attribute(("vertOverflow", "clip"))
                    .with_attribute(("horzOverflow", "clip"))
                    .with_attribute(("rtlCol", "0"))
                    .with_attribute(("anchor", style.v_align.as_ooxml()))
                    .write_empty()?;
                w.create_element("a:lstStyle").write_empty()?;

                let algn = dml_algn_str(style.h_align);
                let sz_s = ((style.font_size_pt * 100.0).round() as u32).to_string();
                let lines: Vec<&str> = text.split('\n').collect();
                for line in lines {
                    w.create_element("a:p").write_inner_content(|w| {
                        w.create_element("a:pPr")
                            .with_attribute(("algn", algn))
                            .write_empty()?;
                        if line.is_empty() {
                            let mut er = w
                                .create_element("a:endParaRPr")
                                .with_attribute(("lang", "en-US"))
                                .with_attribute(("sz", sz_s.as_str()));
                            if style.bold {
                                er = er.with_attribute(("b", "1"));
                            }
                            if let Some(frgb) = style.font_rgb {
                                er.write_inner_content(|w| write_solid_fill_rgb(w, frgb, 1.0))?;
                            } else {
                                er.write_empty()?;
                            }
                        } else {
                            w.create_element("a:r").write_inner_content(|w| {
                                let mut rpr = w
                                    .create_element("a:rPr")
                                    .with_attribute(("lang", "en-US"))
                                    .with_attribute(("sz", sz_s.as_str()));
                                if style.bold {
                                    rpr = rpr.with_attribute(("b", "1"));
                                }
                                if let Some(frgb) = style.font_rgb {
                                    rpr.write_inner_content(|w| {
                                        write_solid_fill_rgb(w, frgb, 1.0)
                                    })?;
                                } else {
                                    rpr.write_empty()?;
                                }
                                let mut tel = w.create_element("a:t");
                                if needs_xml_space_preserve(line) {
                                    tel = tel.with_attribute(("xml:space", "preserve"));
                                }
                                tel.write_text_content(BytesText::new(line))?;
                                Ok(())
                            })?;
                        }
                        Ok(())
                    })?;
                }
                Ok(())
            })?;
            Ok(())
        })?;
    Ok(())
}

/// Frame of a chart of Excel 2016, with a box of text for programs that do not know it.
#[allow(clippy::too_many_arguments)]
fn write_chartex_frame<W: Write>(
    w: &mut Writer<W>,
    d: &DrawingObject,
    rid: &str,
    (prefix, namespace): (&str, &str),
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
) -> std::io::Result<()> {
    let xmlns = format!("xmlns:{prefix}");
    w.create_element("mc:AlternateContent")
        .with_attribute(("xmlns:mc", NS_MC))
        .write_inner_content(|w| {
            w.create_element("mc:Choice")
                .with_attribute((xmlns.as_str(), namespace))
                .with_attribute(("Requires", prefix))
                .write_inner_content(|w| {
                    write_graphic_frame_elem(
                        w, d, rid, NS_CX, "cx:chart", off_x, off_y, ext_cx, ext_cy,
                    )
                })?;
            w.create_element("mc:Fallback").write_inner_content(|w| {
                write_mc_slicer_fallback_sp(
                    w,
                    off_x,
                    off_y,
                    ext_cx,
                    ext_cy,
                    "This chart isn't available in your version of Excel.",
                )
            })?;
            Ok(())
        })?;
    Ok(())
}

#[allow(clippy::too_many_arguments)]
fn write_graphic_frame_elem<W: Write>(
    w: &mut Writer<W>,
    d: &DrawingObject,
    rid: &str,
    chart_ns: &str,
    chart_tag: &str,
    off_x: i64,
    off_y: i64,
    ext_cx: i64,
    ext_cy: i64,
) -> std::io::Result<()> {
    let xmlns = format!("xmlns:{}", chart_tag.split(':').next().unwrap_or("c"));
    let id_s = d.id.to_string();
    let name_esc = escape_ooxml_text(&d.name);
    w.create_element("xdr:graphicFrame")
        .with_attribute(("macro", ""))
        .write_inner_content(|w| {
            w.create_element("xdr:nvGraphicFramePr")
                .write_inner_content(|w| {
                    let mut cnv = w
                        .create_element("xdr:cNvPr")
                        .with_attribute(("id", id_s.as_str()))
                        .with_attribute(("name", name_esc.as_str()));
                    if d.hidden {
                        cnv = cnv.with_attribute(("hidden", "1"));
                    }
                    cnv.write_empty()?;
                    w.create_element("xdr:cNvGraphicFramePr").write_empty()?;
                    Ok(())
                })?;
            write_xfrm(w, "xdr:xfrm", d.rotation_deg, off_x, off_y, ext_cx, ext_cy)?;
            w.create_element("a:graphic").write_inner_content(|w| {
                w.create_element("a:graphicData")
                    .with_attribute(("uri", chart_ns))
                    .write_inner_content(|w| {
                        w.create_element(chart_tag)
                            .with_attribute((xmlns.as_str(), chart_ns))
                            .with_attribute(("xmlns:r", NS_REL))
                            .with_attribute(("r:id", rid))
                            .write_empty()?;
                        Ok(())
                    })?;
                Ok(())
            })?;
            Ok(())
        })?;
    Ok(())
}

fn write_solid_fill_rgb<W: Write>(w: &mut Writer<W>, rgb: u32, alpha: f64) -> std::io::Result<()> {
    let hex = format!("{:06X}", rgb & 0x00FF_FFFF);
    let has_alpha = (alpha - 1.0).abs() > 1e-6;
    w.create_element("a:solidFill").write_inner_content(|w| {
        let srgb = w
            .create_element("a:srgbClr")
            .with_attribute(("val", hex.as_str()));
        if has_alpha {
            let alpha_val = ((alpha.clamp(0.0, 1.0) * 100_000.0).round() as u32).to_string();
            srgb.write_inner_content(|w| {
                w.create_element("a:alpha")
                    .with_attribute(("val", alpha_val.as_str()))
                    .write_empty()?;
                Ok(())
            })?;
        } else {
            srgb.write_empty()?;
        }
        Ok(())
    })?;
    Ok(())
}

fn xml_err(err: std::io::Error) -> GridError {
    GridError::Ooxml(format!("XML write error: {err}"))
}
