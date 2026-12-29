use std::sync::Arc;

use serde::{Deserialize, Serialize};

use crate::{MAX_COLS, MAX_ROWS};

use super::sheet::{Worksheet, DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT};
use super::style::{validate_rgb, HorizontalAlign};
use super::GridError;

pub const EMU_PER_PX: f64 = 9525.0;
pub const EMU_PER_PT: f64 = 12700.0;
pub const EMU_ROT_PER_DEG: f64 = 60_000.0;

typelib_enum! {
    /// Floating object anchor placement behavior matching Excel `XlPlacement`.
    pub enum AnchorPlacement (default = MoveAndSize) {
        MoveAndSize => ("move_and_size", "xlMoveAndSize", 1),
        Move => ("move", "xlMove", 2),
        FreeFloating => ("free_floating", "xlFreeFloating", 3),
    }
}

impl AnchorPlacement {
    pub const fn as_edit_as(self) -> &'static str {
        match self {
            Self::MoveAndSize => "twoCell",
            Self::Move => "oneCell",
            Self::FreeFloating => "absolute",
        }
    }

    pub fn parse_edit_as(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "twocell" | "two_cell" => Some(Self::MoveAndSize),
            "onecell" | "one_cell" => Some(Self::Move),
            "absolute" => Some(Self::FreeFloating),
            _ => None,
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        Self::parse_str(s)
            .or_else(|| Self::parse_edit_as(s))
            .ok_or_else(|| GridError::InvalidDrawing(format!("unknown placement '{s}'")))
    }
}

/// Grid cell anchor corner plus sub-cell EMU offset (`9525 EMU/px`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct AnchorPoint {
    pub col: u16,
    pub col_off_emu: i64,
    pub row: u32,
    pub row_off_emu: i64,
}

/// Anchor geometry mode (`twoCellAnchor`, `oneCellAnchor`, `absoluteAnchor`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub enum AnchorKind {
    TwoCell {
        from: AnchorPoint,
        to: AnchorPoint,
        edit_as: AnchorPlacement,
    },
    OneCell {
        from: AnchorPoint,
        width_emu: i64,
        height_emu: i64,
    },
    Absolute {
        x_emu: i64,
        y_emu: i64,
        width_emu: i64,
        height_emu: i64,
    },
}

impl AnchorKind {
    pub const fn placement(&self) -> AnchorPlacement {
        match self {
            Self::TwoCell { edit_as, .. } => *edit_as,
            Self::OneCell { .. } => AnchorPlacement::Move,
            Self::Absolute { .. } => AnchorPlacement::FreeFloating,
        }
    }

    pub fn validate(&self) -> Result<(), GridError> {
        match self {
            Self::TwoCell { from, to, .. } => {
                if from.col >= MAX_COLS || to.col >= MAX_COLS {
                    return Err(GridError::InvalidDrawing(
                        "anchor column exceeds worksheet bounds".to_string(),
                    ));
                }
                if from.row >= MAX_ROWS || to.row >= MAX_ROWS {
                    return Err(GridError::InvalidDrawing(
                        "anchor row exceeds worksheet bounds".to_string(),
                    ));
                }
            }
            Self::OneCell {
                from,
                width_emu,
                height_emu,
            } => {
                if from.col >= MAX_COLS || from.row >= MAX_ROWS {
                    return Err(GridError::InvalidDrawing(
                        "anchor origin exceeds worksheet bounds".to_string(),
                    ));
                }
                if *width_emu < 0 || *height_emu < 0 {
                    return Err(GridError::InvalidDrawing(
                        "drawing dimensions cannot be negative".to_string(),
                    ));
                }
            }
            Self::Absolute {
                width_emu,
                height_emu,
                ..
            } => {
                if *width_emu < 0 || *height_emu < 0 {
                    return Err(GridError::InvalidDrawing(
                        "drawing dimensions cannot be negative".to_string(),
                    ));
                }
            }
        }
        Ok(())
    }
}

/// DrawingML preset shape geometry identifier.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub enum ShapePreset {
    #[default]
    Rect,
    RoundRect,
    Ellipse,
    Triangle,
    Diamond,
    ArrowRight,
    ArrowLeft,
    ArrowUp,
    ArrowDown,
    Pentagon,
    Hexagon,
    Star5,
    Plus,
    Line,
    TextBox,
    CalloutRect,
}

impl ShapePreset {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Rect => "rect",
            Self::RoundRect => "round_rect",
            Self::Ellipse => "ellipse",
            Self::Triangle => "triangle",
            Self::Diamond => "diamond",
            Self::ArrowRight => "arrow_right",
            Self::ArrowLeft => "arrow_left",
            Self::ArrowUp => "arrow_up",
            Self::ArrowDown => "arrow_down",
            Self::Pentagon => "pentagon",
            Self::Hexagon => "hexagon",
            Self::Star5 => "star5",
            Self::Plus => "plus",
            Self::Line => "line",
            Self::TextBox => "text_box",
            Self::CalloutRect => "callout_rect",
        }
    }

    pub const fn as_ooxml_prst(self) -> &'static str {
        match self {
            Self::Rect | Self::TextBox => "rect",
            Self::RoundRect => "roundRect",
            Self::Ellipse => "ellipse",
            Self::Triangle => "triangle",
            Self::Diamond => "diamond",
            Self::ArrowRight => "rightArrow",
            Self::ArrowLeft => "leftArrow",
            Self::ArrowUp => "upArrow",
            Self::ArrowDown => "downArrow",
            Self::Pentagon => "homePlate",
            Self::Hexagon => "hexagon",
            Self::Star5 => "star5",
            Self::Plus => "mathPlus",
            Self::Line => "line",
            Self::CalloutRect => "wedgeRectCallout",
        }
    }

    pub const fn is_textbox(self) -> bool {
        matches!(self, Self::TextBox)
    }

    pub fn from_ooxml(prst: &str, is_txbox: bool) -> Self {
        let norm = prst.trim().to_ascii_lowercase();
        if is_txbox && (norm.is_empty() || norm == "rect") {
            return Self::TextBox;
        }
        match norm.as_str() {
            "roundrect" => Self::RoundRect,
            "ellipse" => Self::Ellipse,
            "triangle" | "isotriangle" | "rttriangle" => Self::Triangle,
            "diamond" => Self::Diamond,
            "rightarrow" => Self::ArrowRight,
            "leftarrow" => Self::ArrowLeft,
            "uparrow" => Self::ArrowUp,
            "downarrow" => Self::ArrowDown,
            "homeplate" | "pentagon" => Self::Pentagon,
            "hexagon" => Self::Hexagon,
            "star5" => Self::Star5,
            "mathplus" | "plus" => Self::Plus,
            "line" | "straightconnector1" => Self::Line,
            "wedgerectcallout" | "rectcallout" | "wedgeroundrectcallout" => Self::CalloutRect,
            _ => Self::Rect,
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim().to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "rect" | "rectangle" => Ok(Self::Rect),
            "round_rect" | "roundrect" | "rounded_rectangle" => Ok(Self::RoundRect),
            "ellipse" | "oval" | "circle" => Ok(Self::Ellipse),
            "triangle" | "isotriangle" => Ok(Self::Triangle),
            "diamond" => Ok(Self::Diamond),
            "arrow_right" | "rightarrow" | "right_arrow" => Ok(Self::ArrowRight),
            "arrow_left" | "leftarrow" | "left_arrow" => Ok(Self::ArrowLeft),
            "arrow_up" | "uparrow" | "up_arrow" => Ok(Self::ArrowUp),
            "arrow_down" | "downarrow" | "down_arrow" => Ok(Self::ArrowDown),
            "pentagon" | "homeplate" | "home_plate" => Ok(Self::Pentagon),
            "hexagon" => Ok(Self::Hexagon),
            "star5" | "star" | "5_point_star" => Ok(Self::Star5),
            "plus" | "mathplus" | "cross" => Ok(Self::Plus),
            "line" | "straightconnector1" => Ok(Self::Line),
            "text_box" | "textbox" => Ok(Self::TextBox),
            "callout_rect" | "calloutrect" | "wedgerectcallout" | "rectcallout" | "callout" => {
                Ok(Self::CalloutRect)
            }
            _ => Err(GridError::InvalidDrawing(format!(
                "unknown shape preset '{s}'"
            ))),
        }
    }
}

/// Vertical place of the text inside a shape (DrawingML `<a:bodyPr anchor>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default, Serialize, Deserialize)]
pub enum ShapeTextAnchor {
    #[default]
    Top,
    Center,
    Bottom,
}

impl ShapeTextAnchor {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Top => "top",
            Self::Center => "center",
            Self::Bottom => "bottom",
        }
    }

    pub const fn as_ooxml(self) -> &'static str {
        match self {
            Self::Top => "t",
            Self::Center => "ctr",
            Self::Bottom => "b",
        }
    }

    pub fn from_ooxml(s: &str) -> Self {
        match s.trim() {
            "ctr" => Self::Center,
            "b" => Self::Bottom,
            _ => Self::Top,
        }
    }
}

/// Visual fill, stroke, and text formatting for a floating shape or text box.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct ShapeStyle {
    pub fill_rgb: Option<u32>,
    pub fill_alpha: f64,
    pub stroke_rgb: Option<u32>,
    pub stroke_width_pt: f64,
    pub font_rgb: Option<u32>,
    pub font_size_pt: f64,
    pub bold: bool,
    pub h_align: HorizontalAlign,
    /// Where the text sits in the shape: `top` (Excel's default), `center` or `bottom`.
    #[serde(default)]
    pub v_align: ShapeTextAnchor,
}

impl Default for ShapeStyle {
    fn default() -> Self {
        Self {
            fill_rgb: None,
            fill_alpha: 1.0,
            stroke_rgb: None,
            stroke_width_pt: 1.0,
            font_rgb: None,
            font_size_pt: 11.0,
            bold: false,
            h_align: HorizontalAlign::Left,
            v_align: ShapeTextAnchor::Top,
        }
    }
}

impl ShapeStyle {
    pub fn validate(&self) -> Result<(), GridError> {
        if let Some(rgb) = self.fill_rgb {
            validate_rgb(rgb)?;
        }
        if let Some(rgb) = self.stroke_rgb {
            validate_rgb(rgb)?;
        }
        if let Some(rgb) = self.font_rgb {
            validate_rgb(rgb)?;
        }
        if !self.fill_alpha.is_finite() || !(0.0..=1.0).contains(&self.fill_alpha) {
            return Err(GridError::InvalidDrawing(format!(
                "fill_alpha must be within 0.0..=1.0, got {}",
                self.fill_alpha
            )));
        }
        if !self.stroke_width_pt.is_finite() || self.stroke_width_pt < 0.0 {
            return Err(GridError::InvalidDrawing(format!(
                "stroke_width_pt cannot be negative, got {}",
                self.stroke_width_pt
            )));
        }
        if !self.font_size_pt.is_finite() || self.font_size_pt <= 0.0 {
            return Err(GridError::InvalidDrawing(format!(
                "font_size_pt must be positive, got {}",
                self.font_size_pt
            )));
        }
        Ok(())
    }
}

/// Deduplicated binary image asset stored in `Workbook::media`.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct MediaAsset {
    pub id: u32,
    pub content_type: String,
    pub extension: String,
    pub bytes: Vec<u8>,
}

/// Detects canonical `(extension, content_type)` for PNG/JPEG/GIF/BMP/SVG payloads.
pub fn detect_media_format(
    bytes: &[u8],
    ext_hint: Option<&str>,
    ct_hint: Option<&str>,
) -> Result<(String, String), GridError> {
    if bytes.is_empty() {
        return Err(GridError::InvalidDrawing(
            "image media payload cannot be empty".to_string(),
        ));
    }

    if bytes.len() >= 8 && &bytes[..8] == b"\x89PNG\r\n\x1a\n" {
        return Ok(("png".to_string(), "image/png".to_string()));
    }
    if bytes.len() >= 3 && bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[2] == 0xFF {
        return Ok(("jpg".to_string(), "image/jpeg".to_string()));
    }
    if bytes.len() >= 6 && (&bytes[..6] == b"GIF87a" || &bytes[..6] == b"GIF89a") {
        return Ok(("gif".to_string(), "image/gif".to_string()));
    }
    if bytes.len() >= 2 && &bytes[..2] == b"BM" {
        return Ok(("bmp".to_string(), "image/bmp".to_string()));
    }
    if let Ok(text) = std::str::from_utf8(&bytes[..bytes.len().min(512)]) {
        let trimmed = text.trim_start_matches('\u{FEFF}').trim_start();
        let lower = trimmed.to_ascii_lowercase();
        if lower.starts_with("<svg") || (lower.starts_with("<?xml") && lower.contains("<svg")) {
            return Ok(("svg".to_string(), "image/svg+xml".to_string()));
        }
    }

    if let Some(ext_raw) = ext_hint {
        let ext = ext_raw.trim().trim_start_matches('.').to_ascii_lowercase();
        if let Some(ct) = content_type_for_extension(&ext) {
            return Ok((
                if ext == "jpeg" {
                    "jpg".to_string()
                } else {
                    ext
                },
                ct.to_string(),
            ));
        }
    }
    if let Some(ct_raw) = ct_hint {
        let ct = ct_raw.trim().to_ascii_lowercase();
        match ct.as_str() {
            "image/png" => return Ok(("png".to_string(), ct)),
            "image/jpeg" | "image/jpg" => return Ok(("jpg".to_string(), "image/jpeg".to_string())),
            "image/gif" => return Ok(("gif".to_string(), ct)),
            "image/bmp" | "image/x-ms-bmp" => {
                return Ok(("bmp".to_string(), "image/bmp".to_string()))
            }
            "image/svg+xml" => return Ok(("svg".to_string(), ct)),
            _ => {}
        }
    }

    Err(GridError::InvalidDrawing(
        "unsupported or unrecognized image format (expected PNG, JPEG, GIF, BMP, or SVG)"
            .to_string(),
    ))
}

pub fn content_type_for_extension(ext: &str) -> Option<&'static str> {
    match ext
        .trim()
        .trim_start_matches('.')
        .to_ascii_lowercase()
        .as_str()
    {
        "png" => Some("image/png"),
        "jpg" | "jpeg" => Some("image/jpeg"),
        "gif" => Some("image/gif"),
        "bmp" => Some("image/bmp"),
        "svg" => Some("image/svg+xml"),
        _ => None,
    }
}

/// Excel worksheet Form Control type serialized via VML `<x:ClientData ObjectType="...">`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default, Serialize, Deserialize)]
pub enum FormControlKind {
    #[default]
    Button,
    CheckBox,
    OptionButton,
    SpinButton,
    ListBox,
    ComboBox,
}

impl FormControlKind {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Button => "button",
            Self::CheckBox => "checkbox",
            Self::OptionButton => "option_button",
            Self::SpinButton => "spin_button",
            Self::ListBox => "list_box",
            Self::ComboBox => "combo_box",
        }
    }

    pub const fn default_label(self) -> &'static str {
        match self {
            Self::Button => "Button",
            Self::CheckBox => "Check Box",
            Self::OptionButton => "Option Button",
            Self::SpinButton | Self::ListBox | Self::ComboBox => "",
        }
    }

    pub const fn to_vml_object_type(self) -> &'static str {
        match self {
            Self::Button => "Button",
            Self::CheckBox => "Checkbox",
            Self::OptionButton => "Radio",
            Self::SpinButton => "Spin",
            Self::ListBox => "List",
            Self::ComboBox => "Drop",
        }
    }

    pub fn from_vml_object_type(s: &str) -> Option<Self> {
        match s.trim().to_ascii_lowercase().as_str() {
            "button" => Some(Self::Button),
            "checkbox" => Some(Self::CheckBox),
            "radio" => Some(Self::OptionButton),
            "spin" => Some(Self::SpinButton),
            "list" => Some(Self::ListBox),
            "drop" => Some(Self::ComboBox),
            _ => None,
        }
    }

    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim().to_ascii_lowercase().replace(['-', ' ', '_'], "");
        match norm.as_str() {
            "button" | "btn" | "commandbutton" => Ok(Self::Button),
            "checkbox" | "check" | "chk" => Ok(Self::CheckBox),
            "optionbutton" | "option" | "radio" | "radiobutton" | "opt" => Ok(Self::OptionButton),
            "spinbutton" | "spin" | "spinner" => Ok(Self::SpinButton),
            "listbox" | "list" => Ok(Self::ListBox),
            "combobox" | "combo" | "dropdown" | "drop" => Ok(Self::ComboBox),
            _ => Err(GridError::InvalidDrawing(format!(
                "unknown form control kind '{s}'"
            ))),
        }
    }
}

/// Content variant of a floating drawing object.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub enum DrawingKind {
    Picture {
        media_id: u32,
        description: String,
    },
    CameraPicture {
        media_id: u32,
        description: String,
        formula: String,
    },
    Shape {
        preset: ShapePreset,
        text: String,
        style: ShapeStyle,
    },
    ChartRef {
        chart_id: u32,
    },
    FormControl {
        control_kind: FormControlKind,
        label: String,
        macro_name: Option<String>,
        linked_cell: Option<String>,
        checked: bool,
        value: i32,
        min: i32,
        max: i32,
        step: i32,
        #[serde(default)]
        input_range: Option<String>,
    },
}

/// A part of the file that the XML of an object names.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DrawingSourceRel {
    pub id: String,
    pub rel_type: String,
    /// Path of the part in the file, or the outside address.
    pub target: String,
    pub external: bool,
    /// The picture in the workbook, for a picture of a known kind.
    pub media_id: Option<u32>,
}

/// XML of an object as its file holds it, with all that the other fields cannot tell.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DrawingSource {
    pub xml: String,
    pub rels: Vec<DrawingSourceRel>,
    /// Place, turn and lock the XML was written for.
    pub anchor: AnchorKind,
    pub rotation_deg: f64,
    pub client_data: String,
    pub locked: bool,
    /// What a SmartArt looks like, from its own part.
    pub diagram_xml: Option<String>,
}

impl DrawingSource {
    /// Whether the object is a group, a SmartArt or ink, which the other fields do not describe.
    pub fn stands_alone(&self) -> bool {
        let tag = self.xml.trim_start_matches('<');
        let tag = tag.split([' ', '>', '/']).next().unwrap_or(tag);
        !matches!(tag.rsplit(':').next(), Some("sp" | "cxnSp" | "pic"))
    }
}

/// Floating drawing item stored per worksheet in Z-order.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DrawingObject {
    pub id: u32,
    pub name: String,
    pub anchor: AnchorKind,
    pub z_order: u32,
    pub rotation_deg: f64,
    pub hidden: bool,
    pub locked: bool,
    pub kind: DrawingKind,
    #[serde(default)]
    pub source: Option<Arc<DrawingSource>>,
}

impl DrawingObject {
    pub fn validate(&self) -> Result<(), GridError> {
        self.anchor.validate()?;
        if !self.rotation_deg.is_finite() {
            return Err(GridError::InvalidDrawing(
                "rotation_deg must be finite".to_string(),
            ));
        }
        match &self.kind {
            DrawingKind::Shape { style, .. } => style.validate()?,
            DrawingKind::FormControl { min, max, step, .. } => {
                if *min > *max {
                    return Err(GridError::InvalidDrawing(
                        "form control min cannot exceed max".to_string(),
                    ));
                }
                if *step < 1 {
                    return Err(GridError::InvalidDrawing(
                        "form control step must be >= 1".to_string(),
                    ));
                }
            }
            DrawingKind::CameraPicture { formula, .. } => {
                if formula.trim().is_empty() {
                    return Err(GridError::InvalidDrawing(
                        "camera_range formula cannot be empty".to_string(),
                    ));
                }
            }
            DrawingKind::Picture { .. } | DrawingKind::ChartRef { .. } => {}
        }
        Ok(())
    }
}

/// Reordering operations on worksheet drawing Z-order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DrawingReorderOp {
    BringToFront,
    SendToBack,
    BringForward,
    SendBackward,
}

impl DrawingReorderOp {
    pub fn parse_flexible(s: &str) -> Result<Self, GridError> {
        let norm = s.trim().to_ascii_lowercase().replace(['-', ' '], "_");
        match norm.as_str() {
            "bring_to_front" | "front" | "to_front" => Ok(Self::BringToFront),
            "send_to_back" | "back" | "to_back" => Ok(Self::SendToBack),
            "bring_forward" | "forward" => Ok(Self::BringForward),
            "send_backward" | "backward" => Ok(Self::SendBackward),
            _ => Err(GridError::InvalidDrawing(format!(
                "unknown reorder action '{s}'"
            ))),
        }
    }
}

/// Partial update specification for `UpdateDrawingCommand`.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct DrawingUpdate {
    pub name: Option<String>,
    pub anchor: Option<AnchorKind>,
    pub rotation_deg: Option<f64>,
    pub hidden: Option<bool>,
    pub locked: Option<bool>,
    pub preset: Option<ShapePreset>,
    pub text: Option<String>,
    pub fill_rgb: Option<Option<u32>>,
    pub fill_alpha: Option<f64>,
    pub stroke_rgb: Option<Option<u32>>,
    pub stroke_width_pt: Option<f64>,
    pub font_rgb: Option<Option<u32>>,
    pub font_size_pt: Option<f64>,
    pub bold: Option<bool>,
    pub h_align: Option<HorizontalAlign>,
    pub description: Option<String>,
    pub control_kind: Option<FormControlKind>,
    pub macro_name: Option<Option<String>>,
    pub linked_cell: Option<Option<String>>,
    pub checked: Option<bool>,
    pub value: Option<i32>,
    pub min: Option<i32>,
    pub max: Option<i32>,
    pub step: Option<i32>,
    pub input_range: Option<Option<String>>,
    pub camera_range: Option<String>,
    /// New XML of the object, written to agree with the other changes.
    pub source_xml: Option<String>,
}

impl DrawingUpdate {
    /// Whether the look or the text changes, which the kept XML then no longer tells.
    fn changes_look(&self) -> bool {
        self.preset.is_some()
            || self.text.is_some()
            || self.fill_rgb.is_some()
            || self.fill_alpha.is_some()
            || self.stroke_rgb.is_some()
            || self.stroke_width_pt.is_some()
            || self.font_rgb.is_some()
            || self.font_size_pt.is_some()
            || self.bold.is_some()
            || self.h_align.is_some()
    }

    fn apply_source(&self, obj: &mut DrawingObject) {
        if let Some(ref xml) = self.source_xml {
            let mut source = match obj.source.take() {
                Some(kept) => Arc::unwrap_or_clone(kept),
                None => DrawingSource {
                    xml: String::new(),
                    rels: match obj.kind {
                        DrawingKind::Picture { media_id, .. } => vec![DrawingSourceRel {
                            id: "rId1".to_string(),
                            rel_type: crate::ooxml::REL_IMAGE.to_string(),
                            target: String::new(),
                            external: false,
                            media_id: Some(media_id),
                        }],
                        _ => Vec::new(),
                    },
                    anchor: obj.anchor.clone(),
                    rotation_deg: obj.rotation_deg,
                    client_data: String::new(),
                    locked: obj.locked,
                    diagram_xml: None,
                },
            };
            source.xml = xml.clone();
            obj.source = Some(Arc::new(source));
        } else if self.changes_look()
            && matches!(obj.kind, DrawingKind::Shape { .. })
            && obj.source.as_ref().is_some_and(|s| !s.stands_alone())
        {
            obj.source = None;
        }
    }

    pub fn apply_to(&self, obj: &mut DrawingObject) -> Result<(), GridError> {
        self.apply_source(obj);
        if let Some(ref name) = self.name {
            obj.name = name.clone();
        }
        if let Some(ref anchor) = self.anchor {
            anchor.validate()?;
            obj.anchor = anchor.clone();
        }
        if let Some(rot) = self.rotation_deg {
            if !rot.is_finite() {
                return Err(GridError::InvalidDrawing(
                    "rotation_deg must be finite".to_string(),
                ));
            }
            obj.rotation_deg = rot;
        }
        if let Some(hidden) = self.hidden {
            obj.hidden = hidden;
        }
        if let Some(locked) = self.locked {
            obj.locked = locked;
        }
        match &mut obj.kind {
            DrawingKind::Shape {
                preset,
                text,
                style,
            } => {
                if let Some(p) = self.preset {
                    *preset = p;
                }
                if let Some(ref t) = self.text {
                    *text = t.clone();
                }
                if let Some(fr) = self.fill_rgb {
                    style.fill_rgb = fr;
                }
                if let Some(fa) = self.fill_alpha {
                    style.fill_alpha = fa;
                }
                if let Some(sr) = self.stroke_rgb {
                    style.stroke_rgb = sr;
                }
                if let Some(sw) = self.stroke_width_pt {
                    style.stroke_width_pt = sw;
                }
                if let Some(ftr) = self.font_rgb {
                    style.font_rgb = ftr;
                }
                if let Some(fs) = self.font_size_pt {
                    style.font_size_pt = fs;
                }
                if let Some(b) = self.bold {
                    style.bold = b;
                }
                if let Some(ha) = self.h_align {
                    style.h_align = ha;
                }
                style.validate()?;
            }
            DrawingKind::Picture { description, .. } => {
                if let Some(ref d) = self.description {
                    *description = d.clone();
                }
            }
            DrawingKind::CameraPicture {
                description,
                formula,
                ..
            } => {
                if let Some(ref d) = self.description {
                    *description = d.clone();
                }
                if let Some(ref cr) = self.camera_range {
                    let trimmed = cr.trim();
                    if trimmed.is_empty() {
                        return Err(GridError::InvalidDrawing(
                            "camera_range formula cannot be empty".to_string(),
                        ));
                    }
                    *formula = trimmed.to_string();
                }
            }
            DrawingKind::ChartRef { .. } => {}
            DrawingKind::FormControl {
                control_kind,
                label,
                macro_name,
                linked_cell,
                checked,
                value,
                min,
                max,
                step,
                input_range,
            } => {
                if let Some(ck) = self.control_kind {
                    *control_kind = ck;
                }
                if let Some(ref t) = self.text {
                    *label = t.clone();
                }
                if let Some(ref mn) = self.macro_name {
                    *macro_name = mn.clone();
                }
                if let Some(ref lc) = self.linked_cell {
                    *linked_cell = lc.clone();
                }
                if let Some(ref ir) = self.input_range {
                    *input_range = ir.clone();
                }
                if let Some(ch) = self.checked {
                    *checked = ch;
                }
                if let Some(mn) = self.min {
                    *min = mn;
                }
                if let Some(mx) = self.max {
                    *max = mx;
                }
                if let Some(st) = self.step {
                    *step = st;
                }
                if let Some(val) = self.value {
                    *value = val;
                }
                if *min > *max {
                    return Err(GridError::InvalidDrawing(
                        "form control min cannot exceed max".to_string(),
                    ));
                }
                if *step < 1 {
                    return Err(GridError::InvalidDrawing(
                        "form control step must be >= 1".to_string(),
                    ));
                }
                *value = (*value).clamp(*min, *max);
            }
        }
        Ok(())
    }
}

/// The size asked for; the usual one stands for the size the sheet itself has.
#[inline]
fn sheet_default_dim(val: f64, usual: f64, of_sheet: f64) -> f64 {
    if val.is_finite() && val > 0.0 && val != usual {
        val
    } else {
        of_sheet
    }
}

/// Computes cumulative X pixel position of column `col` in O(|column overrides| + |bands|).
pub fn col_x_px(ws: &Worksheet, col: u16, default_col_px: f64) -> f64 {
    let def_w = sheet_default_dim(default_col_px, DEFAULT_COL_WIDTH, ws.default_col_px());
    let clamped = col.min(MAX_COLS) as u32;
    axis_offset_px(
        clamped,
        def_w,
        ws.hidden_cols().iter().map(|&c| c as u32),
        ws.manual_hidden_col_bands(),
        ws.col_widths().iter().map(|(&c, &w)| (c as u32, w)),
        ws.col_width_bands(),
    )
}

/// Computes cumulative Y pixel position of row `row` in O(|row overrides| + |bands|).
pub fn row_y_px(ws: &Worksheet, row: u32, default_row_px: f64) -> f64 {
    let def_h = sheet_default_dim(default_row_px, DEFAULT_ROW_HEIGHT, ws.default_row_px());
    let clamped = row.min(MAX_ROWS);
    axis_offset_px(
        clamped,
        def_h,
        ws.hidden_rows().iter().copied(),
        ws.manual_hidden_row_bands(),
        ws.row_heights().iter().map(|(&r, &h)| (r, h)),
        ws.row_height_bands(),
    )
}

fn axis_offset_px(
    clamped: u32,
    def_dim: f64,
    hidden_points: impl Iterator<Item = u32> + Clone,
    hidden_bands: &[(u32, u32)],
    size_points: impl Iterator<Item = (u32, f64)>,
    size_bands: &[(u32, u32, f64)],
) -> f64 {
    if clamped == 0 {
        return 0.0;
    }
    let in_hidden_band = |idx: u32| hidden_bands.iter().any(|&(a, b)| idx >= a && idx <= b);
    let hidden_pt_vec: Vec<u32> = hidden_points
        .filter(|&idx| idx < clamped && !in_hidden_band(idx))
        .collect();
    let is_hidden = |idx: u32| in_hidden_band(idx) || hidden_pt_vec.contains(&idx);

    let mut acc = (clamped as f64) * def_dim;
    for &(a, b) in hidden_bands {
        if a < clamped {
            let cnt = (b.min(clamped - 1) - a + 1) as f64;
            acc -= cnt * def_dim;
        }
    }
    acc -= (hidden_pt_vec.len() as f64) * def_dim;
    for (idx, sz) in size_points {
        if idx < clamped && !is_hidden(idx) {
            acc += sz - def_dim;
        }
    }
    for &(a, b, sz) in size_bands {
        if a < clamped {
            let end = b.min(clamped - 1);
            let mut visible = (end - a + 1) as i64;
            for &(ha, hb) in hidden_bands {
                if ha <= end && hb >= a {
                    visible -= (hb.min(end) - ha.max(a) + 1) as i64;
                }
            }
            for &hp in &hidden_pt_vec {
                if hp >= a && hp <= end {
                    visible -= 1;
                }
            }
            if visible > 0 {
                acc += (visible as f64) * (sz - def_dim);
            }
        }
    }
    acc.max(0.0)
}

/// Computes freeze-pane split coordinates and scrollable offset
/// `(freeze_x, freeze_y, scroll_dx, scroll_dy)` in O(|column overrides| + |row overrides|).
pub fn sheet_scroll_geometry(
    ws: &Worksheet,
    left_col: u16,
    top_row: u32,
    default_col_px: f64,
    default_row_px: f64,
) -> (f64, f64, f64, f64) {
    let (fr, fc) = ws.freeze_panes();
    let freeze_x = col_x_px(ws, fc, default_col_px);
    let freeze_y = row_y_px(ws, fr, default_row_px);
    let scroll_dx = (col_x_px(ws, left_col, default_col_px) - freeze_x).max(0.0);
    let scroll_dy = (row_y_px(ws, top_row, default_row_px) - freeze_y).max(0.0);
    (freeze_x, freeze_y, scroll_dx, scroll_dy)
}

/// Resolves an `AnchorPoint` to sheet pixel coordinates `(x, y)` with out-of-bounds guards
/// and zero-width/zero-height handling for hidden rows/columns.
pub fn anchor_point_to_px(
    ws: &Worksheet,
    pt: &AnchorPoint,
    default_col_px: f64,
    default_row_px: f64,
) -> (f64, f64) {
    let x = if pt.col >= MAX_COLS {
        col_x_px(ws, MAX_COLS, default_col_px)
    } else {
        let base_x = col_x_px(ws, pt.col, default_col_px);
        let off_x = if ws.is_col_hidden(pt.col).unwrap_or(false) {
            0.0
        } else {
            (pt.col_off_emu as f64) / EMU_PER_PX
        };
        (base_x + off_x).max(0.0)
    };

    let y = if pt.row >= MAX_ROWS {
        row_y_px(ws, MAX_ROWS, default_row_px)
    } else {
        let base_y = row_y_px(ws, pt.row, default_row_px);
        let off_y = if ws.is_row_hidden(pt.row).unwrap_or(false) {
            0.0
        } else {
            (pt.row_off_emu as f64) / EMU_PER_PX
        };
        (base_y + off_y).max(0.0)
    };

    (x, y)
}

/// Resolves `drawing`'s pixel bounding rectangle `(x, y, width, height)` in sheet coordinates
/// (`9525 EMU/px`), honoring sparse row/col sizes, hidden rows/cols as 0, and anchor placement.
pub fn resolve_drawing_rect(
    ws: &Worksheet,
    drawing: &DrawingObject,
    default_col_px: f64,
    default_row_px: f64,
) -> (f64, f64, f64, f64) {
    match &drawing.anchor {
        AnchorKind::TwoCell { from, to, .. } => {
            let (x1, y1) = anchor_point_to_px(ws, from, default_col_px, default_row_px);
            let (x2, y2) = anchor_point_to_px(ws, to, default_col_px, default_row_px);
            (x1, y1, (x2 - x1).max(0.0), (y2 - y1).max(0.0))
        }
        AnchorKind::OneCell {
            from,
            width_emu,
            height_emu,
        } => {
            let (x, y) = anchor_point_to_px(ws, from, default_col_px, default_row_px);
            let w = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            (x, y, w, h)
        }
        AnchorKind::Absolute {
            x_emu,
            y_emu,
            width_emu,
            height_emu,
        } => {
            let x = ((*x_emu as f64) / EMU_PER_PX).max(0.0);
            let y = ((*y_emu as f64) / EMU_PER_PX).max(0.0);
            let w = ((*width_emu as f64) / EMU_PER_PX).max(0.0);
            let h = ((*height_emu as f64) / EMU_PER_PX).max(0.0);
            (x, y, w, h)
        }
    }
}

fn px_to_col_anchor(ws: &Worksheet, x_px: f64, default_col_px: f64) -> (u16, i64) {
    let def_w = sheet_default_dim(default_col_px, DEFAULT_COL_WIDTH, ws.default_col_px());
    let (idx, emu) = px_to_axis_anchor(
        x_px,
        def_w,
        MAX_COLS as u32,
        ws.hidden_cols().iter().map(|&c| c as u32),
        ws.manual_hidden_col_bands(),
        ws.col_widths().iter().map(|(&c, &w)| (c as u32, w)),
        ws.col_width_bands(),
    );
    (idx as u16, emu)
}

fn px_to_row_anchor(ws: &Worksheet, y_px: f64, default_row_px: f64) -> (u32, i64) {
    let def_h = sheet_default_dim(default_row_px, DEFAULT_ROW_HEIGHT, ws.default_row_px());
    px_to_axis_anchor(
        y_px,
        def_h,
        MAX_ROWS,
        ws.hidden_rows().iter().copied(),
        ws.manual_hidden_row_bands(),
        ws.row_heights().iter().map(|(&r, &h)| (r, h)),
        ws.row_height_bands(),
    )
}

fn px_to_axis_anchor(
    target_px: f64,
    def_dim: f64,
    max_axis: u32,
    hidden_points: impl Iterator<Item = u32>,
    hidden_bands: &[(u32, u32)],
    size_points: impl Iterator<Item = (u32, f64)>,
    size_bands: &[(u32, u32, f64)],
) -> (u32, i64) {
    let target = if target_px.is_finite() && target_px > 0.0 {
        target_px
    } else {
        0.0
    };
    let mut hidden_pts: Vec<u32> = hidden_points.filter(|&i| i < max_axis).collect();
    hidden_pts.sort_unstable();
    let size_pts: Vec<(u32, f64)> = size_points.filter(|&(i, _)| i < max_axis).collect();

    let mut bounds: Vec<u32> = Vec::with_capacity(
        2 + hidden_pts.len() * 2
            + hidden_bands.len() * 2
            + size_pts.len() * 2
            + size_bands.len() * 2,
    );
    bounds.push(0);
    bounds.push(max_axis);
    for &i in &hidden_pts {
        bounds.push(i);
        bounds.push((i + 1).min(max_axis));
    }
    for &(a, b) in hidden_bands {
        if a < max_axis {
            bounds.push(a);
            bounds.push((b + 1).min(max_axis));
        }
    }
    for &(i, _) in &size_pts {
        bounds.push(i);
        bounds.push((i + 1).min(max_axis));
    }
    for &(a, b, _) in size_bands {
        if a < max_axis {
            bounds.push(a);
            bounds.push((b + 1).min(max_axis));
        }
    }
    bounds.sort_unstable();
    bounds.dedup();

    let is_hidden_at = |idx: u32| -> bool {
        hidden_pts.binary_search(&idx).is_ok()
            || hidden_bands.iter().any(|&(a, b)| idx >= a && idx <= b)
    };
    let size_at = |idx: u32| -> f64 {
        if let Some(&(_, sz)) = size_pts.iter().find(|&&(i, _)| i == idx) {
            return sz;
        }
        if let Some(&(_, _, sz)) = size_bands.iter().find(|&&(a, b, _)| idx >= a && idx <= b) {
            return sz;
        }
        def_dim
    };

    let mut cursor_px = 0.0;
    for pair in bounds.windows(2) {
        let seg_start = pair[0];
        let seg_end_excl = pair[1];
        if seg_start >= seg_end_excl {
            continue;
        }
        let hidden = is_hidden_at(seg_start);
        let dim = if hidden { 0.0 } else { size_at(seg_start) };
        let len = (seg_end_excl - seg_start) as f64;
        let seg_px = len * dim;
        if !hidden && dim > 0.0 && target < cursor_px + seg_px {
            let offset = ((target - cursor_px) / dim).floor().max(0.0) as u32;
            let idx = seg_start.saturating_add(offset).min(max_axis - 1);
            let rem = (target - (cursor_px + (offset as f64) * dim)).max(0.0);
            return (idx, (rem * EMU_PER_PX).round() as i64);
        }
        cursor_px += seg_px;
    }

    (max_axis - 1, 0)
}

/// Converts sheet pixel coordinates `(x_px, y_px)` into an `AnchorPoint`.
pub fn px_to_anchor_point(
    ws: &Worksheet,
    x_px: f64,
    y_px: f64,
    default_col_px: f64,
    default_row_px: f64,
) -> AnchorPoint {
    let (col, col_off_emu) = px_to_col_anchor(ws, x_px, default_col_px);
    let (row, row_off_emu) = px_to_row_anchor(ws, y_px, default_row_px);
    AnchorPoint {
        col,
        col_off_emu,
        row,
        row_off_emu,
    }
}

/// Converts a pixel rectangle `(x_px, y_px, w_px, h_px)` and `AnchorPlacement` into `AnchorKind`.
#[allow(clippy::too_many_arguments)]
pub fn rect_to_anchor(
    ws: &Worksheet,
    x_px: f64,
    y_px: f64,
    w_px: f64,
    h_px: f64,
    placement: AnchorPlacement,
    default_col_px: f64,
    default_row_px: f64,
) -> AnchorKind {
    let sx = if x_px.is_finite() && x_px > 0.0 {
        x_px
    } else {
        0.0
    };
    let sy = if y_px.is_finite() && y_px > 0.0 {
        y_px
    } else {
        0.0
    };
    let sw = if w_px.is_finite() && w_px > 0.0 {
        w_px
    } else {
        0.0
    };
    let sh = if h_px.is_finite() && h_px > 0.0 {
        h_px
    } else {
        0.0
    };

    match placement {
        AnchorPlacement::MoveAndSize => AnchorKind::TwoCell {
            from: px_to_anchor_point(ws, sx, sy, default_col_px, default_row_px),
            to: px_to_anchor_point(ws, sx + sw, sy + sh, default_col_px, default_row_px),
            edit_as: AnchorPlacement::MoveAndSize,
        },
        AnchorPlacement::Move => AnchorKind::OneCell {
            from: px_to_anchor_point(ws, sx, sy, default_col_px, default_row_px),
            width_emu: (sw * EMU_PER_PX).round() as i64,
            height_emu: (sh * EMU_PER_PX).round() as i64,
        },
        AnchorPlacement::FreeFloating => AnchorKind::Absolute {
            x_emu: (sx * EMU_PER_PX).round() as i64,
            y_emu: (sy * EMU_PER_PX).round() as i64,
            width_emu: (sw * EMU_PER_PX).round() as i64,
            height_emu: (sh * EMU_PER_PX).round() as i64,
        },
    }
}

/// Normalizes drawing `z_order` values sequentially `0..n` sorted by `(z_order, existing_index)`.
pub fn normalize_drawing_z_orders(drawings: &mut [DrawingObject]) {
    let mut indexed: Vec<(u32, usize)> = drawings
        .iter()
        .enumerate()
        .map(|(i, d)| (d.z_order, i))
        .collect();
    let already_ordered = indexed
        .iter()
        .enumerate()
        .all(|(pos, &(z, orig))| pos == orig && z as usize == pos);
    if already_ordered {
        return;
    }
    indexed.sort_by_key(|&(z, i)| (z, i));
    let mut reordered: Vec<DrawingObject> = Vec::with_capacity(drawings.len());
    // Swap via placeholder Vec by draining indices via Option or cloning? Use Option slice move!
    let mut slots: Vec<Option<DrawingObject>> = drawings.iter().cloned().map(Some).collect();
    for (new_z, &(_, orig_idx)) in indexed.iter().enumerate() {
        let mut item = slots[orig_idx].take().expect("unique index");
        item.z_order = new_z as u32;
        reordered.push(item);
    }
    drawings.clone_from_slice(&reordered);
}

fn renumber_z_orders(drawings: &mut [DrawingObject]) {
    for (idx, d) in drawings.iter_mut().enumerate() {
        d.z_order = idx as u32;
    }
}

pub fn bring_to_front(drawings: &mut Vec<DrawingObject>, id: u32) -> Result<(), GridError> {
    normalize_drawing_z_orders(drawings);
    let pos = drawings
        .iter()
        .position(|d| d.id == id)
        .ok_or(GridError::DrawingNotFound(id))?;
    if pos + 1 < drawings.len() {
        let item = drawings.remove(pos);
        drawings.push(item);
        renumber_z_orders(drawings);
    }
    Ok(())
}

pub fn send_to_back(drawings: &mut Vec<DrawingObject>, id: u32) -> Result<(), GridError> {
    normalize_drawing_z_orders(drawings);
    let pos = drawings
        .iter()
        .position(|d| d.id == id)
        .ok_or(GridError::DrawingNotFound(id))?;
    if pos > 0 {
        let item = drawings.remove(pos);
        drawings.insert(0, item);
        renumber_z_orders(drawings);
    }
    Ok(())
}

pub fn bring_forward(drawings: &mut [DrawingObject], id: u32) -> Result<(), GridError> {
    normalize_drawing_z_orders(drawings);
    let pos = drawings
        .iter()
        .position(|d| d.id == id)
        .ok_or(GridError::DrawingNotFound(id))?;
    if pos + 1 < drawings.len() {
        drawings.swap(pos, pos + 1);
        renumber_z_orders(drawings);
    }
    Ok(())
}

pub fn send_backward(drawings: &mut [DrawingObject], id: u32) -> Result<(), GridError> {
    normalize_drawing_z_orders(drawings);
    let pos = drawings
        .iter()
        .position(|d| d.id == id)
        .ok_or(GridError::DrawingNotFound(id))?;
    if pos > 0 {
        drawings.swap(pos - 1, pos);
        renumber_z_orders(drawings);
    }
    Ok(())
}

pub fn reorder_drawings(
    drawings: &mut Vec<DrawingObject>,
    id: u32,
    op: DrawingReorderOp,
) -> Result<(), GridError> {
    match op {
        DrawingReorderOp::BringToFront => bring_to_front(drawings, id),
        DrawingReorderOp::SendToBack => send_to_back(drawings, id),
        DrawingReorderOp::BringForward => bring_forward(drawings, id),
        DrawingReorderOp::SendBackward => send_backward(drawings, id),
    }
}
